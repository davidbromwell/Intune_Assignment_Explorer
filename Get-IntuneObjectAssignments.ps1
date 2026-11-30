<#
.SYNOPSIS
    Finds Microsoft Intune assignments targeting a group, user, or device.

.DESCRIPTION
    Prompts for a group, user account, or device and reports the Intune objects
    assigned to that object.

    Group searches include:
      - The selected group
      - Parent groups in which the selected group is nested

    User searches include:
      - Direct user assignments, where supported
      - All licensed users assignments
      - Direct and nested group memberships
      - Exclusion assignments
      - Assignment filters

    Device searches include:
      - Intune managedDevice and Entra device correlation
      - All Devices assignments
      - Direct and nested device group memberships
      - Direct device targets where exposed by an assignment API
      - Exclusion assignments
      - Assignment filters

    The script searches common Intune assignment locations, including:
      - Applications
      - App configuration policies
      - App protection policies
      - Device configuration profiles
      - Settings Catalog policies
      - Compliance policies
      - Administrative Templates
      - Endpoint security intents
      - PowerShell scripts
      - macOS/Linux shell scripts
      - Remediations
      - Feature update policies
      - Quality update policies
      - Driver update policies
      - Windows Autopilot profiles
      - Enrollment configurations
      - Policy sets
      - Terms and conditions

    Effective result:
      - Each matching assignment gets an EffectiveResult (Applies, Blocked by
        exclusion, Filtered out, ...) and each resource a ResourceEffective.
      - Exclusions only block include assignments on the same side (user or
        device); Intune does not evaluate exclusions across user and device
        groups.
      - Device searches also match assignments that reach the device through
        its primary user (user groups, All licensed users, direct user).
      - Device searches evaluate each filter rule against the device
        (FilterAllowsDevice). Rule evaluation is local and covers common
        properties (deviceName, deviceOwnership, manufacturer, model,
        osVersion, enrollmentProfileName, deviceCategory, deviceTrustType,
        isRooted, operatingSystemSKU). Rules using other properties are
        reported as Unknown.

    Cleanup report (disable with -SkipCleanupReport):
      - Unassigned resources, assignments to deleted or empty groups, groups
        both included and excluded, duplicate assignments, possibly redundant
        group assignments, and unused filters.

    Enrollment profiles (Apple ADE, Android Enterprise, Apple user
    enrollment) are listed for visibility. They are applied by token or
    policy rather than Entra group, so they are not matched to the searched
    object.

    Other outputs:
      - A single HTML report (disable with -SkipHtmlReport; it opens
        automatically unless -SkipGridView is used).
      - -ComparePreviousExport <csv> compares this run with an earlier
        assignment export and lists added, removed, and changed assignments.
      - -PassThru returns the result collections as an object.

    Assignment filter reporting (environment-wide, independent of the object
    searched):
      - Every assignment filter in the tenant, with its platform and rule
      - Every assignment that uses a filter, with the target group (or All
        users / All devices) the filter is assigned to
      - Whether the filter is applied in Include or Exclude mode
      - Whether the assignment itself is an Include or Exclude assignment
      - Whether each filtered assignment applies to the searched object
      - Filters that are not used by any assignment

.NOTES
    This script is read-only.

    Tested design target:
      - Windows PowerShell 5.1
      - Microsoft.Graph.Authentication module

    Uses Microsoft Graph JSON batching (up to 20 subrequests per batch), tries
    $expand=assignments first, follows pagination, retries only transiently failed
    batch members, and caches assignment filters.

    Some Intune assignment APIs are available only through Microsoft Graph beta.
    A failed or unavailable endpoint is recorded in the endpoint-status export
    without stopping the entire script.
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$SearchValue,

    [Parameter()]
    [ValidateSet('Prompt', 'Group', 'User', 'Device')]
    [string]$ObjectType = 'Prompt',

    [Parameter()]
    [string]$ExportFolder = 'C:\Temp\IntuneAssignmentLookup',

    [Parameter()]
    [switch]$SkipGridView,

    [Parameter()]
    [switch]$SkipCleanupReport,

    [Parameter()]
    [switch]$SkipHtmlReport,

    [Parameter()]
    [switch]$PassThru,

    [Parameter()]
    [string]$ComparePreviousExport,

    [Parameter()]
    [ValidateRange(1, 20)]
    [int]$BatchSize = 20,

    [Parameter()]
    [ValidateRange(0, 10)]
    [int]$MaximumRetryCount = 5
)

$ErrorActionPreference = 'Stop'

#region General functions

function Write-Section {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text
    )

    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
    Write-Host $Text -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
}

function ConvertTo-SafeFileName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    $safeName = $Name

    foreach ($invalidCharacter in [System.IO.Path]::GetInvalidFileNameChars()) {
        $safeName = $safeName.Replace(
            [string]$invalidCharacter,
            '_'
        )
    }

    return $safeName
}

function ConvertTo-EncodedODataValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    return [System.Uri]::EscapeDataString($Value)
}

function Get-GraphErrorMessage {
    param(
        [Parameter(Mandatory = $true)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )

    $message = $ErrorRecord.Exception.Message

    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $message = $ErrorRecord.ErrorDetails.Message
    }

    return $message
}

function Get-GraphCollection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter()]
        [switch]$IgnoreErrors
    )

    $results = New-Object System.Collections.Generic.List[object]
    $nextLink = $Uri

    while (-not [string]::IsNullOrWhiteSpace($nextLink)) {
        try {
            $response = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $nextLink `
                -OutputType PSObject `
                -ErrorAction Stop
        }
        catch {
            if ($IgnoreErrors) {
                Write-Verbose "Graph request failed: $nextLink"
                Write-Verbose (Get-GraphErrorMessage -ErrorRecord $_)
                return @()
            }

            throw
        }

        if ($null -eq $response) {
            break
        }

        if ($response.PSObject.Properties.Name -contains 'value') {
            foreach ($item in @($response.value)) {
                if ($null -ne $item) {
                    $results.Add($item)
                }
            }

            $nextLinkProperty = $response.PSObject.Properties |
                Where-Object {
                    $_.Name -eq '@odata.nextLink'
                } |
                Select-Object -First 1

            if ($nextLinkProperty) {
                $nextLink = [string]$nextLinkProperty.Value
            }
            else {
                $nextLink = $null
            }
        }
        else {
            $results.Add($response)
            $nextLink = $null
        }
    }

    return $results.ToArray()
}

function Get-ObjectDisplayName {
    param(
        [Parameter(Mandatory = $true)]
        [object]$InputObject
    )

    $propertyNames = @(
        'displayName'
        'name'
        'title'
        'localizedDisplayName'
        'description'
    )

    foreach ($propertyName in $propertyNames) {
        if (Test-GraphObjectProperty -InputObject $InputObject -Name $propertyName) {
            $propertyValue = [string](
                Get-GraphObjectProperty `
                    -InputObject $InputObject `
                    -Name $propertyName
            )

            if (-not [string]::IsNullOrWhiteSpace($propertyValue)) {
                return $propertyValue
            }
        }
    }

    if (Test-GraphObjectProperty -InputObject $InputObject -Name 'id') {
        return [string](
            Get-GraphObjectProperty -InputObject $InputObject -Name 'id'
        )
    }

    return 'Unknown'
}

#endregion General functions

#region Microsoft Graph connection

function Connect-ToMicrosoftGraph {
    Write-Section 'Microsoft Graph connection'

    $moduleName = 'Microsoft.Graph.Authentication'

    if (-not (Get-Module -ListAvailable -Name $moduleName)) {
        Write-Host "$moduleName is not installed." -ForegroundColor Yellow
        Write-Host 'Installing the module for the current user...' -ForegroundColor Yellow

        Install-Module `
            -Name $moduleName `
            -Scope CurrentUser `
            -Repository PSGallery `
            -Force `
            -AllowClobber `
            -ErrorAction Stop
    }

    Import-Module $moduleName -ErrorAction Stop

    $requiredScopes = @(
        'User.Read.All'
        'Group.Read.All'
        'Directory.Read.All'
        'DeviceManagementApps.Read.All'
        'DeviceManagementConfiguration.Read.All'
        'DeviceManagementServiceConfig.Read.All'
        'DeviceManagementManagedDevices.Read.All'
        'DeviceManagementRBAC.Read.All'
    )

    $context = Get-MgContext -ErrorAction SilentlyContinue
    $connectRequired = $true

    if ($context -and $context.Account) {
        $missingScopes = @(
            $requiredScopes |
                Where-Object {
                    $_ -notin @($context.Scopes)
                }
        )

        if ($missingScopes.Count -eq 0) {
            $connectRequired = $false

            Write-Host "Using existing connection: $($context.Account)" `
                -ForegroundColor Green
        }
        else {
            Write-Host 'The current Graph session is missing required permissions.' `
                -ForegroundColor Yellow

            Write-Verbose (
                'Missing scopes: {0}' -f
                ($missingScopes -join ', ')
            )
        }
    }

    if ($connectRequired) {
        # Use the Windows Web Account Manager (WAM) broker for interactive
        # sign-in when this version of the Graph SDK supports it.
        $setGraphOption = Get-Command `
            -Name Set-MgGraphOption `
            -ErrorAction SilentlyContinue

        if (
            $setGraphOption -and
            $setGraphOption.Parameters.ContainsKey('EnableLoginByWAM')
        ) {
            try {
                Set-MgGraphOption -EnableLoginByWAM $true -ErrorAction Stop
                Write-Verbose 'Windows Web Account Manager (WAM) sign-in is enabled.'
            }
            catch {
                Write-Verbose 'Could not enable WAM sign-in; using the default sign-in flow.'
            }
        }

        Connect-MgGraph `
            -Scopes $requiredScopes `
            -ContextScope Process `
            -NoWelcome `
            -ErrorAction Stop
    }

    $context = Get-MgContext

    if (-not $context -or -not $context.Account) {
        throw 'Microsoft Graph authentication did not complete.'
    }

    Write-Host "Connected account: $($context.Account)" -ForegroundColor Green
    Write-Host "Tenant ID:         $($context.TenantId)" -ForegroundColor DarkGray
}

#endregion Microsoft Graph connection

#region Object search

function Find-EntraUser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $results = @()

    if ($Value -match '^[0-9a-fA-F-]{36}$') {
        $uri = (
            'https://graph.microsoft.com/v1.0/users/{0}' +
            '?$select=id,displayName,userPrincipalName,mail,accountEnabled,userType'
        ) -f $Value

        try {
            $user = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $uri `
                -OutputType PSObject `
                -ErrorAction Stop

            if ($user) {
                return @($user)
            }
        }
        catch {
            Write-Verbose "No user was found with object ID $Value."
        }
    }

    $escapedValue = $Value.Replace("'", "''")

    $filter = (
        "userPrincipalName eq '$escapedValue' or " +
        "mail eq '$escapedValue' or " +
        "displayName eq '$escapedValue'"
    )

    $encodedFilter = ConvertTo-EncodedODataValue -Value $filter

    $uri = (
        'https://graph.microsoft.com/v1.0/users' +
        '?$select=id,displayName,userPrincipalName,mail,accountEnabled,userType' +
        '&$filter={0}'
    ) -f $encodedFilter

    $results = @(
        Get-GraphCollection -Uri $uri -IgnoreErrors
    )

    if ($results.Count -gt 0) {
        return $results
    }

    $escapedSearchValue = $Value.Replace('"', '\"')

    $uri = (
        'https://graph.microsoft.com/v1.0/users' +
        '?$select=id,displayName,userPrincipalName,mail,accountEnabled,userType' +
        '&$count=true' +
        '&$search="displayName:{0}"'
    ) -f $escapedSearchValue

    try {
        $headers = @{
            ConsistencyLevel = 'eventual'
        }

        $response = Invoke-MgGraphRequest `
            -Method GET `
            -Uri $uri `
            -Headers $headers `
            -OutputType PSObject `
            -ErrorAction Stop

        return @($response.value)
    }
    catch {
        Write-Verbose (Get-GraphErrorMessage -ErrorRecord $_)
        return @()
    }
}

function Find-EntraGroup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $results = @()

    if ($Value -match '^[0-9a-fA-F-]{36}$') {
        $uri = (
            'https://graph.microsoft.com/v1.0/groups/{0}' +
            '?$select=id,displayName,mail,mailNickname,groupTypes,' +
            'securityEnabled,mailEnabled,onPremisesSyncEnabled'
        ) -f $Value

        try {
            $group = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $uri `
                -OutputType PSObject `
                -ErrorAction Stop

            if ($group) {
                return @($group)
            }
        }
        catch {
            Write-Verbose "No group was found with object ID $Value."
        }
    }

    $escapedValue = $Value.Replace("'", "''")

    $filter = (
        "displayName eq '$escapedValue' or " +
        "mail eq '$escapedValue' or " +
        "mailNickname eq '$escapedValue'"
    )

    $encodedFilter = ConvertTo-EncodedODataValue -Value $filter

    $uri = (
        'https://graph.microsoft.com/v1.0/groups' +
        '?$select=id,displayName,mail,mailNickname,groupTypes,' +
        'securityEnabled,mailEnabled,onPremisesSyncEnabled' +
        '&$filter={0}'
    ) -f $encodedFilter

    $results = @(
        Get-GraphCollection -Uri $uri -IgnoreErrors
    )

    if ($results.Count -gt 0) {
        return $results
    }

    $escapedSearchValue = $Value.Replace('"', '\"')

    $uri = (
        'https://graph.microsoft.com/v1.0/groups' +
        '?$select=id,displayName,mail,mailNickname,groupTypes,' +
        'securityEnabled,mailEnabled,onPremisesSyncEnabled' +
        '&$count=true' +
        '&$search="displayName:{0}"'
    ) -f $escapedSearchValue

    try {
        $headers = @{
            ConsistencyLevel = 'eventual'
        }

        $response = Invoke-MgGraphRequest `
            -Method GET `
            -Uri $uri `
            -Headers $headers `
            -OutputType PSObject `
            -ErrorAction Stop

        return @($response.value)
    }
    catch {
        Write-Verbose (Get-GraphErrorMessage -ErrorRecord $_)
        return @()
    }
}

function Get-ManagedDeviceSelectFields {
    return (
        'id,deviceName,azureADDeviceId,azureADRegistered,userId,userPrincipalName,' +
        'operatingSystem,osVersion,model,manufacturer,managedDeviceOwnerType,' +
        'complianceState,managementAgent,serialNumber,lastSyncDateTime,enrolledDateTime'
    )
}

function Get-EntraDeviceSelectFields {
    return (
        'id,deviceId,displayName,accountEnabled,operatingSystem,' +
        'operatingSystemVersion,trustType,isCompliant,isManaged,' +
        'onPremisesSyncEnabled,registrationDateTime,approximateLastSignInDateTime'
    )
}

function Add-UniqueGraphObject {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$List,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$Lookup,

        [Parameter()]
        [object]$InputObject
    )

    if ($null -eq $InputObject) {
        return
    }

    $objectId = [string](
        Get-GraphObjectProperty -InputObject $InputObject -Name 'id'
    )

    if ([string]::IsNullOrWhiteSpace($objectId)) {
        return
    }

    $key = $objectId.ToLowerInvariant()

    if (-not $Lookup.ContainsKey($key)) {
        $Lookup[$key] = $true
        $List.Add($InputObject)
    }
}

function Find-IntuneManagedDevice {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $results = New-Object System.Collections.Generic.List[object]
    $lookup = @{}
    $selectFields = Get-ManagedDeviceSelectFields
    $isGuid = $Value -match '^[0-9a-fA-F-]{36}$'

    if ($isGuid) {
        $uri = 'https://graph.microsoft.com/v1.0/deviceManagement/managedDevices/{0}?$select={1}' -f $Value, $selectFields

        try {
            $managedDevice = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $uri `
                -OutputType PSObject `
                -ErrorAction Stop

            Add-UniqueGraphObject `
                -List $results `
                -Lookup $lookup `
                -InputObject $managedDevice
        }
        catch {
            Write-Verbose "No Intune managedDevice was found with managedDevice ID $Value."
        }
    }

    $escapedValue = $Value.Replace("'", "''")
    $filters = New-Object System.Collections.Generic.List[string]

    if ($isGuid) {
        $filters.Add("azureADDeviceId eq '$escapedValue'")
    }

    $filters.Add("deviceName eq '$escapedValue'")

    foreach ($filter in $filters.ToArray()) {
        $encodedFilter = ConvertTo-EncodedODataValue -Value $filter
        $uri = (
            'https://graph.microsoft.com/v1.0/deviceManagement/managedDevices' +
            '?$select={0}&$filter={1}'
        ) -f $selectFields, $encodedFilter

        foreach ($managedDevice in @(Get-GraphCollection -Uri $uri -IgnoreErrors)) {
            Add-UniqueGraphObject `
                -List $results `
                -Lookup $lookup `
                -InputObject $managedDevice
        }
    }

    return $results.ToArray()
}

function Find-EntraDevice {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $results = New-Object System.Collections.Generic.List[object]
    $lookup = @{}
    $selectFields = Get-EntraDeviceSelectFields
    $isGuid = $Value -match '^[0-9a-fA-F-]{36}$'

    if ($isGuid) {
        $uri = 'https://graph.microsoft.com/v1.0/devices/{0}?$select={1}' -f $Value, $selectFields

        try {
            $entraDevice = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $uri `
                -OutputType PSObject `
                -ErrorAction Stop

            Add-UniqueGraphObject `
                -List $results `
                -Lookup $lookup `
                -InputObject $entraDevice
        }
        catch {
            Write-Verbose "No Entra device was found with object ID $Value."
        }

        $alternateKeyUri = "https://graph.microsoft.com/v1.0/devices(deviceId='$Value')?`$select=$selectFields"

        try {
            $entraDevice = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $alternateKeyUri `
                -OutputType PSObject `
                -ErrorAction Stop

            Add-UniqueGraphObject `
                -List $results `
                -Lookup $lookup `
                -InputObject $entraDevice
        }
        catch {
            Write-Verbose "No Entra device was found with Azure AD device ID $Value."
        }
    }

    $escapedValue = $Value.Replace("'", "''")
    $filters = New-Object System.Collections.Generic.List[string]

    if ($isGuid) {
        $filters.Add("deviceId eq '$escapedValue'")
    }

    $filters.Add("displayName eq '$escapedValue'")

    foreach ($filter in $filters.ToArray()) {
        $encodedFilter = ConvertTo-EncodedODataValue -Value $filter
        $uri = (
            'https://graph.microsoft.com/v1.0/devices' +
            '?$select={0}&$filter={1}'
        ) -f $selectFields, $encodedFilter

        foreach ($entraDevice in @(Get-GraphCollection -Uri $uri -IgnoreErrors)) {
            Add-UniqueGraphObject `
                -List $results `
                -Lookup $lookup `
                -InputObject $entraDevice
        }
    }

    if ($results.Count -eq 0 -and -not $isGuid) {
        $escapedSearchValue = $Value.Replace('"', '\"')
        $uri = (
            'https://graph.microsoft.com/v1.0/devices' +
            '?$select={0}&$count=true&$search="displayName:{1}"'
        ) -f $selectFields, $escapedSearchValue

        try {
            $headers = @{ ConsistencyLevel = 'eventual' }
            $response = Invoke-MgGraphRequest `
                -Method GET `
                -Uri $uri `
                -Headers $headers `
                -OutputType PSObject `
                -ErrorAction Stop

            foreach ($entraDevice in @($response.value)) {
                Add-UniqueGraphObject `
                    -List $results `
                    -Lookup $lookup `
                    -InputObject $entraDevice
            }
        }
        catch {
            Write-Verbose (Get-GraphErrorMessage -ErrorRecord $_)
        }
    }

    return $results.ToArray()
}

function Find-EntraDeviceByDeviceId {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DeviceId
    )

    if ([string]::IsNullOrWhiteSpace($DeviceId)) {
        return @()
    }

    $escapedDeviceId = $DeviceId.Replace("'", "''")
    $filter = "deviceId eq '$escapedDeviceId'"
    $encodedFilter = ConvertTo-EncodedODataValue -Value $filter
    $uri = (
        'https://graph.microsoft.com/v1.0/devices' +
        '?$select={0}&$filter={1}'
    ) -f (Get-EntraDeviceSelectFields), $encodedFilter

    return @(Get-GraphCollection -Uri $uri -IgnoreErrors)
}

function Find-ManagedDeviceByAzureAdDeviceId {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$AzureAdDeviceId
    )

    if ([string]::IsNullOrWhiteSpace($AzureAdDeviceId)) {
        return @()
    }

    $escapedDeviceId = $AzureAdDeviceId.Replace("'", "''")
    $filter = "azureADDeviceId eq '$escapedDeviceId'"
    $encodedFilter = ConvertTo-EncodedODataValue -Value $filter
    $uri = (
        'https://graph.microsoft.com/v1.0/deviceManagement/managedDevices' +
        '?$select={0}&$filter={1}'
    ) -f (Get-ManagedDeviceSelectFields), $encodedFilter

    return @(Get-GraphCollection -Uri $uri -IgnoreErrors)
}

function New-DeviceCandidate {
    param(
        [Parameter()]
        [object]$ManagedDevice,

        [Parameter()]
        [object]$EntraDevice
    )

    $managedDeviceId = [string](
        Get-GraphObjectProperty -InputObject $ManagedDevice -Name 'id'
    )
    $managedDeviceName = [string](
        Get-GraphObjectProperty -InputObject $ManagedDevice -Name 'deviceName'
    )
    $managedAzureAdDeviceId = [string](
        Get-GraphObjectProperty -InputObject $ManagedDevice -Name 'azureADDeviceId'
    )
    $entraDeviceObjectId = [string](
        Get-GraphObjectProperty -InputObject $EntraDevice -Name 'id'
    )
    $entraDeviceId = [string](
        Get-GraphObjectProperty -InputObject $EntraDevice -Name 'deviceId'
    )
    $entraDeviceName = [string](
        Get-GraphObjectProperty -InputObject $EntraDevice -Name 'displayName'
    )

    $displayName = $managedDeviceName

    if ([string]::IsNullOrWhiteSpace($displayName)) {
        $displayName = $entraDeviceName
    }

    $azureAdDeviceId = $managedAzureAdDeviceId

    if ([string]::IsNullOrWhiteSpace($azureAdDeviceId)) {
        $azureAdDeviceId = $entraDeviceId
    }

    $primaryId = $entraDeviceObjectId

    if ([string]::IsNullOrWhiteSpace($primaryId)) {
        $primaryId = $managedDeviceId
    }

    return [pscustomobject]@{
        id                    = $primaryId
        displayName           = $displayName
        ManagedDeviceId       = $managedDeviceId
        ManagedDeviceName     = $managedDeviceName
        EntraDeviceObjectId   = $entraDeviceObjectId
        EntraDeviceDisplayName = $entraDeviceName
        AzureAdDeviceId       = $azureAdDeviceId
        ManagedDevice         = $ManagedDevice
        EntraDevice           = $EntraDevice
    }
}

function Find-DeviceCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $managedDevices = New-Object System.Collections.Generic.List[object]
    $managedLookup = @{}
    $entraDevices = New-Object System.Collections.Generic.List[object]
    $entraLookup = @{}

    foreach ($managedDevice in @(Find-IntuneManagedDevice -Value $Value)) {
        Add-UniqueGraphObject `
            -List $managedDevices `
            -Lookup $managedLookup `
            -InputObject $managedDevice
    }

    foreach ($entraDevice in @(Find-EntraDevice -Value $Value)) {
        Add-UniqueGraphObject `
            -List $entraDevices `
            -Lookup $entraLookup `
            -InputObject $entraDevice
    }

    foreach ($managedDevice in $managedDevices.ToArray()) {
        $azureAdDeviceId = [string](
            Get-GraphObjectProperty `
                -InputObject $managedDevice `
                -Name 'azureADDeviceId'
        )

        if ([string]::IsNullOrWhiteSpace($azureAdDeviceId)) {
            continue
        }

        foreach ($entraDevice in @(Find-EntraDeviceByDeviceId -DeviceId $azureAdDeviceId)) {
            Add-UniqueGraphObject `
                -List $entraDevices `
                -Lookup $entraLookup `
                -InputObject $entraDevice
        }
    }

    foreach ($entraDevice in $entraDevices.ToArray()) {
        $azureAdDeviceId = [string](
            Get-GraphObjectProperty -InputObject $entraDevice -Name 'deviceId'
        )

        if ([string]::IsNullOrWhiteSpace($azureAdDeviceId)) {
            continue
        }

        foreach ($managedDevice in @(Find-ManagedDeviceByAzureAdDeviceId -AzureAdDeviceId $azureAdDeviceId)) {
            Add-UniqueGraphObject `
                -List $managedDevices `
                -Lookup $managedLookup `
                -InputObject $managedDevice
        }
    }

    $entraByDeviceId = @{}

    foreach ($entraDevice in $entraDevices.ToArray()) {
        $deviceId = [string](
            Get-GraphObjectProperty -InputObject $entraDevice -Name 'deviceId'
        )

        if (-not [string]::IsNullOrWhiteSpace($deviceId)) {
            $key = $deviceId.ToLowerInvariant()

            if (-not $entraByDeviceId.ContainsKey($key)) {
                $entraByDeviceId[$key] = $entraDevice
            }
        }
    }

    $managedDeviceIdsUsed = @{}
    $entraObjectIdsUsed = @{}
    $candidates = New-Object System.Collections.Generic.List[object]

    foreach ($managedDevice in $managedDevices.ToArray()) {
        $managedDeviceId = [string](
            Get-GraphObjectProperty -InputObject $managedDevice -Name 'id'
        )
        $azureAdDeviceId = [string](
            Get-GraphObjectProperty `
                -InputObject $managedDevice `
                -Name 'azureADDeviceId'
        )
        $entraDevice = $null

        if (-not [string]::IsNullOrWhiteSpace($azureAdDeviceId)) {
            $key = $azureAdDeviceId.ToLowerInvariant()

            if ($entraByDeviceId.ContainsKey($key)) {
                $entraDevice = $entraByDeviceId[$key]
            }
        }

        $candidate = New-DeviceCandidate `
            -ManagedDevice $managedDevice `
            -EntraDevice $entraDevice
        $candidates.Add($candidate)

        if (-not [string]::IsNullOrWhiteSpace($managedDeviceId)) {
            $managedDeviceIdsUsed[$managedDeviceId.ToLowerInvariant()] = $true
        }

        $entraObjectId = [string]$candidate.EntraDeviceObjectId

        if (-not [string]::IsNullOrWhiteSpace($entraObjectId)) {
            $entraObjectIdsUsed[$entraObjectId.ToLowerInvariant()] = $true
        }
    }

    foreach ($entraDevice in $entraDevices.ToArray()) {
        $entraObjectId = [string](
            Get-GraphObjectProperty -InputObject $entraDevice -Name 'id'
        )

        if (
            -not [string]::IsNullOrWhiteSpace($entraObjectId) -and
            $entraObjectIdsUsed.ContainsKey($entraObjectId.ToLowerInvariant())
        ) {
            continue
        }

        $candidate = New-DeviceCandidate `
            -ManagedDevice $null `
            -EntraDevice $entraDevice
        $candidates.Add($candidate)
    }

    return $candidates.ToArray()
}

function New-DeviceIdLookup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$DeviceCandidate
    )

    $lookup = @{}
    $idDefinitions = @(
        [pscustomobject]@{
            Id   = [string]$DeviceCandidate.ManagedDeviceId
            Type = 'Intune managedDevice ID'
        }
        [pscustomobject]@{
            Id   = [string]$DeviceCandidate.EntraDeviceObjectId
            Type = 'Entra device object ID'
        }
        [pscustomobject]@{
            Id   = [string]$DeviceCandidate.AzureAdDeviceId
            Type = 'Azure AD device ID'
        }
    )

    foreach ($definition in $idDefinitions) {
        if (-not [string]::IsNullOrWhiteSpace($definition.Id)) {
            $lookup[$definition.Id.ToLowerInvariant()] = $definition.Type
        }
    }

    return $lookup
}

function Select-SearchResult {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$Results,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Group', 'User', 'Device')]
        [string]$ResultType
    )

    if ($Results.Count -eq 0) {
        return $null
    }

    if ($Results.Count -eq 1) {
        return $Results[0]
    }

    Write-Host ''
    Write-Host "Multiple $ResultType results were found:" -ForegroundColor Yellow

    for ($index = 0; $index -lt $Results.Count; $index++) {
        $result = $Results[$index]
        $displayNumber = $index + 1

        if ($ResultType -eq 'User') {
            Write-Host (
                '[{0}] {1} | UPN: {2} | Object ID: {3}' -f
                $displayNumber,
                $result.displayName,
                $result.userPrincipalName,
                $result.id
            )
        }
        elseif ($ResultType -eq 'Device') {
            Write-Host (
                '[{0}] {1} | Managed name: {2} | ManagedDevice ID: {3} | Entra object ID: {4} | Azure AD device ID: {5}' -f
                $displayNumber,
                $result.displayName,
                $result.ManagedDeviceName,
                $result.ManagedDeviceId,
                $result.EntraDeviceObjectId,
                $result.AzureAdDeviceId
            )
        }
        else {
            Write-Host (
                '[{0}] {1} | Mail: {2} | Object ID: {3}' -f
                $displayNumber,
                $result.displayName,
                $result.mail,
                $result.id
            )
        }
    }

    $selectedNumber = 0
    $validSelection = $false

    do {
        $selection = Read-Host "Select a result from 1 to $($Results.Count)"

        $parseSuccessful = [int]::TryParse(
            $selection,
            [ref]$selectedNumber
        )

        $validSelection = (
            $parseSuccessful -and
            $selectedNumber -ge 1 -and
            $selectedNumber -le $Results.Count
        )

        if (-not $validSelection) {
            Write-Host 'Enter a valid selection number.' -ForegroundColor Yellow
        }
    }
    until ($validSelection)

    return $Results[$selectedNumber - 1]
}

function Resolve-SearchObject {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Prompt', 'Group', 'User', 'Device')]
        [string]$RequestedType
    )

    if ($RequestedType -eq 'Prompt') {
        Write-Host ''
        Write-Host 'What type of object are you searching for?' -ForegroundColor Cyan
        Write-Host '[1] Group'
        Write-Host '[2] User account'
        Write-Host '[3] Device'

        do {
            $typeSelection = Read-Host 'Select 1, 2, or 3'
        }
        until ($typeSelection -in @('1', '2', '3'))

        if ($typeSelection -eq '1') {
            $RequestedType = 'Group'
        }
        elseif ($typeSelection -eq '2') {
            $RequestedType = 'User'
        }
        else {
            $RequestedType = 'Device'
        }
    }

    if ($RequestedType -eq 'Group') {
        Write-Host "Searching for group: $Value" -ForegroundColor DarkGray

        $groups = @(Find-EntraGroup -Value $Value)
        $selectedGroup = Select-SearchResult `
            -Results $groups `
            -ResultType Group

        if (-not $selectedGroup) {
            throw "No Entra ID group was found matching '$Value'."
        }

        return [pscustomobject]@{
            Type   = 'Group'
            Object = $selectedGroup
        }
    }

    if ($RequestedType -eq 'User') {
        Write-Host "Searching for user: $Value" -ForegroundColor DarkGray

        $users = @(Find-EntraUser -Value $Value)
        $selectedUser = Select-SearchResult `
            -Results $users `
            -ResultType User

        if (-not $selectedUser) {
            throw "No Entra ID user was found matching '$Value'."
        }

        return [pscustomobject]@{
            Type   = 'User'
            Object = $selectedUser
        }
    }

    Write-Host "Searching for device: $Value" -ForegroundColor DarkGray

    $devices = @(Find-DeviceCandidate -Value $Value)
    $selectedDevice = Select-SearchResult `
        -Results $devices `
        -ResultType Device

    if (-not $selectedDevice) {
        throw (
            "No Intune managed device or Entra device was found matching '$Value'."
        )
    }

    return [pscustomobject]@{
        Type   = 'Device'
        Object = $selectedDevice
    }
}

#endregion Object search

#region Membership resolution

function Get-UserTransitiveGroups {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserId
    )

    $uri = (
        'https://graph.microsoft.com/v1.0/users/{0}/' +
        'transitiveMemberOf/microsoft.graph.group' +
        '?$select=id,displayName,mail,mailNickname,groupTypes,' +
        'securityEnabled,mailEnabled,onPremisesSyncEnabled'
    ) -f $UserId

    return @(Get-GraphCollection -Uri $uri -IgnoreErrors)
}

function Get-DeviceTransitiveGroups {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$EntraDeviceObjectId
    )

    if ([string]::IsNullOrWhiteSpace($EntraDeviceObjectId)) {
        return @()
    }

    $uri = (
        'https://graph.microsoft.com/v1.0/devices/{0}/' +
        'transitiveMemberOf/microsoft.graph.group' +
        '?$select=id,displayName,mail,mailNickname,groupTypes,' +
        'securityEnabled,mailEnabled,onPremisesSyncEnabled'
    ) -f $EntraDeviceObjectId

    return @(Get-GraphCollection -Uri $uri -IgnoreErrors)
}

function Get-GroupParentGroups {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$GroupId
    )

    $uri = (
        'https://graph.microsoft.com/v1.0/groups/{0}/' +
        'transitiveMemberOf/microsoft.graph.group' +
        '?$select=id,displayName,mail,mailNickname,groupTypes,' +
        'securityEnabled,mailEnabled,onPremisesSyncEnabled'
    ) -f $GroupId

    return @(Get-GraphCollection -Uri $uri -IgnoreErrors)
}

function Add-MembershipGroup {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Group,

        [Parameter(Mandatory = $true)]
        [string]$Relationship,

        [Parameter(Mandatory = $true)]
        [ValidateSet('User', 'Device', 'Group')]
        [string]$Kind,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupLookup,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupKindLookup,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$MembershipResults
    )

    $groupId = [string]$Group.id

    if (
        [string]::IsNullOrWhiteSpace($groupId) -or
        $GroupLookup.ContainsKey($groupId)
    ) {
        return
    }

    $GroupLookup[$groupId] = [string]$Group.displayName
    $GroupKindLookup[$groupId] = $Kind
    $MembershipResults.Add(
        [pscustomobject]@{
            Relationship           = $Relationship
            GroupName             = $Group.displayName
            GroupId               = $Group.id
            Mail                  = $Group.mail
            MailNickname          = $Group.mailNickname
            SecurityEnabled       = $Group.securityEnabled
            MailEnabled           = $Group.mailEnabled
            GroupTypes            = @($Group.groupTypes) -join ';'
            OnPremisesSyncEnabled = $Group.onPremisesSyncEnabled
        }
    )
}

function New-TargetGroupLookup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Group', 'User', 'Device')]
        [string]$ObjectType,

        [Parameter(Mandatory = $true)]
        [object]$SelectedObject,

        [Parameter()]
        [AllowEmptyString()]
        [string]$PrimaryUserId = ''
    )

    $groupLookup = @{}
    $groupKindLookup = @{}
    $membershipResults = New-Object System.Collections.Generic.List[object]

    if ($ObjectType -eq 'User') {
        $groups = @(Get-UserTransitiveGroups -UserId $SelectedObject.id)

        foreach ($group in $groups) {
            Add-MembershipGroup `
                -Group $group `
                -Relationship 'User group membership' `
                -Kind 'User' `
                -GroupLookup $groupLookup `
                -GroupKindLookup $groupKindLookup `
                -MembershipResults $membershipResults
        }
    }
    elseif ($ObjectType -eq 'Device') {
        $groups = @(
            Get-DeviceTransitiveGroups `
                -EntraDeviceObjectId $SelectedObject.EntraDeviceObjectId
        )

        foreach ($group in $groups) {
            Add-MembershipGroup `
                -Group $group `
                -Relationship 'Device group membership' `
                -Kind 'Device' `
                -GroupLookup $groupLookup `
                -GroupKindLookup $groupKindLookup `
                -MembershipResults $membershipResults
        }

        # User-targeted assignments reach the device through its primary user.
        if (-not [string]::IsNullOrWhiteSpace($PrimaryUserId)) {
            $userGroups = @(Get-UserTransitiveGroups -UserId $PrimaryUserId)

            foreach ($group in $userGroups) {
                Add-MembershipGroup `
                    -Group $group `
                    -Relationship 'Primary user group membership' `
                    -Kind 'User' `
                    -GroupLookup $groupLookup `
                    -GroupKindLookup $groupKindLookup `
                    -MembershipResults $membershipResults
            }
        }
    }
    else {
        Add-MembershipGroup `
            -Group $SelectedObject `
            -Relationship 'Selected group' `
            -Kind 'Group' `
            -GroupLookup $groupLookup `
            -GroupKindLookup $groupKindLookup `
            -MembershipResults $membershipResults

        $parentGroups = @(Get-GroupParentGroups -GroupId $SelectedObject.id)

        foreach ($group in $parentGroups) {
            Add-MembershipGroup `
                -Group $group `
                -Relationship 'Parent group' `
                -Kind 'Group' `
                -GroupLookup $groupLookup `
                -GroupKindLookup $groupKindLookup `
                -MembershipResults $membershipResults
        }
    }

    return [pscustomobject]@{
        GroupLookup       = $groupLookup
        GroupKindLookup   = $groupKindLookup
        MembershipResults = $membershipResults.ToArray()
    }
}

#endregion Membership resolution

#region Assignment filter rule evaluation

function ConvertTo-FilterRuleTokens {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Rule
    )

    $tokens = New-Object System.Collections.Generic.List[object]
    $index = 0

    while ($index -lt $Rule.Length) {
        $character = $Rule[$index]

        if ([char]::IsWhiteSpace($character)) {
            $index++
            continue
        }

        if ('()[],'.Contains([string]$character)) {
            $tokens.Add(
                [pscustomobject]@{
                    Type  = 'Symbol'
                    Value = [string]$character
                }
            )
            $index++
            continue
        }

        if ($character -eq '"') {
            $builder = New-Object System.Text.StringBuilder
            $closed = $false
            $index++

            while ($index -lt $Rule.Length) {
                $current = $Rule[$index]

                # Only \" is an escape; other backslashes (for example in
                # -match patterns such as "\d+") are kept as written.
                if (
                    $current -eq '\' -and
                    ($index + 1) -lt $Rule.Length -and
                    $Rule[$index + 1] -eq '"'
                ) {
                    [void]$builder.Append('"')
                    $index += 2
                    continue
                }

                if ($current -eq '"') {
                    $closed = $true
                    $index++
                    break
                }

                [void]$builder.Append($current)
                $index++
            }

            if (-not $closed) {
                throw 'The rule contains an unterminated string.'
            }

            $tokens.Add(
                [pscustomobject]@{
                    Type  = 'String'
                    Value = $builder.ToString()
                }
            )
            continue
        }

        $remaining = $Rule.Substring($index)
        $operatorMatch = [regex]::Match($remaining, '^-[A-Za-z]+')

        if ($operatorMatch.Success) {
            $tokens.Add(
                [pscustomobject]@{
                    Type  = 'Operator'
                    Value = $operatorMatch.Value.ToLowerInvariant()
                }
            )
            $index += $operatorMatch.Length
            continue
        }

        $wordMatch = [regex]::Match($remaining, '^[A-Za-z0-9_\.]+')

        if ($wordMatch.Success) {
            $tokens.Add(
                [pscustomobject]@{
                    Type  = 'Word'
                    Value = $wordMatch.Value
                }
            )
            $index += $wordMatch.Length
            continue
        }

        throw (
            'The rule contains an unexpected character at position {0}: {1}' -f
            $index,
            $character
        )
    }

    return $tokens.ToArray()
}

function Get-FilterRuleToken {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    if ($State.Position -lt $State.Tokens.Count) {
        return $State.Tokens[$State.Position]
    }

    return $null
}

function Test-FilterRuleToken {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State,

        [Parameter(Mandatory = $true)]
        [string]$Type,

        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $token = Get-FilterRuleToken -State $State

    if ($null -eq $token) {
        return $false
    }

    return ($token.Type -eq $Type -and $token.Value -ieq $Value)
}

function Test-FilterRuleComparison {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PropertyName,

        [Parameter(Mandatory = $true)]
        [string]$Operator,

        [Parameter()]
        [object]$Expected,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    if (-not $Properties.ContainsKey($PropertyName)) {
        throw "No value is available for device.$PropertyName on the searched device."
    }

    $actual = [string]$Properties[$PropertyName]
    $comparison = [System.StringComparison]::OrdinalIgnoreCase
    $ignoreCase = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase

    switch ($Operator) {
        '-eq' {
            return [string]::Equals($actual, [string]$Expected, $comparison)
        }
        '-ne' {
            return (-not [string]::Equals($actual, [string]$Expected, $comparison))
        }
        '-startswith' {
            return $actual.StartsWith([string]$Expected, $comparison)
        }
        '-notstartswith' {
            return (-not $actual.StartsWith([string]$Expected, $comparison))
        }
        '-endswith' {
            return $actual.EndsWith([string]$Expected, $comparison)
        }
        '-notendswith' {
            return (-not $actual.EndsWith([string]$Expected, $comparison))
        }
        '-contains' {
            return ($actual.IndexOf([string]$Expected, $comparison) -ge 0)
        }
        '-notcontains' {
            return ($actual.IndexOf([string]$Expected, $comparison) -lt 0)
        }
        '-match' {
            return [regex]::IsMatch($actual, [string]$Expected, $ignoreCase)
        }
        '-notmatch' {
            return (-not [regex]::IsMatch($actual, [string]$Expected, $ignoreCase))
        }
        { $_ -in @('-in', '-notin') } {
            $found = $false

            foreach ($candidate in @($Expected)) {
                if ([string]::Equals($actual, [string]$candidate, $comparison)) {
                    $found = $true
                    break
                }
            }

            if ($Operator -eq '-in') {
                return $found
            }

            return (-not $found)
        }
        default {
            throw "The operator $Operator is not supported."
        }
    }
}

function Resolve-FilterRulePrimary {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    if (Test-FilterRuleToken -State $State -Type 'Symbol' -Value '(') {
        $State.Position++
        $innerResult = Resolve-FilterRuleOr -State $State -Properties $Properties

        if (-not (Test-FilterRuleToken -State $State -Type 'Symbol' -Value ')')) {
            throw 'The rule is missing a closing parenthesis.'
        }

        $State.Position++
        return [bool]$innerResult
    }

    $propertyToken = Get-FilterRuleToken -State $State
    $propertyMatch = $null

    if ($null -ne $propertyToken -and $propertyToken.Type -eq 'Word') {
        $propertyMatch = [regex]::Match(
            $propertyToken.Value,
            '^device\.(.+)$',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )
    }

    if ($null -eq $propertyMatch -or -not $propertyMatch.Success) {
        throw 'The rule contains an expression that is not supported.'
    }

    $propertyName = $propertyMatch.Groups[1].Value
    $State.Position++

    $operatorToken = Get-FilterRuleToken -State $State

    if ($null -eq $operatorToken -or $operatorToken.Type -ne 'Operator') {
        throw "The rule is missing an operator after device.$propertyName."
    }

    $State.Position++
    $valueToken = Get-FilterRuleToken -State $State

    if ($null -eq $valueToken) {
        throw "The rule is missing a value after device.$propertyName."
    }

    $expected = $null

    if ($valueToken.Type -eq 'Symbol' -and $valueToken.Value -eq '[') {
        $State.Position++
        $values = New-Object System.Collections.Generic.List[string]

        while ($true) {
            $listToken = Get-FilterRuleToken -State $State

            if ($null -eq $listToken) {
                throw 'The rule contains an unterminated list.'
            }

            if ($listToken.Type -eq 'Symbol' -and $listToken.Value -eq ']') {
                $State.Position++
                break
            }

            if ($listToken.Type -eq 'Symbol' -and $listToken.Value -eq ',') {
                $State.Position++
                continue
            }

            if ($listToken.Type -in @('String', 'Word')) {
                $values.Add([string]$listToken.Value)
                $State.Position++
                continue
            }

            throw 'The rule contains a list that is not supported.'
        }

        $expected = $values.ToArray()
    }
    elseif ($valueToken.Type -in @('String', 'Word')) {
        $expected = [string]$valueToken.Value
        $State.Position++
    }
    else {
        throw "The rule contains a value after device.$propertyName that is not supported."
    }

    $comparisonResult = Test-FilterRuleComparison `
        -PropertyName $propertyName `
        -Operator $operatorToken.Value `
        -Expected $expected `
        -Properties $Properties

    return [bool]$comparisonResult
}

function Resolve-FilterRuleNot {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    if (Test-FilterRuleToken -State $State -Type 'Word' -Value 'not') {
        $State.Position++
        $innerResult = Resolve-FilterRuleNot -State $State -Properties $Properties
        return (-not $innerResult)
    }

    return Resolve-FilterRulePrimary -State $State -Properties $Properties
}

function Resolve-FilterRuleAnd {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    $result = [bool](Resolve-FilterRuleNot -State $State -Properties $Properties)

    while (Test-FilterRuleToken -State $State -Type 'Word' -Value 'and') {
        $State.Position++
        $right = [bool](Resolve-FilterRuleNot -State $State -Properties $Properties)
        $result = ($result -and $right)
    }

    return $result
}

function Resolve-FilterRuleOr {
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    $result = [bool](Resolve-FilterRuleAnd -State $State -Properties $Properties)

    while (Test-FilterRuleToken -State $State -Type 'Word' -Value 'or') {
        $State.Position++
        $right = [bool](Resolve-FilterRuleAnd -State $State -Properties $Properties)
        $result = ($result -or $right)
    }

    return $result
}

function Test-FilterRuleAgainstDevice {
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Rule,

        [Parameter(Mandatory = $true)]
        [hashtable]$Properties
    )

    # Evaluates an Intune assignment filter rule against locally gathered
    # device properties. Returns Result = True, False, or Unknown (with Detail
    # explaining why the rule could not be evaluated).
    if ([string]::IsNullOrWhiteSpace($Rule)) {
        return [pscustomobject]@{
            Result = 'Unknown'
            Detail = 'The filter has no rule.'
        }
    }

    try {
        $tokens = @(ConvertTo-FilterRuleTokens -Rule $Rule)
        $state = @{
            Tokens   = $tokens
            Position = 0
        }

        $result = Resolve-FilterRuleOr -State $state -Properties $Properties

        if ($state.Position -lt $tokens.Count) {
            throw 'The rule contains unexpected text after the expression.'
        }

        $resultText = 'False'

        if ($result) {
            $resultText = 'True'
        }

        return [pscustomobject]@{
            Result = $resultText
            Detail = $null
        }
    }
    catch {
        return [pscustomobject]@{
            Result = 'Unknown'
            Detail = $_.Exception.Message
        }
    }
}

function New-DeviceFilterProperties {
    [CmdletBinding()]
    param(
        [Parameter()]
        [object]$ManagedDevice,

        [Parameter()]
        [object]$EntraDevice
    )

    # Maps Intune managedDevice and Entra device values to the property names
    # used by assignment filter rules (device.<name>). Only properties that the
    # source record actually exposes are added; rules that reference anything
    # else are reported as Unknown instead of guessed.
    $properties = @{}

    if ($null -ne $ManagedDevice) {
        $managedMap = @{
            deviceName            = 'deviceName'
            manufacturer          = 'manufacturer'
            model                 = 'model'
            osVersion             = 'osVersion'
            enrollmentProfileName = 'enrollmentProfileName'
            deviceCategory        = 'deviceCategoryDisplayName'
            operatingSystemSKU    = 'skuFamily'
        }

        foreach ($filterProperty in $managedMap.Keys) {
            $sourceProperty = $managedMap[$filterProperty]

            if (Test-GraphObjectProperty -InputObject $ManagedDevice -Name $sourceProperty) {
                $properties[$filterProperty] = [string](
                    Get-GraphObjectProperty `
                        -InputObject $ManagedDevice `
                        -Name $sourceProperty
                )
            }
        }

        if (Test-GraphObjectProperty -InputObject $ManagedDevice -Name 'managedDeviceOwnerType') {
            $ownerType = [string](
                Get-GraphObjectProperty `
                    -InputObject $ManagedDevice `
                    -Name 'managedDeviceOwnerType'
            )

            if ($ownerType -ieq 'company') {
                $properties['deviceOwnership'] = 'Corporate'
            }
            elseif ($ownerType -ieq 'personal') {
                $properties['deviceOwnership'] = 'Personal'
            }
            else {
                $properties['deviceOwnership'] = 'Unknown'
            }
        }

        if (Test-GraphObjectProperty -InputObject $ManagedDevice -Name 'jailBroken') {
            $properties['isRooted'] = [string](
                Get-GraphObjectProperty `
                    -InputObject $ManagedDevice `
                    -Name 'jailBroken'
            )
        }
    }

    if (
        $null -ne $EntraDevice -and
        (Test-GraphObjectProperty -InputObject $EntraDevice -Name 'trustType')
    ) {
        $trustType = [string](
            Get-GraphObjectProperty -InputObject $EntraDevice -Name 'trustType'
        )

        if ($trustType -ieq 'AzureAd') {
            $properties['deviceTrustType'] = 'Azure AD joined'
        }
        elseif ($trustType -ieq 'ServerAd') {
            $properties['deviceTrustType'] = 'Hybrid Azure AD joined'
        }
        elseif ($trustType -ieq 'Workplace') {
            $properties['deviceTrustType'] = 'Azure AD registered'
        }
    }

    if (
        -not $properties.ContainsKey('deviceName') -and
        $null -ne $EntraDevice -and
        (Test-GraphObjectProperty -InputObject $EntraDevice -Name 'displayName')
    ) {
        $properties['deviceName'] = [string](
            Get-GraphObjectProperty -InputObject $EntraDevice -Name 'displayName'
        )
    }

    return $properties
}

function Get-FilterAllowsDevice {
    param(
        [Parameter()]
        [string]$FilterMode,

        [Parameter(Mandatory = $true)]
        [string]$RuleResult
    )

    if ($RuleResult -eq 'Unknown') {
        return 'Unknown'
    }

    $ruleIsTrue = ($RuleResult -eq 'True')

    if ($FilterMode -eq 'Include') {
        if ($ruleIsTrue) {
            return 'Yes'
        }
        else {
            return 'No'
        }
    }

    if ($FilterMode -eq 'Exclude') {
        if ($ruleIsTrue) {
            return 'No'
        }
        else {
            return 'Yes'
        }
    }

    return 'Unknown'
}

function Set-FilterDeviceEvaluation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$ResultList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$FilterUsageList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$FilterCache,

        [Parameter(Mandatory = $true)]
        [hashtable]$DeviceProperties
    )

    $evaluations = @{}

    foreach ($key in @($FilterCache.Keys)) {
        $filter = $FilterCache[$key]

        if ($null -eq $filter) {
            $evaluations[$key] = [pscustomobject]@{
                Result = 'Unknown'
                Detail = 'The filter details could not be retrieved.'
            }

            continue
        }

        $evaluations[$key] = Test-FilterRuleAgainstDevice `
            -Rule ([string](Get-GraphObjectProperty -InputObject $filter -Name 'rule')) `
            -Properties $DeviceProperties
    }

    foreach ($row in (@($ResultList.ToArray()) + @($FilterUsageList.ToArray()))) {
        $filterId = [string]$row.FilterId

        if (-not (Test-AssignmentFilterId -FilterId $filterId)) {
            continue
        }

        $key = $filterId.ToLowerInvariant()
        $evaluation = $null

        if ($evaluations.ContainsKey($key)) {
            $evaluation = $evaluations[$key]
        }
        else {
            $evaluation = [pscustomobject]@{
                Result = 'Unknown'
                Detail = 'The filter details could not be retrieved.'
            }
        }

        $row.FilterRuleMatchesDevice = $evaluation.Result
        $row.FilterAllowsDevice = Get-FilterAllowsDevice `
            -FilterMode ([string]$row.FilterMode) `
            -RuleResult ([string]$evaluation.Result)
    }

    return $evaluations
}

#endregion Assignment filter rule evaluation

#region Intune assignment functions

function New-IntuneResourceDefinition {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Category,

        [Parameter(Mandatory = $true)]
        [string]$ResourceType,

        [Parameter(Mandatory = $true)]
        [string]$ResourceUri,

        [Parameter(Mandatory = $true)]
        [string]$SelectFields,

        [Parameter()]
        [switch]$SupportsScopeTags
    )

    return [pscustomobject]@{
        Category          = $Category
        ResourceType      = $ResourceType
        ResourceUri       = $ResourceUri
        SelectFields      = $SelectFields
        AssignmentPath    = 'assignments'
        SupportsScopeTags = [bool]$SupportsScopeTags
    }
}

function Get-IntuneResourceDefinitions {
    $base = 'https://graph.microsoft.com/beta'
    $standardFields = 'id,displayName,description,createdDateTime,lastModifiedDateTime'

    return @(
        New-IntuneResourceDefinition `
            -Category 'Applications' `
            -ResourceType 'Mobile App' `
            -ResourceUri "$base/deviceAppManagement/mobileApps" `
            -SelectFields 'id,displayName,description,publisher,createdDateTime,lastModifiedDateTime' `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Application Configuration' `
            -ResourceType 'Managed Device App Configuration' `
            -ResourceUri "$base/deviceAppManagement/mobileAppConfigurations" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Application Configuration' `
            -ResourceType 'Managed App Configuration (MAM)' `
            -ResourceUri "$base/deviceAppManagement/targetedManagedAppConfigurations" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Application Protection' `
            -ResourceType 'iOS App Protection Policy' `
            -ResourceUri "$base/deviceAppManagement/iosManagedAppProtections" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Application Protection' `
            -ResourceType 'Android App Protection Policy' `
            -ResourceUri "$base/deviceAppManagement/androidManagedAppProtections" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Application Protection' `
            -ResourceType 'Windows App Protection Policy' `
            -ResourceUri "$base/deviceAppManagement/windowsManagedAppProtections" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Application Protection' `
            -ResourceType 'Windows Information Protection (MDM)' `
            -ResourceUri "$base/deviceAppManagement/mdmWindowsInformationProtectionPolicies" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Application Protection' `
            -ResourceType 'Windows Information Protection (MAM)' `
            -ResourceUri "$base/deviceAppManagement/windowsInformationProtectionPolicies" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Device Configuration' `
            -ResourceType 'Device Configuration Profile' `
            -ResourceUri "$base/deviceManagement/deviceConfigurations" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Settings Catalog' `
            -ResourceType 'Configuration Policy' `
            -ResourceUri "$base/deviceManagement/configurationPolicies" `
            -SelectFields 'id,name,description,platforms,technologies,createdDateTime,lastModifiedDateTime' `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Compliance' `
            -ResourceType 'Device Compliance Policy' `
            -ResourceUri "$base/deviceManagement/deviceCompliancePolicies" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Administrative Templates' `
            -ResourceType 'Group Policy Configuration' `
            -ResourceUri "$base/deviceManagement/groupPolicyConfigurations" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Endpoint Security' `
            -ResourceType 'Endpoint Security Intent' `
            -ResourceUri "$base/deviceManagement/intents" `
            -SelectFields 'id,displayName,description,lastModifiedDateTime' `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'PowerShell Scripts' `
            -ResourceType 'Device Management Script' `
            -ResourceUri "$base/deviceManagement/deviceManagementScripts" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Shell Scripts' `
            -ResourceType 'Device Shell Script' `
            -ResourceUri "$base/deviceManagement/deviceShellScripts" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Custom Attributes' `
            -ResourceType 'macOS Custom Attribute Script' `
            -ResourceUri "$base/deviceManagement/deviceCustomAttributeShellScripts" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Remediations' `
            -ResourceType 'Device Health Script' `
            -ResourceUri "$base/deviceManagement/deviceHealthScripts" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Feature Updates' `
            -ResourceType 'Windows Feature Update Profile' `
            -ResourceUri "$base/deviceManagement/windowsFeatureUpdateProfiles" `
            -SelectFields 'id,displayName,description,featureUpdateVersion,createdDateTime,lastModifiedDateTime' `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Quality Updates' `
            -ResourceType 'Windows Quality Update Profile' `
            -ResourceUri "$base/deviceManagement/windowsQualityUpdateProfiles" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Driver Updates' `
            -ResourceType 'Windows Driver Update Profile' `
            -ResourceUri "$base/deviceManagement/windowsDriverUpdateProfiles" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Windows Autopilot' `
            -ResourceType 'Autopilot Deployment Profile' `
            -ResourceUri "$base/deviceManagement/windowsAutopilotDeploymentProfiles" `
            -SelectFields $standardFields `
            -SupportsScopeTags
        New-IntuneResourceDefinition `
            -Category 'Enrollment' `
            -ResourceType 'Enrollment Configuration' `
            -ResourceUri "$base/deviceManagement/deviceEnrollmentConfigurations" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Policy Sets' `
            -ResourceType 'Policy Set' `
            -ResourceUri "$base/deviceAppManagement/policySets" `
            -SelectFields $standardFields
        New-IntuneResourceDefinition `
            -Category 'Terms and Conditions' `
            -ResourceType 'Terms and Conditions' `
            -ResourceUri "$base/deviceManagement/termsAndConditions" `
            -SelectFields $standardFields
    )
}

function Get-GraphObjectProperty {
    param(
        [Parameter()]
        [object]$InputObject,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in $InputObject.Keys) {
            if ([string]$key -ieq $Name) {
                return $InputObject[$key]
            }
        }

        return $null
    }

    $property = $InputObject.PSObject.Properties |
        Where-Object { $_.Name -ieq $Name } |
        Select-Object -First 1

    if ($property) {
        return $property.Value
    }

    return $null
}

function Test-GraphObjectProperty {
    param(
        [Parameter()]
        [object]$InputObject,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $false
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($key in $InputObject.Keys) {
            if ([string]$key -ieq $Name) {
                return $true
            }
        }

        return $false
    }

    return [bool](
        $InputObject.PSObject.Properties |
            Where-Object { $_.Name -ieq $Name } |
            Select-Object -First 1
    )
}

function ConvertTo-GraphBatchUrl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter()]
        [ValidateSet('v1.0', 'beta')]
        [string]$ApiVersion = 'beta'
    )

    $absoluteUri = $null

    if (
        [System.Uri]::TryCreate(
            $Uri,
            [System.UriKind]::Absolute,
            [ref]$absoluteUri
        )
    ) {
        $relativeUrl = [string]$absoluteUri.PathAndQuery
        $versionPrefix = "/$ApiVersion"

        if ($relativeUrl.StartsWith($versionPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            $relativeUrl = $relativeUrl.Substring($versionPrefix.Length)
        }

        if (-not $relativeUrl.StartsWith('/')) {
            $relativeUrl = "/$relativeUrl"
        }

        return $relativeUrl
    }

    if (-not $Uri.StartsWith('/')) {
        return "/$Uri"
    }

    return $Uri
}

function Get-GraphResponseHeader {
    param(
        [Parameter()]
        [object]$Headers,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    return Get-GraphObjectProperty -InputObject $Headers -Name $Name
}

function Get-GraphBatchErrorMessage {
    param(
        [Parameter()]
        [object]$Body,

        [Parameter()]
        [int]$Status
    )

    $errorObject = Get-GraphObjectProperty -InputObject $Body -Name 'error'
    $message = Get-GraphObjectProperty -InputObject $errorObject -Name 'message'

    if (-not [string]::IsNullOrWhiteSpace([string]$message)) {
        return [string]$message
    }

    return "Microsoft Graph batch subrequest failed with HTTP status $Status."
}

function Invoke-GraphBatch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$Requests,

        [Parameter()]
        [ValidateSet('v1.0', 'beta')]
        [string]$ApiVersion = 'beta',

        [Parameter()]
        [ValidateRange(1, 20)]
        [int]$BatchSize = 20,

        [Parameter()]
        [ValidateRange(0, 10)]
        [int]$MaximumRetryCount = 5
    )

    $allResponses = New-Object System.Collections.Generic.List[object]

    if ($Requests.Count -eq 0) {
        return $allResponses.ToArray()
    }

    for ($offset = 0; $offset -lt $Requests.Count; $offset += $BatchSize) {
        $lastIndex = [math]::Min(
            $offset + $BatchSize - 1,
            $Requests.Count - 1
        )

        $pendingRequests = @($Requests[$offset..$lastIndex])
        $retryNumber = 0

        while ($pendingRequests.Count -gt 0) {
            $batchBody = @{
                requests = @(
                    foreach ($request in $pendingRequests) {
                        $batchEntry = @{
                            id     = [string]$request.Id
                            method = [string]$request.Method
                            url    = [string]$request.Url
                        }

                        if (
                            (Test-GraphObjectProperty -InputObject $request -Name 'Headers') -and
                            $null -ne $request.Headers
                        ) {
                            $batchEntry['headers'] = $request.Headers
                        }

                        $batchEntry
                    }
                )
            }

            $batchUri = "https://graph.microsoft.com/$ApiVersion/`$batch"
            $batchResponse = $null
            $batchRequestAttempt = 0

            while ($true) {
                try {
                    $batchResponse = Invoke-MgGraphRequest `
                        -Method POST `
                        -Uri $batchUri `
                        -Body ($batchBody | ConvertTo-Json -Depth 20 -Compress) `
                        -ContentType 'application/json' `
                        -OutputType PSObject `
                        -ErrorAction Stop

                    break
                }
                catch {
                    if ($batchRequestAttempt -ge $MaximumRetryCount) {
                        throw
                    }

                    $batchRequestAttempt++
                    $batchDelay = [math]::Min(
                        60,
                        [math]::Pow(2, $batchRequestAttempt)
                    )

                    Write-Verbose (
                        'The Graph batch request failed. Waiting {0} second(s) before retry {1} of {2}. {3}' -f
                        $batchDelay,
                        $batchRequestAttempt,
                        $MaximumRetryCount,
                        (Get-GraphErrorMessage -ErrorRecord $_)
                    )

                    Start-Sleep -Seconds $batchDelay
                }
            }

            $responseItems = @(
                Get-GraphObjectProperty `
                    -InputObject $batchResponse `
                    -Name 'responses'
            )

            $requestLookup = @{}

            foreach ($request in $pendingRequests) {
                $requestLookup[[string]$request.Id] = $request
            }

            $seenResponseIds = @{}
            $retryRequests = New-Object System.Collections.Generic.List[object]
            $longestRetryAfter = 0

            foreach ($response in $responseItems) {
                $responseId = [string](
                    Get-GraphObjectProperty -InputObject $response -Name 'id'
                )

                if (-not $requestLookup.ContainsKey($responseId)) {
                    Write-Verbose "Graph returned an unknown batch response ID: $responseId"
                    continue
                }

                $seenResponseIds[$responseId] = $true
                $matchingRequest = $requestLookup[$responseId]
                $responseStatus = [int](
                    Get-GraphObjectProperty -InputObject $response -Name 'status'
                )
                $responseBody = Get-GraphObjectProperty `
                    -InputObject $response `
                    -Name 'body'
                $responseHeaders = Get-GraphObjectProperty `
                    -InputObject $response `
                    -Name 'headers'

                if ($responseStatus -ge 200 -and $responseStatus -lt 300) {
                    $allResponses.Add(
                        [pscustomobject]@{
                            Id      = $responseId
                            Status  = $responseStatus
                            Request = $matchingRequest
                            Body    = $responseBody
                            Headers = $responseHeaders
                            Error   = $null
                        }
                    )

                    continue
                }

                $isTransient = $responseStatus -in @(429, 500, 502, 503, 504)

                if ($isTransient -and $retryNumber -lt $MaximumRetryCount) {
                    $retryRequests.Add($matchingRequest)
                    $retryAfterText = Get-GraphResponseHeader `
                        -Headers $responseHeaders `
                        -Name 'Retry-After'
                    $retryAfterSeconds = 0

                    if (
                        [int]::TryParse(
                            [string]$retryAfterText,
                            [ref]$retryAfterSeconds
                        ) -and
                        $retryAfterSeconds -gt $longestRetryAfter
                    ) {
                        $longestRetryAfter = $retryAfterSeconds
                    }

                    continue
                }

                $allResponses.Add(
                    [pscustomobject]@{
                        Id      = $responseId
                        Status  = $responseStatus
                        Request = $matchingRequest
                        Body    = $responseBody
                        Headers = $responseHeaders
                        Error   = Get-GraphBatchErrorMessage `
                            -Body $responseBody `
                            -Status $responseStatus
                    }
                )
            }

            foreach ($request in $pendingRequests) {
                $requestId = [string]$request.Id

                if ($seenResponseIds.ContainsKey($requestId)) {
                    continue
                }

                if ($retryNumber -lt $MaximumRetryCount) {
                    $retryRequests.Add($request)
                }
                else {
                    $allResponses.Add(
                        [pscustomobject]@{
                            Id      = $requestId
                            Status  = 0
                            Request = $request
                            Body    = $null
                            Headers = $null
                            Error   = 'Microsoft Graph did not return a response for this batch subrequest.'
                        }
                    )
                }
            }

            $pendingRequests = @($retryRequests.ToArray())

            if ($pendingRequests.Count -gt 0) {
                $retryNumber++

                if ($longestRetryAfter -le 0) {
                    $longestRetryAfter = [math]::Min(
                        60,
                        [math]::Pow(2, $retryNumber)
                    )
                }

                Write-Verbose (
                    'Waiting {0} second(s) before retrying {1} failed batch subrequest(s).' -f
                    $longestRetryAfter,
                    $pendingRequests.Count
                )

                Start-Sleep -Seconds $longestRetryAfter
            }
        }
    }

    return $allResponses.ToArray()
}

function Get-IntuneResourceCollectionsBatched {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$Definitions,

        [Parameter()]
        [ValidateRange(1, 20)]
        [int]$BatchSize = 20,

        [Parameter()]
        [ValidateRange(0, 10)]
        [int]$MaximumRetryCount = 5
    )

    $states = @{}
    $pendingRequests = New-Object System.Collections.Generic.List[object]
    $requestSequence = 0

    for ($index = 0; $index -lt $Definitions.Count; $index++) {
        $definition = $Definitions[$index]
        $key = [string]$index
        $relativeResourceUrl = ConvertTo-GraphBatchUrl `
            -Uri $definition.ResourceUri `
            -ApiVersion beta
        $fullSelectFields = [string]$definition.SelectFields

        if ($definition.SupportsScopeTags) {
            $fullSelectFields = '{0},roleScopeTagIds' -f $fullSelectFields
        }

        # Tier 1: select + scope tags + $expand=assignments
        # Tier 2: select + scope tags
        # Tier 3: original select only (used if scope tags are rejected)
        $standardUrl = '{0}?$select={1}' -f $relativeResourceUrl, $fullSelectFields
        $expandedUrl = '{0}&$expand=assignments' -f $standardUrl
        $basicUrl = '{0}?$select={1}' -f $relativeResourceUrl, $definition.SelectFields

        $states[$key] = [pscustomobject]@{
            Key                       = $key
            Definition                = $definition
            Resources                 = New-Object System.Collections.Generic.List[object]
            Status                    = 'Pending'
            Error                     = $null
            ExpandedAssignments       = $true
            ExpandFallbackReason      = $null
            FallbackAttempted         = $false
            BasicAttempted            = $false
            CollectionPages           = 0
            CollectionStarted         = [datetime]::UtcNow
            CollectionDurationSeconds = 0.0
            AssignmentStarted         = $null
            AssignmentEnded           = $null
            AssignmentSubrequests     = 0
            AssignmentFailures        = 0
        }

        $requestSequence++
        $pendingRequests.Add(
            [pscustomobject]@{
                Id         = [string]$requestSequence
                Method     = 'GET'
                Url        = $expandedUrl
                StateKey   = $key
                Mode       = 'Expanded'
                PageNumber = 1
                StandardUrl = $standardUrl
                BasicUrl    = $basicUrl
            }
        )
    }

    while ($pendingRequests.Count -gt 0) {
        $responses = @(
            Invoke-GraphBatch `
                -Requests $pendingRequests.ToArray() `
                -ApiVersion beta `
                -BatchSize $BatchSize `
                -MaximumRetryCount $MaximumRetryCount
        )

        $nextRequests = New-Object System.Collections.Generic.List[object]

        foreach ($response in $responses) {
            $request = $response.Request
            $state = $states[[string]$request.StateKey]

            if ($response.Status -ge 200 -and $response.Status -lt 300) {
                $items = @(
                    Get-GraphObjectProperty `
                        -InputObject $response.Body `
                        -Name 'value'
                )

                foreach ($item in $items) {
                    if ($null -ne $item) {
                        $state.Resources.Add($item)
                    }
                }

                $state.CollectionPages++
                $nextLink = [string](
                    Get-GraphObjectProperty `
                        -InputObject $response.Body `
                        -Name '@odata.nextLink'
                )

                if (-not [string]::IsNullOrWhiteSpace($nextLink)) {
                    $requestSequence++
                    $nextRequests.Add(
                        [pscustomobject]@{
                            Id          = [string]$requestSequence
                            Method      = 'GET'
                            Url         = ConvertTo-GraphBatchUrl `
                                -Uri $nextLink `
                                -ApiVersion beta
                            StateKey    = $request.StateKey
                            Mode        = $request.Mode
                            PageNumber  = [int]$request.PageNumber + 1
                            StandardUrl = $request.StandardUrl
                            BasicUrl    = $request.BasicUrl
                        }
                    )
                }
                else {
                    $state.Status = 'Success'
                    $state.ExpandedAssignments = $request.Mode -eq 'Expanded'
                    $state.CollectionDurationSeconds = [math]::Round(
                        ([datetime]::UtcNow - $state.CollectionStarted).TotalSeconds,
                        3
                    )
                }

                continue
            }

            if (
                $request.Mode -eq 'Expanded' -and
                -not $state.FallbackAttempted
            ) {
                $state.Resources.Clear()
                $state.CollectionPages = 0
                $state.FallbackAttempted = $true
                $state.ExpandedAssignments = $false
                $state.ExpandFallbackReason = $response.Error
                $requestSequence++

                Write-Verbose (
                    'Expanded assignments are unavailable for {0}; retrying the collection without $expand. {1}' -f
                    $state.Definition.ResourceType,
                    $response.Error
                )

                $nextRequests.Add(
                    [pscustomobject]@{
                        Id          = [string]$requestSequence
                        Method      = 'GET'
                        Url         = $request.StandardUrl
                        StateKey    = $request.StateKey
                        Mode        = 'Standard'
                        PageNumber  = 1
                        StandardUrl = $request.StandardUrl
                        BasicUrl    = $request.BasicUrl
                    }
                )

                continue
            }

            if (
                $state.Definition.SupportsScopeTags -and
                $request.Mode -ne 'Basic' -and
                -not $state.BasicAttempted
            ) {
                # Scope tag IDs may not be selectable on this endpoint. Retry
                # with the original select list so the endpoint still works.
                $state.Resources.Clear()
                $state.CollectionPages = 0
                $state.BasicAttempted = $true
                $state.FallbackAttempted = $true
                $state.ExpandedAssignments = $false
                $state.ExpandFallbackReason = $response.Error
                $requestSequence++

                Write-Verbose (
                    'Retrying {0} without scope tag IDs. {1}' -f
                    $state.Definition.ResourceType,
                    $response.Error
                )

                $nextRequests.Add(
                    [pscustomobject]@{
                        Id          = [string]$requestSequence
                        Method      = 'GET'
                        Url         = $request.BasicUrl
                        StateKey    = $request.StateKey
                        Mode        = 'Basic'
                        PageNumber  = 1
                        StandardUrl = $request.StandardUrl
                        BasicUrl    = $request.BasicUrl
                    }
                )

                continue
            }

            $state.Resources.Clear()
            $state.Status = 'Failed'
            $state.Error = $response.Error
            $state.CollectionDurationSeconds = [math]::Round(
                ([datetime]::UtcNow - $state.CollectionStarted).TotalSeconds,
                3
            )
        }

        $pendingRequests = $nextRequests
    }

    return $states
}

function Test-AssignmentFilterId {
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$FilterId
    )

    # Intune can return null, an empty string, or an all-zero GUID when no
    # assignment filter is applied.
    if ([string]::IsNullOrWhiteSpace($FilterId)) {
        return $false
    }

    if ($FilterId -eq '00000000-0000-0000-0000-000000000000') {
        return $false
    }

    return $true
}

function ConvertTo-FilterModeText {
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$FilterType
    )

    if ([string]::IsNullOrWhiteSpace($FilterType)) {
        return 'Unknown'
    }

    switch ($FilterType.ToLowerInvariant()) {
        'include' { return 'Include' }
        'exclude' { return 'Exclude' }
        'none'    { return 'None' }
        default   { return $FilterType }
    }
}

function Get-GroupTargetSide {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupKindLookup,

        [Parameter(Mandatory = $true)]
        [string]$GroupId
    )

    # 'User' and 'Device' record whether the group was reached through the
    # user or the device; 'Group' is used when a group itself is searched.
    if ($GroupKindLookup.ContainsKey($GroupId)) {
        return [string]$GroupKindLookup[$GroupId]
    }

    return 'Group'
}

function Get-DeviceTargetMatch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Target,

        [Parameter(Mandatory = $true)]
        [string]$SearchObjectType,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$DeviceIdLookup
    )

    $result = [pscustomobject]@{
        TargetId    = $null
        TargetName  = $null
        IsMatch     = $false
        MatchReason = $null
    }

    $candidatePropertyNames = @(
        'deviceId'
        'managedDeviceId'
        'azureADDeviceId'
        'azureAdDeviceId'
    )

    foreach ($propertyName in $candidatePropertyNames) {
        $candidateId = [string](
            Get-GraphObjectProperty `
                -InputObject $Target `
                -Name $propertyName
        )

        if ([string]::IsNullOrWhiteSpace($candidateId)) {
            continue
        }

        $result.TargetId = $candidateId
        $result.TargetName = $candidateId
        $candidateKey = $candidateId.ToLowerInvariant()

        if (
            $SearchObjectType -eq 'Device' -and
            $DeviceIdLookup.ContainsKey($candidateKey)
        ) {
            $idType = [string]$DeviceIdLookup[$candidateKey]
            $result.IsMatch = $true
            $result.TargetName = $idType
            $result.MatchReason = "Assigned directly to selected device using $idType"
            break
        }
    }

    return $result
}

function Get-AssignmentTargetEvaluation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Assignment,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupLookup,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Group', 'User', 'Device')]
        [string]$SearchObjectType,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$SearchObjectId,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$DeviceIdLookup,

        [Parameter()]
        [hashtable]$GroupKindLookup = @{},

        [Parameter()]
        [AllowEmptyString()]
        [string]$PrimaryUserId = ''
    )

    $target = Get-GraphObjectProperty -InputObject $Assignment -Name 'target'

    if (-not $target) {
        return [pscustomobject]@{
            IsMatch        = $false
            AssignmentMode = 'Unknown'
            TargetType     = 'Unknown'
            TargetSide     = 'Unknown'
            AppliesVia     = $null
            TargetId       = $null
            TargetName     = $null
            MatchReason    = $null
            FilterId       = $null
            FilterType     = $null
            FilterMode     = $null
        }
    }

    $odataType = [string](
        Get-GraphObjectProperty -InputObject $target -Name '@odata.type'
    )
    $targetType = $odataType -replace '^#microsoft.graph\.', ''
    $assignmentMode = 'Include'
    $targetId = $null
    $targetName = $null
    $matchReason = $null
    $isMatch = $false
    $targetSide = 'Unknown'
    $hasPrimaryUser = -not [string]::IsNullOrWhiteSpace($PrimaryUserId)

    if ($targetType -match 'exclusionGroupAssignmentTarget$') {
        $assignmentMode = 'Exclude'
        $targetId = [string](
            Get-GraphObjectProperty -InputObject $target -Name 'groupId'
        )

        if ($GroupLookup.ContainsKey($targetId)) {
            $targetName = [string]$GroupLookup[$targetId]
            $targetSide = Get-GroupTargetSide `
                -GroupKindLookup $GroupKindLookup `
                -GroupId $targetId
            $isMatch = $true
            $matchReason = "Excluded through group: $targetName"
        }
        else {
            $targetName = $targetId
        }
    }
    elseif ($targetType -match 'groupAssignmentTarget$') {
        $targetId = [string](
            Get-GraphObjectProperty -InputObject $target -Name 'groupId'
        )

        if ($GroupLookup.ContainsKey($targetId)) {
            $targetName = [string]$GroupLookup[$targetId]
            $targetSide = Get-GroupTargetSide `
                -GroupKindLookup $GroupKindLookup `
                -GroupId $targetId
            $isMatch = $true

            if ($SearchObjectType -eq 'User') {
                $matchReason = "Assigned through user group membership: $targetName"
            }
            elseif ($SearchObjectType -eq 'Device') {
                if ($targetSide -eq 'User') {
                    $matchReason = "Assigned through primary user group membership: $targetName"
                }
                else {
                    $matchReason = "Assigned through device group membership: $targetName"
                }
            }
            elseif ($targetId -eq $SearchObjectId) {
                $matchReason = "Assigned directly to selected group: $targetName"
            }
            else {
                $matchReason = "Assigned through parent group: $targetName"
            }
        }
        else {
            $targetName = $targetId
        }
    }
    elseif ($targetType -match 'allLicensedUsersAssignmentTarget$') {
        $targetName = 'All licensed users'
        $targetSide = 'User'

        if ($SearchObjectType -eq 'User') {
            $isMatch = $true
            $matchReason = 'Assigned to all licensed users'
        }
        elseif ($SearchObjectType -eq 'Device' -and $hasPrimaryUser) {
            $isMatch = $true
            $matchReason = 'Assigned to all licensed users (applies through the primary user)'
        }
    }
    elseif ($targetType -match 'allDevicesAssignmentTarget$') {
        $targetName = 'All devices'
        $targetSide = 'Device'

        if ($SearchObjectType -eq 'Device') {
            $isMatch = $true
            $matchReason = 'Assigned to all devices'
        }
    }
    elseif ($targetType -match 'userAssignmentTarget$') {
        $targetId = [string](
            Get-GraphObjectProperty -InputObject $target -Name 'userId'
        )
        $targetName = $targetId
        $targetSide = 'User'

        if (
            $SearchObjectType -eq 'User' -and
            $targetId -eq $SearchObjectId
        ) {
            $isMatch = $true
            $matchReason = 'Assigned directly to selected user'
        }
        elseif (
            $SearchObjectType -eq 'Device' -and
            $hasPrimaryUser -and
            $targetId -eq $PrimaryUserId
        ) {
            $isMatch = $true
            $matchReason = "Assigned directly to the device's primary user"
        }
    }
    elseif ($targetType -match 'deviceAssignmentTarget$') {
        $deviceMatch = Get-DeviceTargetMatch `
            -Target $target `
            -SearchObjectType $SearchObjectType `
            -DeviceIdLookup $DeviceIdLookup

        $targetSide = 'Device'
        $targetId = $deviceMatch.TargetId
        $targetName = $deviceMatch.TargetName
        $isMatch = $deviceMatch.IsMatch
        $matchReason = $deviceMatch.MatchReason
    }
    elseif (Test-GraphObjectProperty -InputObject $target -Name 'groupId') {
        $targetId = [string](
            Get-GraphObjectProperty -InputObject $target -Name 'groupId'
        )

        if ($GroupLookup.ContainsKey($targetId)) {
            $targetName = [string]$GroupLookup[$targetId]
            $targetSide = Get-GroupTargetSide `
                -GroupKindLookup $GroupKindLookup `
                -GroupId $targetId
            $isMatch = $true
            $matchReason = "Assigned through group: $targetName"
        }
        else {
            $targetName = $targetId
        }
    }
    elseif (Test-GraphObjectProperty -InputObject $target -Name 'userId') {
        $targetId = [string](
            Get-GraphObjectProperty -InputObject $target -Name 'userId'
        )
        $targetName = $targetId
        $targetSide = 'User'

        if (
            $SearchObjectType -eq 'User' -and
            $targetId -eq $SearchObjectId
        ) {
            $isMatch = $true
            $matchReason = 'Assigned directly to selected user'
        }
        elseif (
            $SearchObjectType -eq 'Device' -and
            $hasPrimaryUser -and
            $targetId -eq $PrimaryUserId
        ) {
            $isMatch = $true
            $matchReason = "Assigned directly to the device's primary user"
        }
    }
    else {
        $deviceMatch = Get-DeviceTargetMatch `
            -Target $target `
            -SearchObjectType $SearchObjectType `
            -DeviceIdLookup $DeviceIdLookup

        $targetSide = 'Device'
        $targetId = $deviceMatch.TargetId
        $targetName = $deviceMatch.TargetName
        $isMatch = $deviceMatch.IsMatch
        $matchReason = $deviceMatch.MatchReason

        if ([string]::IsNullOrWhiteSpace($targetName)) {
            $targetName = $targetType
            $targetSide = 'Unknown'
        }
    }

    $appliesVia = $null

    if ($isMatch) {
        if ($SearchObjectType -eq 'Device' -and $targetSide -eq 'User') {
            $appliesVia = 'Primary user'
        }
        elseif ($SearchObjectType -eq 'Device') {
            $appliesVia = 'Device'
        }
        elseif ($SearchObjectType -eq 'User') {
            $appliesVia = 'User'
        }
        else {
            $appliesVia = 'Group'
        }
    }

    $filterId = [string](
        Get-GraphObjectProperty `
            -InputObject $target `
            -Name 'deviceAndAppManagementAssignmentFilterId'
    )
    $filterType = [string](
        Get-GraphObjectProperty `
            -InputObject $target `
            -Name 'deviceAndAppManagementAssignmentFilterType'
    )
    $filterMode = $null

    if (Test-AssignmentFilterId -FilterId $filterId) {
        $filterMode = ConvertTo-FilterModeText -FilterType $filterType
    }
    else {
        # No filter is applied; normalize null/empty/all-zero GUID values.
        $filterId = $null
        $filterType = $null
    }

    return [pscustomobject]@{
        IsMatch        = $isMatch
        AssignmentMode = $assignmentMode
        TargetType     = $targetType
        TargetSide     = $targetSide
        AppliesVia     = $appliesVia
        TargetId       = $targetId
        TargetName     = $targetName
        MatchReason    = $matchReason
        FilterId       = $filterId
        FilterType     = $filterType
        FilterMode     = $filterMode
    }
}

function Get-ResourceScopeTagText {
    param(
        [Parameter()]
        [object]$Resource
    )

    if (-not (Test-GraphObjectProperty -InputObject $Resource -Name 'roleScopeTagIds')) {
        return $null
    }

    $tagIds = @(
        Get-GraphObjectProperty -InputObject $Resource -Name 'roleScopeTagIds'
    )

    if ($tagIds.Count -eq 0) {
        return $null
    }

    $names = New-Object System.Collections.Generic.List[string]

    foreach ($tagId in $tagIds) {
        $tagKey = [string]$tagId

        if (
            $null -ne $script:ScopeTagLookup -and
            $script:ScopeTagLookup.ContainsKey($tagKey)
        ) {
            $names.Add([string]$script:ScopeTagLookup[$tagKey])
        }
        else {
            $names.Add($tagKey)
        }
    }

    return ($names.ToArray() -join '; ')
}

function ConvertTo-FilterUsageRow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Assignment,

        [Parameter(Mandatory = $true)]
        [object]$Resource,

        [Parameter(Mandatory = $true)]
        [object]$Definition,

        [Parameter(Mandatory = $true)]
        [object]$TargetEvaluation
    )

    return [pscustomobject]@{
        FilterName               = $null
        FilterId                 = $TargetEvaluation.FilterId
        FilterPlatform           = $null
        FilterMode               = $TargetEvaluation.FilterMode
        FilterRule               = $null
        Category                 = $Definition.Category
        ResourceType             = $Definition.ResourceType
        ResourceName             = Get-ObjectDisplayName -InputObject $Resource
        ResourceId               = [string](
            Get-GraphObjectProperty -InputObject $Resource -Name 'id'
        )
        ScopeTags                = Get-ResourceScopeTagText -Resource $Resource
        AssignmentId             = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'id'
        )
        Intent                   = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'intent'
        )
        AssignmentMode           = $TargetEvaluation.AssignmentMode
        TargetType               = $TargetEvaluation.TargetType
        TargetName               = $TargetEvaluation.TargetName
        TargetId                 = $TargetEvaluation.TargetId
        MatchesSearchedObject    = [bool]$TargetEvaluation.IsMatch
        MatchReason              = $TargetEvaluation.MatchReason
        FilterRuleMatchesDevice  = 'N/A'
        FilterAllowsDevice       = 'N/A'
        LastModifiedDateTime     = Get-GraphObjectProperty `
            -InputObject $Resource `
            -Name 'lastModifiedDateTime'
        GraphEndpoint            = $Definition.ResourceUri
    }
}

function ConvertTo-MatchingAssignmentResult {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Assignment,

        [Parameter(Mandatory = $true)]
        [object]$Resource,

        [Parameter(Mandatory = $true)]
        [object]$Definition,

        [Parameter(Mandatory = $true)]
        [object]$TargetEvaluation
    )

    $targetEvaluation = $TargetEvaluation

    $assignmentSettings = $null
    $settings = Get-GraphObjectProperty -InputObject $Assignment -Name 'settings'

    if ($null -ne $settings) {
        try {
            $assignmentSettings = $settings | ConvertTo-Json -Depth 20 -Compress
        }
        catch {
            $assignmentSettings = [string]$settings
        }
    }

    return [pscustomobject]@{
        Category                = $Definition.Category
        ResourceType            = $Definition.ResourceType
        ResourceName            = Get-ObjectDisplayName -InputObject $Resource
        ResourceId              = [string](
            Get-GraphObjectProperty -InputObject $Resource -Name 'id'
        )
        ResourceODataType       = [string](
            Get-GraphObjectProperty -InputObject $Resource -Name '@odata.type'
        )
        ResourceEffective       = $null
        EffectiveResult         = $null
        AssignmentId            = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'id'
        )
        AssignmentMode          = $targetEvaluation.AssignmentMode
        Intent                  = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'intent'
        )
        AppliesVia              = $targetEvaluation.AppliesVia
        TargetType              = $targetEvaluation.TargetType
        TargetSide              = $targetEvaluation.TargetSide
        TargetName              = $targetEvaluation.TargetName
        TargetId                = $targetEvaluation.TargetId
        MatchReason             = $targetEvaluation.MatchReason
        FilterMode              = $targetEvaluation.FilterMode
        FilterType              = $targetEvaluation.FilterType
        FilterId                = $targetEvaluation.FilterId
        FilterName              = $null
        FilterPlatform          = $null
        FilterRule              = $null
        FilterRuleMatchesDevice = 'N/A'
        FilterAllowsDevice      = 'N/A'
        ScopeTags               = Get-ResourceScopeTagText -Resource $Resource
        AssignmentSettings      = $assignmentSettings
        CreatedDateTime         = Get-GraphObjectProperty `
            -InputObject $Resource `
            -Name 'createdDateTime'
        LastModifiedDateTime    = Get-GraphObjectProperty `
            -InputObject $Resource `
            -Name 'lastModifiedDateTime'
        GraphEndpoint           = $Definition.ResourceUri
    }
}

function ConvertTo-AllAssignmentRow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Assignment,

        [Parameter(Mandatory = $true)]
        [object]$Resource,

        [Parameter(Mandatory = $true)]
        [object]$Definition,

        [Parameter(Mandatory = $true)]
        [object]$TargetEvaluation
    )

    # Lightweight record of every assignment in the tenant. It is used only
    # for the cleanup report (deleted/empty groups, duplicates, overlaps).
    return [pscustomobject]@{
        Category       = $Definition.Category
        ResourceType   = $Definition.ResourceType
        ResourceName   = Get-ObjectDisplayName -InputObject $Resource
        ResourceId     = [string](
            Get-GraphObjectProperty -InputObject $Resource -Name 'id'
        )
        AssignmentId   = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'id'
        )
        Intent         = [string](
            Get-GraphObjectProperty -InputObject $Assignment -Name 'intent'
        )
        AssignmentMode = $TargetEvaluation.AssignmentMode
        TargetType     = $TargetEvaluation.TargetType
        TargetId       = $TargetEvaluation.TargetId
        TargetName     = $TargetEvaluation.TargetName
        FilterId       = $TargetEvaluation.FilterId
        FilterMode     = $TargetEvaluation.FilterMode
    }
}

function Add-MatchingAssignments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$Assignments,

        [Parameter(Mandatory = $true)]
        [object]$Resource,

        [Parameter(Mandatory = $true)]
        [object]$Definition,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupLookup,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Group', 'User', 'Device')]
        [string]$SearchObjectType,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$SearchObjectId,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$DeviceIdLookup,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$ResultList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$FilterUsageList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$AllAssignmentList,

        [Parameter(Mandatory = $true)]
        [object]$TrackerEntry,

        [Parameter()]
        [hashtable]$GroupKindLookup = @{},

        [Parameter()]
        [AllowEmptyString()]
        [string]$PrimaryUserId = ''
    )

    foreach ($assignment in $Assignments) {
        if ($null -eq $assignment) {
            continue
        }

        $TrackerEntry.AssignmentCount++

        $targetEvaluation = Get-AssignmentTargetEvaluation `
            -Assignment $assignment `
            -GroupLookup $GroupLookup `
            -SearchObjectType $SearchObjectType `
            -SearchObjectId $SearchObjectId `
            -DeviceIdLookup $DeviceIdLookup `
            -GroupKindLookup $GroupKindLookup `
            -PrimaryUserId $PrimaryUserId

        $AllAssignmentList.Add(
            (
                ConvertTo-AllAssignmentRow `
                    -Assignment $assignment `
                    -Resource $Resource `
                    -Definition $Definition `
                    -TargetEvaluation $targetEvaluation
            )
        )

        # Record every assignment that uses a filter, whether or not it
        # targets the searched object, to build the environment-wide report.
        if (Test-AssignmentFilterId -FilterId $targetEvaluation.FilterId) {
            $FilterUsageList.Add(
                (
                    ConvertTo-FilterUsageRow `
                        -Assignment $assignment `
                        -Resource $Resource `
                        -Definition $Definition `
                        -TargetEvaluation $targetEvaluation
                )
            )
        }

        if ($targetEvaluation.IsMatch) {
            $ResultList.Add(
                (
                    ConvertTo-MatchingAssignmentResult `
                        -Assignment $assignment `
                        -Resource $Resource `
                        -Definition $Definition `
                        -TargetEvaluation $targetEvaluation
                )
            )
        }
    }
}

function Set-EffectiveAssignmentResults {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$ResultList
    )

    # Works out the net outcome for each resource from the matching rows:
    #  - An exclusion blocks include assignments on the same side only. Intune
    #    does not evaluate exclusions across user and device groups.
    #  - For device searches, an include row whose filter excludes the device
    #    (FilterAllowsDevice = No) does not apply.
    $resourceGroups = @(
        $ResultList.ToArray() |
            Group-Object -Property {
                '{0}|{1}|{2}' -f $_.Category, $_.ResourceType, $_.ResourceId
            }
    )

    foreach ($resourceGroup in $resourceGroups) {
        $rows = @($resourceGroup.Group)
        $includeRows = @($rows | Where-Object { $_.AssignmentMode -eq 'Include' })
        $excludeRows = @($rows | Where-Object { $_.AssignmentMode -eq 'Exclude' })
        $resourceApplies = $false

        foreach ($includeRow in $includeRows) {
            $blockingRows = @(
                $excludeRows |
                    Where-Object { $_.TargetSide -eq $includeRow.TargetSide }
            )

            if ($blockingRows.Count -gt 0) {
                $blockingNames = @(
                    $blockingRows |
                        ForEach-Object { [string]$_.TargetName } |
                        Sort-Object -Unique
                ) -join ', '
                $includeRow.EffectiveResult = "Blocked by exclusion: $blockingNames"
                continue
            }

            $hasFilter = -not [string]::IsNullOrWhiteSpace([string]$includeRow.FilterId)
            $filterLabel = '{0} filter "{1}"' -f $includeRow.FilterMode, $includeRow.FilterName

            if ($hasFilter -and $includeRow.FilterAllowsDevice -eq 'No') {
                $includeRow.EffectiveResult = "Filtered out: the device does not satisfy $filterLabel"
                continue
            }

            $resourceApplies = $true

            if (-not $hasFilter) {
                $includeRow.EffectiveResult = 'Applies'
            }
            elseif ($includeRow.FilterAllowsDevice -eq 'Yes') {
                $includeRow.EffectiveResult = "Applies (device satisfies $filterLabel)"
            }
            elseif ($includeRow.FilterAllowsDevice -eq 'Unknown') {
                $includeRow.EffectiveResult = "Applies if $filterLabel allows the device (rule could not be evaluated)"
            }
            else {
                $includeRow.EffectiveResult = "Applies, subject to $filterLabel"
            }
        }

        foreach ($excludeRow in $excludeRows) {
            $blockedRows = @(
                $includeRows |
                    Where-Object { $_.TargetSide -eq $excludeRow.TargetSide }
            )

            if ($blockedRows.Count -gt 0) {
                $excludeRow.EffectiveResult = (
                    'Exclusion in effect (blocks {0} include assignment(s))' -f
                    $blockedRows.Count
                )
            }
            else {
                $excludeRow.EffectiveResult = 'Exclusion matched, but no include assignment on the same side (user or device) matched; Intune does not evaluate exclusions across user and device groups'
            }
        }

        $resourceResult = 'Does not apply'

        if ($resourceApplies) {
            $resourceResult = 'Applies'
        }
        elseif ($includeRows.Count -eq 0) {
            $resourceResult = 'Does not apply (only exclusions matched)'
        }

        foreach ($row in $rows) {
            $row.ResourceEffective = $resourceResult
        }
    }
}

function Get-AssignmentFilterInventory {
    [CmdletBinding()]
    param()

    # Retrieves every assignment filter in the tenant (not only those that are
    # assigned somewhere). The collection is small, so no $select is used.
    return @(
        Get-GraphCollection `
            -Uri 'https://graph.microsoft.com/beta/deviceManagement/assignmentFilters'
    )
}

function Resolve-AssignmentFilters {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$ResultList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$FilterUsageList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$FilterCache,

        [Parameter()]
        [ValidateRange(1, 20)]
        [int]$BatchSize = 20,

        [Parameter()]
        [ValidateRange(0, 10)]
        [int]$MaximumRetryCount = 5
    )

    $allRows = @($ResultList.ToArray()) + @($FilterUsageList.ToArray())

    # Look up (in batches) only the filters that are referenced by an
    # assignment but were not returned by the filter inventory call.
    $missingIds = @(
        $allRows |
            ForEach-Object { [string]$_.FilterId } |
            Where-Object { Test-AssignmentFilterId -FilterId $_ } |
            ForEach-Object { $_.ToLowerInvariant() } |
            Sort-Object -Unique |
            Where-Object { -not $FilterCache.ContainsKey($_) }
    )

    if ($missingIds.Count -gt 0) {
        $requests = New-Object System.Collections.Generic.List[object]
        $sequence = 0

        foreach ($filterId in $missingIds) {
            $sequence++
            $requests.Add(
                [pscustomobject]@{
                    Id       = [string]$sequence
                    Method   = 'GET'
                    Url      = '/deviceManagement/assignmentFilters/{0}' -f $filterId
                    FilterId = $filterId
                }
            )
        }

        $responses = @(
            Invoke-GraphBatch `
                -Requests $requests.ToArray() `
                -ApiVersion beta `
                -BatchSize $BatchSize `
                -MaximumRetryCount $MaximumRetryCount
        )

        foreach ($response in $responses) {
            $filterId = ([string]$response.Request.FilterId).ToLowerInvariant()

            if ($response.Status -ge 200 -and $response.Status -lt 300) {
                $FilterCache[$filterId] = $response.Body
            }
            else {
                $FilterCache[$filterId] = $null
                Write-Verbose "Could not retrieve assignment filter $filterId. $($response.Error)"
            }
        }
    }

    foreach ($row in $allRows) {
        $filterId = [string]$row.FilterId

        if (-not (Test-AssignmentFilterId -FilterId $filterId)) {
            continue
        }

        $cacheKey = $filterId.ToLowerInvariant()
        $filter = $null

        if ($FilterCache.ContainsKey($cacheKey)) {
            $filter = $FilterCache[$cacheKey]
        }

        if ($null -eq $filter) {
            $row.FilterName = '(filter details unavailable)'
            continue
        }

        $row.FilterName = Get-GraphObjectProperty `
            -InputObject $filter `
            -Name 'displayName'
        $row.FilterPlatform = Get-GraphObjectProperty `
            -InputObject $filter `
            -Name 'platform'
        $row.FilterRule = Get-GraphObjectProperty `
            -InputObject $filter `
            -Name 'rule'
    }
}

function Resolve-GroupTargets {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$GroupIds,

        [Parameter()]
        [switch]$IncludeMemberCount,

        [Parameter()]
        [ValidateRange(1, 20)]
        [int]$BatchSize = 20,

        [Parameter()]
        [ValidateRange(0, 10)]
        [int]$MaximumRetryCount = 5
    )

    # Returns a hashtable keyed by group ID: Name, Exists (true/false/null when
    # unknown) and MemberCount (transitive, null when unknown).
    $groupInfo = @{}

    if ($GroupIds.Count -eq 0) {
        return $groupInfo
    }

    $requests = New-Object System.Collections.Generic.List[object]
    $sequence = 0

    foreach ($groupId in $GroupIds) {
        if ($groupId -notmatch '^[0-9a-fA-F-]{36}$') {
            continue
        }

        $groupInfo[$groupId] = [pscustomobject]@{
            Name        = $null
            Exists      = $null
            MemberCount = $null
        }

        $sequence++
        $requests.Add(
            [pscustomobject]@{
                Id      = [string]$sequence
                Method  = 'GET'
                Url     = '/groups/{0}?$select=id,displayName' -f $groupId
                GroupId = $groupId
                Kind    = 'Group'
            }
        )

        if ($IncludeMemberCount) {
            $sequence++
            $requests.Add(
                [pscustomobject]@{
                    Id      = [string]$sequence
                    Method  = 'GET'
                    Url     = '/groups/{0}/transitiveMembers/$count' -f $groupId
                    Headers = @{ ConsistencyLevel = 'eventual' }
                    GroupId = $groupId
                    Kind    = 'Count'
                }
            )
        }
    }

    if ($requests.Count -eq 0) {
        return $groupInfo
    }

    $responses = @(
        Invoke-GraphBatch `
            -Requests $requests.ToArray() `
            -ApiVersion beta `
            -BatchSize $BatchSize `
            -MaximumRetryCount $MaximumRetryCount
    )

    foreach ($response in $responses) {
        $groupId = [string]$response.Request.GroupId
        $info = $groupInfo[$groupId]
        $isSuccess = ($response.Status -ge 200 -and $response.Status -lt 300)

        if ($response.Request.Kind -eq 'Group') {
            if ($isSuccess) {
                $info.Exists = $true
                $info.Name = [string](
                    Get-GraphObjectProperty -InputObject $response.Body -Name 'displayName'
                )
            }
            elseif ($response.Status -eq 404) {
                $info.Exists = $false
            }
            else {
                Write-Verbose "Could not resolve group $groupId. $($response.Error)"
            }
        }
        elseif ($isSuccess) {
            $memberCount = 0

            if ([int]::TryParse([string]$response.Body, [ref]$memberCount)) {
                $info.MemberCount = $memberCount
            }
        }
        else {
            Write-Verbose "Could not count members of group $groupId. $($response.Error)"
        }
    }

    return $groupInfo
}

function Set-FilterUsageTargetNames {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$FilterUsageList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupInfo
    )

    # Group targets that do not match the searched object only carry the group
    # ID. Replace the ID with the group display name when it can be resolved.
    foreach ($row in $FilterUsageList.ToArray()) {
        $targetId = [string]$row.TargetId

        if (
            $row.TargetType -notmatch 'GroupAssignmentTarget$' -or
            [string]::IsNullOrWhiteSpace($targetId) -or
            [string]$row.TargetName -ne $targetId
        ) {
            continue
        }

        if (-not $GroupInfo.ContainsKey($targetId)) {
            $row.TargetName = 'Unresolved group ({0})' -f $targetId
            continue
        }

        $info = $GroupInfo[$targetId]

        if ($info.Exists -eq $true -and -not [string]::IsNullOrWhiteSpace([string]$info.Name)) {
            $row.TargetName = [string]$info.Name
        }
        elseif ($info.Exists -eq $false) {
            $row.TargetName = 'Deleted group ({0})' -f $targetId
        }
        else {
            $row.TargetName = 'Unresolved group ({0})' -f $targetId
        }
    }
}

function Get-ScopeTagLookup {
    [CmdletBinding()]
    param()

    $lookup = @{}
    $tags = @(
        Get-GraphCollection `
            -Uri 'https://graph.microsoft.com/beta/deviceManagement/roleScopeTags'
    )

    foreach ($tag in $tags) {
        $tagId = [string](Get-GraphObjectProperty -InputObject $tag -Name 'id')
        $tagName = [string](Get-GraphObjectProperty -InputObject $tag -Name 'displayName')

        if (-not [string]::IsNullOrWhiteSpace($tagId)) {
            $lookup[$tagId] = $tagName
        }
    }

    return $lookup
}

function New-EndpointStatusRow {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Category,

        [Parameter(Mandatory = $true)]
        [string]$ResourceType,

        [Parameter(Mandatory = $true)]
        [string]$Endpoint,

        [Parameter(Mandatory = $true)]
        [string]$Status,

        [Parameter()]
        [int]$ResourceCount = 0,

        [Parameter()]
        [double]$DurationSeconds = 0,

        [Parameter()]
        [AllowNull()]
        [string]$ErrorMessage
    )

    return [pscustomobject]@{
        Category                  = $Category
        ResourceType              = $ResourceType
        Endpoint                  = $Endpoint
        Status                    = $Status
        ResourceCount             = $ResourceCount
        CollectionPages           = $null
        ExpandedAssignments       = $false
        ExpandFallbackReason      = $null
        AssignmentSubrequests     = 0
        AssignmentFailures        = 0
        CollectionDurationSeconds = [math]::Round($DurationSeconds, 3)
        AssignmentDurationSeconds = 0.0
        TotalDurationSeconds      = [math]::Round($DurationSeconds, 3)
        Error                     = $ErrorMessage
    }
}

function New-AssignmentFilterReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$FilterCache,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$FilterUsageList,

        [Parameter()]
        [hashtable]$FilterEvaluations = @{}
    )

    $usageByFilter = @{}

    foreach ($usage in $FilterUsageList.ToArray()) {
        $key = ([string]$usage.FilterId).ToLowerInvariant()

        if (-not $usageByFilter.ContainsKey($key)) {
            $usageByFilter[$key] = New-Object System.Collections.Generic.List[object]
        }

        $usageByFilter[$key].Add($usage)
    }

    $filterKeys = @(
        @($FilterCache.Keys) + @($usageByFilter.Keys) |
            Sort-Object -Unique
    )

    $report = New-Object System.Collections.Generic.List[object]

    foreach ($key in $filterKeys) {
        $filter = $null
        $usages = @()

        if ($FilterCache.ContainsKey($key)) {
            $filter = $FilterCache[$key]
        }

        if ($usageByFilter.ContainsKey($key)) {
            $usages = @($usageByFilter[$key].ToArray())
        }

        $filterId = $key

        if ($null -ne $filter) {
            $filterId = [string](
                Get-GraphObjectProperty -InputObject $filter -Name 'id'
            )
        }
        elseif ($usages.Count -gt 0) {
            $filterId = [string]$usages[0].FilterId
        }

        $filterName = '(filter details unavailable)'

        if ($null -ne $filter) {
            $filterName = [string](
                Get-GraphObjectProperty -InputObject $filter -Name 'displayName'
            )
        }

        $includeCount = @(
            $usages | Where-Object { $_.FilterMode -eq 'Include' }
        ).Count
        $excludeCount = @(
            $usages | Where-Object { $_.FilterMode -eq 'Exclude' }
        ).Count
        $searchedObjectCount = @(
            $usages | Where-Object { $_.MatchesSearchedObject }
        ).Count
        $resourceCount = @(
            $usages |
                ForEach-Object { [string]$_.ResourceId } |
                Sort-Object -Unique
        ).Count
        $assignedTargets = (
            @(
                $usages |
                    ForEach-Object {
                        '{0} [{1} filter]' -f $_.TargetName, $_.FilterMode
                    } |
                    Sort-Object -Unique
            )
        ) -join '; '

        $ruleMatchesDevice = 'N/A'
        $evaluationDetail = $null

        if ($FilterEvaluations.ContainsKey($key)) {
            $ruleMatchesDevice = [string]$FilterEvaluations[$key].Result
            $evaluationDetail = $FilterEvaluations[$key].Detail
        }

        $report.Add(
            [pscustomobject]@{
                FilterName                = $filterName
                FilterId                  = $filterId
                Platform                  = Get-GraphObjectProperty -InputObject $filter -Name 'platform'
                ManagementType            = Get-GraphObjectProperty -InputObject $filter -Name 'assignmentFilterManagementType'
                Rule                      = Get-GraphObjectProperty -InputObject $filter -Name 'rule'
                Description               = Get-GraphObjectProperty -InputObject $filter -Name 'description'
                UsageStatus               = if ($usages.Count -gt 0) { 'In use' } else { 'Unused' }
                TotalAssignments          = $usages.Count
                IncludeFilterAssignments  = $includeCount
                ExcludeFilterAssignments  = $excludeCount
                DistinctResources         = $resourceCount
                AssignedTargets           = $assignedTargets
                AssignmentsForSearchedObject = $searchedObjectCount
                RuleMatchesSearchedDevice = $ruleMatchesDevice
                DeviceEvaluationDetail    = $evaluationDetail
                CreatedDateTime           = Get-GraphObjectProperty -InputObject $filter -Name 'createdDateTime'
                LastModifiedDateTime      = Get-GraphObjectProperty -InputObject $filter -Name 'lastModifiedDateTime'
            }
        )
    }

    return $report.ToArray()
}

function New-CleanupFinding {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FindingType,

        [Parameter()]
        [string]$Category,

        [Parameter()]
        [string]$ResourceType,

        [Parameter()]
        [string]$ResourceName,

        [Parameter()]
        [string]$ResourceId,

        [Parameter()]
        [string]$TargetName,

        [Parameter()]
        [string]$TargetId,

        [Parameter(Mandatory = $true)]
        [string]$Detail
    )

    return [pscustomobject]@{
        FindingType  = $FindingType
        Category     = $Category
        ResourceType = $ResourceType
        ResourceName = $ResourceName
        ResourceId   = $ResourceId
        TargetName   = $TargetName
        TargetId     = $TargetId
        Detail       = $Detail
    }
}

function New-CleanupReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$AllAssignmentList,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$ResourceTracker,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupInfo,

        [Parameter()]
        [AllowEmptyCollection()]
        [array]$FilterReport = @()
    )

    $findings = New-Object System.Collections.Generic.List[object]

    # 1. Resources with no assignments (only when the assignment lookup worked)
    foreach ($entry in @($ResourceTracker.Values)) {
        if ($entry.Failed -or $entry.AssignmentCount -gt 0) {
            continue
        }

        $resourceName = Get-ObjectDisplayName -InputObject $entry.Resource

        # Default enrollment configurations apply to everyone without an
        # assignment, so they are not reported.
        if (
            $entry.Definition.Category -eq 'Enrollment' -and
            $resourceName -match '^All users and all devices'
        ) {
            continue
        }

        $findings.Add(
            (
                New-CleanupFinding `
                    -FindingType 'Unassigned resource' `
                    -Category $entry.Definition.Category `
                    -ResourceType $entry.Definition.ResourceType `
                    -ResourceName $resourceName `
                    -ResourceId ([string](Get-GraphObjectProperty -InputObject $entry.Resource -Name 'id')) `
                    -Detail 'No assignments were found. This can be intentional, for example an app used only as a dependency.'
            )
        )
    }

    # 2. Group targets that were deleted or are empty
    $allRows = @($AllAssignmentList.ToArray())

    foreach ($row in $allRows) {
        $targetId = [string]$row.TargetId

        if (
            $row.TargetType -notmatch 'GroupAssignmentTarget$' -or
            [string]::IsNullOrWhiteSpace($targetId) -or
            -not $GroupInfo.ContainsKey($targetId)
        ) {
            continue
        }

        $info = $GroupInfo[$targetId]
        $groupName = [string]$info.Name

        if ([string]::IsNullOrWhiteSpace($groupName)) {
            $groupName = $targetId
        }

        if ($info.Exists -eq $false) {
            $findings.Add(
                (
                    New-CleanupFinding `
                        -FindingType 'Assignment targets a deleted group' `
                        -Category $row.Category `
                        -ResourceType $row.ResourceType `
                        -ResourceName $row.ResourceName `
                        -ResourceId $row.ResourceId `
                        -TargetName "Deleted group ($targetId)" `
                        -TargetId $targetId `
                        -Detail ('{0} assignment points to a group that no longer exists.' -f $row.AssignmentMode)
                )
            )
        }
        elseif (
            $info.Exists -eq $true -and
            $row.AssignmentMode -eq 'Include' -and
            $info.MemberCount -eq 0
        ) {
            $findings.Add(
                (
                    New-CleanupFinding `
                        -FindingType 'Assignment targets an empty group' `
                        -Category $row.Category `
                        -ResourceType $row.ResourceType `
                        -ResourceName $row.ResourceName `
                        -ResourceId $row.ResourceId `
                        -TargetName $groupName `
                        -TargetId $targetId `
                        -Detail 'The included group currently has no members (including nested members).'
                )
            )
        }
    }

    # 3. Per-resource checks: contradictions, duplicates, and redundant groups
    $resourceGroups = @(
        $allRows |
            Group-Object -Property {
                '{0}|{1}|{2}' -f $_.Category, $_.ResourceType, $_.ResourceId
            }
    )

    foreach ($resourceGroup in $resourceGroups) {
        $rows = @($resourceGroup.Group)
        $first = $rows[0]
        $includeRows = @($rows | Where-Object { $_.AssignmentMode -eq 'Include' })
        $excludeRows = @($rows | Where-Object { $_.AssignmentMode -eq 'Exclude' })

        $excludedIds = @{}

        foreach ($excludeRow in $excludeRows) {
            if (-not [string]::IsNullOrWhiteSpace([string]$excludeRow.TargetId)) {
                $excludedIds[[string]$excludeRow.TargetId] = $true
            }
        }

        foreach ($includeRow in $includeRows) {
            $includeTargetId = [string]$includeRow.TargetId

            if (
                -not [string]::IsNullOrWhiteSpace($includeTargetId) -and
                $excludedIds.ContainsKey($includeTargetId)
            ) {
                $contradictionName = $includeTargetId

                if ($GroupInfo.ContainsKey($includeTargetId) -and $GroupInfo[$includeTargetId].Name) {
                    $contradictionName = [string]$GroupInfo[$includeTargetId].Name
                }

                $findings.Add(
                    (
                        New-CleanupFinding `
                            -FindingType 'Group is both included and excluded' `
                            -Category $first.Category `
                            -ResourceType $first.ResourceType `
                            -ResourceName $first.ResourceName `
                            -ResourceId $first.ResourceId `
                            -TargetName $contradictionName `
                            -TargetId $includeTargetId `
                            -Detail 'The same group is both an include and an exclude target, so the exclusion always wins.'
                    )
                )
            }
        }

        $duplicateSets = @(
            $rows |
                Group-Object -Property {
                    '{0}|{1}|{2}|{3}|{4}' -f $_.TargetType, $_.TargetId, $_.AssignmentMode, $_.Intent, $_.FilterId
                } |
                Where-Object { $_.Count -gt 1 }
        )

        foreach ($duplicateSet in $duplicateSets) {
            $sample = $duplicateSet.Group[0]
            $findings.Add(
                (
                    New-CleanupFinding `
                        -FindingType 'Duplicate assignment' `
                        -Category $first.Category `
                        -ResourceType $first.ResourceType `
                        -ResourceName $first.ResourceName `
                        -ResourceId $first.ResourceId `
                        -TargetName ([string]$sample.TargetName) `
                        -TargetId ([string]$sample.TargetId) `
                        -Detail ('{0} identical assignments exist for this target.' -f $duplicateSet.Count)
                )
            )
        }

        $allTargetRows = @(
            $includeRows |
                Where-Object {
                    $_.TargetType -match 'allLicensedUsersAssignmentTarget$|allDevicesAssignmentTarget$'
                }
        )
        $groupIncludeRows = @(
            $includeRows |
                Where-Object { $_.TargetType -match 'groupAssignmentTarget$' }
        )

        foreach ($allTargetRow in $allTargetRows) {
            foreach ($groupIncludeRow in $groupIncludeRows) {
                if (
                    $groupIncludeRow.Intent -ne $allTargetRow.Intent -or
                    [string]$groupIncludeRow.FilterId -ne [string]$allTargetRow.FilterId
                ) {
                    continue
                }

                $redundantTargetId = [string]$groupIncludeRow.TargetId
                $redundantName = $redundantTargetId

                if ($GroupInfo.ContainsKey($redundantTargetId) -and $GroupInfo[$redundantTargetId].Name) {
                    $redundantName = [string]$GroupInfo[$redundantTargetId].Name
                }

                $findings.Add(
                    (
                        New-CleanupFinding `
                            -FindingType 'Possibly redundant group assignment' `
                            -Category $first.Category `
                            -ResourceType $first.ResourceType `
                            -ResourceName $first.ResourceName `
                            -ResourceId $first.ResourceId `
                            -TargetName $redundantName `
                            -TargetId $redundantTargetId `
                            -Detail ('The resource is also assigned to "{0}" with the same intent and filter, so this group assignment may be redundant.' -f $allTargetRow.TargetName)
                    )
                )
            }
        }
    }

    # 4. Filters that no assignment uses
    foreach ($filterRow in @($FilterReport)) {
        if ($filterRow.UsageStatus -ne 'Unused') {
            continue
        }

        $findings.Add(
            (
                New-CleanupFinding `
                    -FindingType 'Unused assignment filter' `
                    -Category 'Assignment Filters' `
                    -ResourceType 'Assignment Filter' `
                    -ResourceName ([string]$filterRow.FilterName) `
                    -ResourceId ([string]$filterRow.FilterId) `
                    -Detail 'The filter is not used by any assignment that was found.'
            )
        )
    }

    return $findings.ToArray()
}

function Get-EnrollmentProfileInventory {
    [CmdletBinding()]
    param()

    # Apple ADE, Android Enterprise, and Apple user enrollment profiles are
    # tied to enrollment tokens or policies rather than Entra group
    # assignments, so they are listed for visibility and are not matched
    # against the searched object.
    $base = 'https://graph.microsoft.com/beta/deviceManagement'
    $note = 'Applied through an enrollment token or enrollment policy, not an Entra group assignment. Not matched against the searched object.'
    $profiles = New-Object System.Collections.Generic.List[object]
    $statusRows = New-Object System.Collections.Generic.List[object]

    $simpleDefinitions = @(
        [pscustomobject]@{
            Type     = 'Android Enterprise enrollment profile (device owner)'
            Platform = 'Android'
            Uri      = "$base/androidDeviceOwnerEnrollmentProfiles"
        }
        [pscustomobject]@{
            Type     = 'Android Enterprise enrollment profile (work profile)'
            Platform = 'Android'
            Uri      = "$base/androidForWorkEnrollmentProfiles"
        }
        [pscustomobject]@{
            Type     = 'Apple user enrollment profile'
            Platform = 'iOS/iPadOS'
            Uri      = "$base/appleUserInitiatedEnrollmentProfiles"
        }
    )

    foreach ($definition in $simpleDefinitions) {
        $started = [datetime]::UtcNow
        $status = 'Success'
        $errorMessage = $null
        $items = @()

        try {
            $items = @(Get-GraphCollection -Uri $definition.Uri)
        }
        catch {
            $status = 'Failed'
            $errorMessage = Get-GraphErrorMessage -ErrorRecord $_
        }

        foreach ($item in $items) {
            $profiles.Add(
                [pscustomobject]@{
                    EnrollmentType          = $definition.Type
                    Platform                = $definition.Platform
                    ProfileName             = Get-ObjectDisplayName -InputObject $item
                    ProfileId               = [string](Get-GraphObjectProperty -InputObject $item -Name 'id')
                    TokenName               = $null
                    EnrollmentMode          = Get-GraphObjectProperty -InputObject $item -Name 'enrollmentMode'
                    EnrolledDeviceCount     = Get-GraphObjectProperty -InputObject $item -Name 'enrolledDeviceCount'
                    TokenExpirationDateTime = Get-GraphObjectProperty -InputObject $item -Name 'tokenExpirationDateTime'
                    Description             = Get-GraphObjectProperty -InputObject $item -Name 'description'
                    LastModifiedDateTime    = Get-GraphObjectProperty -InputObject $item -Name 'lastModifiedDateTime'
                    AssignmentNote          = $note
                }
            )
        }

        $statusRows.Add(
            (
                New-EndpointStatusRow `
                    -Category 'Enrollment Profiles' `
                    -ResourceType $definition.Type `
                    -Endpoint $definition.Uri `
                    -Status $status `
                    -ResourceCount $items.Count `
                    -DurationSeconds ([datetime]::UtcNow - $started).TotalSeconds `
                    -ErrorMessage $errorMessage
            )
        )
    }

    # Apple Automated Device Enrollment: profiles live under each token.
    $adeStarted = [datetime]::UtcNow
    $adeStatus = 'Success'
    $adeError = $null
    $adeCount = 0

    try {
        $tokens = @(Get-GraphCollection -Uri "$base/depOnboardingSettings")

        foreach ($token in $tokens) {
            $tokenId = [string](Get-GraphObjectProperty -InputObject $token -Name 'id')

            if ([string]::IsNullOrWhiteSpace($tokenId)) {
                continue
            }

            $tokenName = [string](Get-GraphObjectProperty -InputObject $token -Name 'tokenName')

            if ([string]::IsNullOrWhiteSpace($tokenName)) {
                $tokenName = [string](Get-GraphObjectProperty -InputObject $token -Name 'appleIdentifier')
            }

            $tokenExpiration = Get-GraphObjectProperty -InputObject $token -Name 'tokenExpirationDateTime'
            $tokenProfiles = @(
                Get-GraphCollection `
                    -Uri "$base/depOnboardingSettings/$tokenId/enrollmentProfiles"
            )

            foreach ($tokenProfile in $tokenProfiles) {
                $odataType = [string](
                    Get-GraphObjectProperty -InputObject $tokenProfile -Name '@odata.type'
                )
                $platform = 'Apple'

                if ($odataType -match 'depIOS') {
                    $platform = 'iOS/iPadOS'
                }
                elseif ($odataType -match 'depMacOS') {
                    $platform = 'macOS'
                }
                elseif ($odataType -match 'depVisionOS') {
                    $platform = 'visionOS'
                }
                elseif ($odataType -match 'depTvOS') {
                    $platform = 'tvOS'
                }

                $adeCount++
                $profiles.Add(
                    [pscustomobject]@{
                        EnrollmentType          = 'Apple ADE enrollment profile'
                        Platform                = $platform
                        ProfileName             = Get-ObjectDisplayName -InputObject $tokenProfile
                        ProfileId               = [string](Get-GraphObjectProperty -InputObject $tokenProfile -Name 'id')
                        TokenName               = $tokenName
                        EnrollmentMode          = $null
                        EnrolledDeviceCount     = $null
                        TokenExpirationDateTime = $tokenExpiration
                        Description             = Get-GraphObjectProperty -InputObject $tokenProfile -Name 'description'
                        LastModifiedDateTime    = Get-GraphObjectProperty -InputObject $tokenProfile -Name 'lastModifiedDateTime'
                        AssignmentNote          = $note
                    }
                )
            }
        }
    }
    catch {
        $adeStatus = 'Failed'
        $adeError = Get-GraphErrorMessage -ErrorRecord $_
    }

    $statusRows.Add(
        (
            New-EndpointStatusRow `
                -Category 'Enrollment Profiles' `
                -ResourceType 'Apple ADE enrollment profile' `
                -Endpoint "$base/depOnboardingSettings/{id}/enrollmentProfiles" `
                -Status $adeStatus `
                -ResourceCount $adeCount `
                -DurationSeconds ([datetime]::UtcNow - $adeStarted).TotalSeconds `
                -ErrorMessage $adeError
        )
    )

    return [pscustomobject]@{
        Profiles = $profiles.ToArray()
        Status   = $statusRows.ToArray()
    }
}

function Search-IntuneAssignments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$GroupLookup,

        [Parameter()]
        [hashtable]$GroupKindLookup = @{},

        [Parameter(Mandatory = $true)]
        [ValidateSet('Group', 'User', 'Device')]
        [string]$SearchObjectType,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$SearchObjectId,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$DeviceIdLookup,

        [Parameter()]
        [AllowEmptyString()]
        [string]$PrimaryUserId = '',

        [Parameter()]
        [hashtable]$DeviceFilterProperties,

        [Parameter()]
        [switch]$SkipCleanup,

        [Parameter()]
        [ValidateRange(1, 20)]
        [int]$BatchSize = 20,

        [Parameter()]
        [ValidateRange(0, 10)]
        [int]$MaximumRetryCount = 5
    )

    $results = New-Object System.Collections.Generic.List[object]
    $filterUsage = New-Object System.Collections.Generic.List[object]
    $allAssignments = New-Object System.Collections.Generic.List[object]
    $endpointStatus = New-Object System.Collections.Generic.List[object]
    $resourceTracker = @{}
    $definitions = @(Get-IntuneResourceDefinitions)

    Write-Host 'Retrieving role scope tags...' -ForegroundColor DarkGray

    $script:ScopeTagLookup = @{}
    $scopeTagStatus = 'Success'
    $scopeTagError = $null
    $scopeTagStarted = [datetime]::UtcNow

    try {
        $script:ScopeTagLookup = Get-ScopeTagLookup
    }
    catch {
        $scopeTagStatus = 'Failed'
        $scopeTagError = Get-GraphErrorMessage -ErrorRecord $_
        Write-Verbose "Could not list role scope tags. $scopeTagError"
    }

    $scopeTagDuration = ([datetime]::UtcNow - $scopeTagStarted).TotalSeconds

    Write-Host (
        'Retrieving {0} Intune resource collection(s) in Graph batches of up to {1}...' -f
        $definitions.Count,
        $BatchSize
    ) -ForegroundColor DarkGray

    $states = Get-IntuneResourceCollectionsBatched `
        -Definitions $definitions `
        -BatchSize $BatchSize `
        -MaximumRetryCount $MaximumRetryCount

    $assignmentRequests = New-Object System.Collections.Generic.List[object]
    $requestSequence = 0

    for ($index = 0; $index -lt $definitions.Count; $index++) {
        $definition = $definitions[$index]
        $state = $states[[string]$index]

        Write-Host (
            '[{0}/{1}] Processing {2}: {3} resource(s)...' -f
            ($index + 1),
            $definitions.Count,
            $definition.ResourceType,
            $state.Resources.Count
        ) -ForegroundColor DarkGray

        if ($state.Status -ne 'Success') {
            Write-Warning (
                'Could not query {0}. The remaining endpoints will continue.' -f
                $definition.ResourceType
            )
            continue
        }

        foreach ($resource in $state.Resources.ToArray()) {
            $resourceId = [string](
                Get-GraphObjectProperty -InputObject $resource -Name 'id'
            )

            if ([string]::IsNullOrWhiteSpace($resourceId)) {
                continue
            }

            $trackerEntry = [pscustomobject]@{
                Definition      = $definition
                Resource        = $resource
                AssignmentCount = 0
                Failed          = $false
            }
            $trackerKey = '{0}|{1}' -f $index, $resourceId
            $resourceTracker[$trackerKey] = $trackerEntry

            if (
                $state.ExpandedAssignments -and
                (Test-GraphObjectProperty -InputObject $resource -Name 'assignments')
            ) {
                $expandedAssignments = @(
                    Get-GraphObjectProperty `
                        -InputObject $resource `
                        -Name 'assignments'
                )

                Add-MatchingAssignments `
                    -Assignments $expandedAssignments `
                    -Resource $resource `
                    -Definition $definition `
                    -GroupLookup $GroupLookup `
                    -SearchObjectType $SearchObjectType `
                    -SearchObjectId $SearchObjectId `
                    -DeviceIdLookup $DeviceIdLookup `
                    -ResultList $results `
                    -FilterUsageList $filterUsage `
                    -AllAssignmentList $allAssignments `
                    -TrackerEntry $trackerEntry `
                    -GroupKindLookup $GroupKindLookup `
                    -PrimaryUserId $PrimaryUserId

                $expandedNextLink = [string](
                    Get-GraphObjectProperty `
                        -InputObject $resource `
                        -Name 'assignments@odata.nextLink'
                )

                if (-not [string]::IsNullOrWhiteSpace($expandedNextLink)) {
                    $requestSequence++

                    if ($null -eq $state.AssignmentStarted) {
                        $state.AssignmentStarted = [datetime]::UtcNow
                    }

                    $state.AssignmentSubrequests++
                    $assignmentRequests.Add(
                        [pscustomobject]@{
                            Id         = [string]$requestSequence
                            Method     = 'GET'
                            Url        = ConvertTo-GraphBatchUrl `
                                -Uri $expandedNextLink `
                                -ApiVersion beta
                            StateKey   = [string]$index
                            Definition = $definition
                            Resource   = $resource
                            Tracker    = $trackerEntry
                            PageNumber = 2
                        }
                    )
                }

                continue
            }

            $relativeResourceUrl = ConvertTo-GraphBatchUrl `
                -Uri $definition.ResourceUri `
                -ApiVersion beta
            $requestSequence++

            if ($null -eq $state.AssignmentStarted) {
                $state.AssignmentStarted = [datetime]::UtcNow
            }

            $state.AssignmentSubrequests++

            $assignmentUrl = '{0}/{1}/{2}' -f $relativeResourceUrl.TrimEnd('/'), $resourceId, $definition.AssignmentPath.TrimStart('/')

            $assignmentRequests.Add(
                [pscustomobject]@{
                    Id         = [string]$requestSequence
                    Method     = 'GET'
                    Url        = $assignmentUrl
                    StateKey   = [string]$index
                    Definition = $definition
                    Resource   = $resource
                    Tracker    = $trackerEntry
                    PageNumber = 1
                }
            )
        }
    }

    $pendingAssignmentRequests = $assignmentRequests

    while ($pendingAssignmentRequests.Count -gt 0) {
        $responses = @(
            Invoke-GraphBatch `
                -Requests $pendingAssignmentRequests.ToArray() `
                -ApiVersion beta `
                -BatchSize $BatchSize `
                -MaximumRetryCount $MaximumRetryCount
        )

        $nextRequests = New-Object System.Collections.Generic.List[object]

        foreach ($response in $responses) {
            $request = $response.Request
            $state = $states[[string]$request.StateKey]
            $state.AssignmentEnded = [datetime]::UtcNow

            if ($response.Status -ge 200 -and $response.Status -lt 300) {
                $assignments = @(
                    Get-GraphObjectProperty `
                        -InputObject $response.Body `
                        -Name 'value'
                )

                Add-MatchingAssignments `
                    -Assignments $assignments `
                    -Resource $request.Resource `
                    -Definition $request.Definition `
                    -GroupLookup $GroupLookup `
                    -SearchObjectType $SearchObjectType `
                    -SearchObjectId $SearchObjectId `
                    -DeviceIdLookup $DeviceIdLookup `
                    -ResultList $results `
                    -FilterUsageList $filterUsage `
                    -AllAssignmentList $allAssignments `
                    -TrackerEntry $request.Tracker `
                    -GroupKindLookup $GroupKindLookup `
                    -PrimaryUserId $PrimaryUserId

                $nextLink = [string](
                    Get-GraphObjectProperty `
                        -InputObject $response.Body `
                        -Name '@odata.nextLink'
                )

                if (-not [string]::IsNullOrWhiteSpace($nextLink)) {
                    $requestSequence++
                    $state.AssignmentSubrequests++
                    $nextRequests.Add(
                        [pscustomobject]@{
                            Id         = [string]$requestSequence
                            Method     = 'GET'
                            Url        = ConvertTo-GraphBatchUrl `
                                -Uri $nextLink `
                                -ApiVersion beta
                            StateKey   = $request.StateKey
                            Definition = $request.Definition
                            Resource   = $request.Resource
                            Tracker    = $request.Tracker
                            PageNumber = [int]$request.PageNumber + 1
                        }
                    )
                }

                continue
            }

            $request.Tracker.Failed = $true
            $state.AssignmentFailures++
            $state.Error = $response.Error
            Write-Verbose (
                'Assignment request failed for {0} ({1}). {2}' -f
                (Get-ObjectDisplayName -InputObject $request.Resource),
                $request.Definition.ResourceType,
                $response.Error
            )
        }

        $pendingAssignmentRequests = $nextRequests
    }

    Write-Host 'Retrieving assignment filters...' -ForegroundColor DarkGray

    $filterCache = @{}
    $filterInventoryStatus = 'Success'
    $filterInventoryError = $null
    $filterInventoryCount = 0
    $filterInventoryStarted = [datetime]::UtcNow

    try {
        $filterInventory = @(Get-AssignmentFilterInventory)
        $filterInventoryCount = $filterInventory.Count

        foreach ($filter in $filterInventory) {
            $filterId = [string](
                Get-GraphObjectProperty -InputObject $filter -Name 'id'
            )

            if (-not [string]::IsNullOrWhiteSpace($filterId)) {
                $filterCache[$filterId.ToLowerInvariant()] = $filter
            }
        }
    }
    catch {
        $filterInventoryStatus = 'Failed'
        $filterInventoryError = Get-GraphErrorMessage -ErrorRecord $_
        Write-Warning (
            'Could not list assignment filters. Only filters referenced by assignments will be reported. {0}' -f
            $filterInventoryError
        )
    }

    $filterInventoryDuration = ([datetime]::UtcNow - $filterInventoryStarted).TotalSeconds

    Resolve-AssignmentFilters `
        -ResultList $results `
        -FilterUsageList $filterUsage `
        -FilterCache $filterCache `
        -BatchSize $BatchSize `
        -MaximumRetryCount $MaximumRetryCount

    $filterEvaluations = @{}

    if ($null -ne $DeviceFilterProperties) {
        Write-Host 'Evaluating assignment filter rules against the searched device...' -ForegroundColor DarkGray

        $filterEvaluations = Set-FilterDeviceEvaluation `
            -ResultList $results `
            -FilterUsageList $filterUsage `
            -FilterCache $filterCache `
            -DeviceProperties $DeviceFilterProperties
    }

    Write-Host 'Resolving assignment target groups...' -ForegroundColor DarkGray

    $groupSourceRows = @($filterUsage.ToArray())

    if (-not $SkipCleanup) {
        $groupSourceRows = @($allAssignments.ToArray())
    }

    $groupIdsToResolve = @(
        $groupSourceRows |
            Where-Object {
                $_.TargetType -match 'GroupAssignmentTarget$' -and
                -not [string]::IsNullOrWhiteSpace([string]$_.TargetId)
            } |
            ForEach-Object { [string]$_.TargetId } |
            Sort-Object -Unique
    )

    if ($SkipCleanup) {
        $groupIdsToResolve = @(
            $groupIdsToResolve |
                Where-Object { -not $GroupLookup.ContainsKey($_) }
        )
    }

    $groupInfo = Resolve-GroupTargets `
        -GroupIds $groupIdsToResolve `
        -IncludeMemberCount:(-not $SkipCleanup) `
        -BatchSize $BatchSize `
        -MaximumRetryCount $MaximumRetryCount

    Set-FilterUsageTargetNames `
        -FilterUsageList $filterUsage `
        -GroupInfo $groupInfo

    Set-EffectiveAssignmentResults -ResultList $results

    $filterReport = @(
        New-AssignmentFilterReport `
            -FilterCache $filterCache `
            -FilterUsageList $filterUsage `
            -FilterEvaluations $filterEvaluations
    )

    $cleanupReport = @()

    if (-not $SkipCleanup) {
        Write-Host 'Building the cleanup report...' -ForegroundColor DarkGray

        $cleanupReport = @(
            New-CleanupReport `
                -AllAssignmentList $allAssignments `
                -ResourceTracker $resourceTracker `
                -GroupInfo $groupInfo `
                -FilterReport $filterReport
        )
    }

    Write-Host 'Retrieving enrollment profiles...' -ForegroundColor DarkGray

    $enrollmentInventory = Get-EnrollmentProfileInventory

    for ($index = 0; $index -lt $definitions.Count; $index++) {
        $state = $states[[string]$index]
        $definition = $state.Definition
        $assignmentDuration = 0.0

        if (
            $null -ne $state.AssignmentStarted -and
            $null -ne $state.AssignmentEnded
        ) {
            $assignmentDuration = [math]::Round(
                ($state.AssignmentEnded - $state.AssignmentStarted).TotalSeconds,
                3
            )
        }

        $status = $state.Status

        if ($status -eq 'Success' -and $state.AssignmentFailures -gt 0) {
            $status = 'Partial'
        }

        $endpointStatus.Add(
            [pscustomobject]@{
                Category                  = $definition.Category
                ResourceType              = $definition.ResourceType
                Endpoint                  = $definition.ResourceUri
                Status                    = $status
                ResourceCount             = $state.Resources.Count
                CollectionPages           = $state.CollectionPages
                ExpandedAssignments       = $state.ExpandedAssignments
                ExpandFallbackReason      = $state.ExpandFallbackReason
                AssignmentSubrequests     = $state.AssignmentSubrequests
                AssignmentFailures        = $state.AssignmentFailures
                CollectionDurationSeconds = $state.CollectionDurationSeconds
                AssignmentDurationSeconds = $assignmentDuration
                TotalDurationSeconds      = [math]::Round(
                    $state.CollectionDurationSeconds + $assignmentDuration,
                    3
                )
                Error                     = $state.Error
            }
        )
    }

    $endpointStatus.Add(
        (
            New-EndpointStatusRow `
                -Category 'Assignment Filters' `
                -ResourceType 'Assignment Filter' `
                -Endpoint 'https://graph.microsoft.com/beta/deviceManagement/assignmentFilters' `
                -Status $filterInventoryStatus `
                -ResourceCount $filterInventoryCount `
                -DurationSeconds $filterInventoryDuration `
                -ErrorMessage $filterInventoryError
        )
    )

    $endpointStatus.Add(
        (
            New-EndpointStatusRow `
                -Category 'Role Scope Tags' `
                -ResourceType 'Role Scope Tag' `
                -Endpoint 'https://graph.microsoft.com/beta/deviceManagement/roleScopeTags' `
                -Status $scopeTagStatus `
                -ResourceCount $script:ScopeTagLookup.Count `
                -DurationSeconds $scopeTagDuration `
                -ErrorMessage $scopeTagError
        )
    )

    foreach ($enrollmentStatus in @($enrollmentInventory.Status)) {
        $endpointStatus.Add($enrollmentStatus)
    }

    return [pscustomobject]@{
        Assignments        = $results.ToArray()
        EndpointStatus     = $endpointStatus.ToArray()
        FilterUsage        = $filterUsage.ToArray()
        FilterReport       = $filterReport
        CleanupReport      = $cleanupReport
        EnrollmentProfiles = @($enrollmentInventory.Profiles)
        AssignmentsScanned = $allAssignments.Count
        ResourcesScanned   = $resourceTracker.Count
    }
}
#endregion Intune assignment functions

#region Reporting functions

function Get-ManagedDeviceFullRecord {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ManagedDeviceId
    )

    # Full managedDevice record (no $select) so assignment filter rules can be
    # evaluated against every property Intune exposes for the device.
    $uri = 'https://graph.microsoft.com/beta/deviceManagement/managedDevices/{0}' -f $ManagedDeviceId

    try {
        return Invoke-MgGraphRequest `
            -Method GET `
            -Uri $uri `
            -OutputType PSObject `
            -ErrorAction Stop
    }
    catch {
        Write-Verbose (
            'Could not read the full managedDevice record. {0}' -f
            (Get-GraphErrorMessage -ErrorRecord $_)
        )
        return $null
    }
}

function Compare-AssignmentExport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$CurrentRows,

        [Parameter(Mandatory = $true)]
        [string]$PreviousPath
    )

    if (-not (Test-Path -Path $PreviousPath -PathType Leaf)) {
        throw "The previous assignment export was not found: $PreviousPath"
    }

    $previousRows = @(
        Import-Csv -Path $PreviousPath |
            Where-Object {
                ($_.PSObject.Properties.Name -contains 'ResourceId') -and
                -not [string]::IsNullOrWhiteSpace([string]$_.ResourceId)
            }
    )

    $getKey = {
        param($Row)
        '{0}|{1}|{2}|{3}' -f $Row.Category, $Row.ResourceId, $Row.TargetId, $Row.AssignmentMode
    }

    $previousLookup = @{}

    foreach ($row in $previousRows) {
        $key = & $getKey $row

        if (-not $previousLookup.ContainsKey($key)) {
            $previousLookup[$key] = $row
        }
    }

    $currentLookup = @{}

    foreach ($row in @($CurrentRows)) {
        $key = & $getKey $row

        if (-not $currentLookup.ContainsKey($key)) {
            $currentLookup[$key] = $row
        }
    }

    $fieldsToCompare = @(
        'Intent'
        'FilterId'
        'FilterMode'
        'EffectiveResult'
        'ResourceEffective'
    )

    $changes = New-Object System.Collections.Generic.List[object]

    foreach ($key in $currentLookup.Keys) {
        $current = $currentLookup[$key]

        if (-not $previousLookup.ContainsKey($key)) {
            $changes.Add(
                [pscustomobject]@{
                    Change         = 'Added'
                    Category       = $current.Category
                    ResourceType   = $current.ResourceType
                    ResourceName   = $current.ResourceName
                    AssignmentMode = $current.AssignmentMode
                    TargetName     = $current.TargetName
                    Detail         = 'Not present in the previous export.'
                }
            )

            continue
        }

        $previous = $previousLookup[$key]
        $differences = New-Object System.Collections.Generic.List[string]

        foreach ($field in $fieldsToCompare) {
            if ($previous.PSObject.Properties.Name -notcontains $field) {
                continue
            }

            $oldValue = [string]$previous.$field
            $newValue = [string]$current.$field

            if ($oldValue -ne $newValue) {
                $differences.Add(("{0}: '{1}' -> '{2}'" -f $field, $oldValue, $newValue))
            }
        }

        if ($differences.Count -gt 0) {
            $changes.Add(
                [pscustomobject]@{
                    Change         = 'Changed'
                    Category       = $current.Category
                    ResourceType   = $current.ResourceType
                    ResourceName   = $current.ResourceName
                    AssignmentMode = $current.AssignmentMode
                    TargetName     = $current.TargetName
                    Detail         = ($differences.ToArray() -join '; ')
                }
            )
        }
    }

    foreach ($key in $previousLookup.Keys) {
        if ($currentLookup.ContainsKey($key)) {
            continue
        }

        $previous = $previousLookup[$key]
        $changes.Add(
            [pscustomobject]@{
                Change         = 'Removed'
                Category       = $previous.Category
                ResourceType   = $previous.ResourceType
                ResourceName   = $previous.ResourceName
                AssignmentMode = $previous.AssignmentMode
                TargetName     = $previous.TargetName
                Detail         = 'Present in the previous export but not in this run.'
            }
        )
    }

    return @(
        $changes.ToArray() |
            Sort-Object Change, Category, ResourceType, ResourceName
    )
}

function ConvertTo-HtmlTableSection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,

        [Parameter(Mandatory = $true)]
        [string]$Id,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [array]$Rows,

        [Parameter(Mandatory = $true)]
        [string[]]$Columns,

        [Parameter()]
        [string]$Description,

        [Parameter()]
        [string]$EmptyMessage = 'Nothing to report.'
    )

    $encode = { param($Text) [System.Net.WebUtility]::HtmlEncode([string]$Text) }
    $rowArray = @($Rows)
    $builder = New-Object System.Text.StringBuilder

    [void]$builder.AppendLine('<section id="{0}">' -f $Id)
    [void]$builder.AppendLine(
        (
            '<h2>{0} <span class="count" id="count_{2}">({1})</span></h2>' -f
            (& $encode $Title),
            $rowArray.Count,
            $Id
        )
    )

    if (-not [string]::IsNullOrWhiteSpace($Description)) {
        [void]$builder.AppendLine('<p class="note">{0}</p>' -f (& $encode $Description))
    }

    if ($rowArray.Count -eq 0) {
        [void]$builder.AppendLine('<p class="empty">{0}</p>' -f (& $encode $EmptyMessage))
        [void]$builder.AppendLine('</section>')
        return $builder.ToString()
    }

    $tableId = 'table_{0}' -f $Id

    [void]$builder.AppendLine(
        '<input type="search" class="filter" placeholder="Filter rows..." oninput="filterTable(this, ''{0}'')">' -f
        $tableId
    )
    [void]$builder.AppendLine('<div class="scroll"><table id="{0}"><thead><tr>' -f $tableId)

    foreach ($column in $Columns) {
        [void]$builder.AppendLine('<th>{0}</th>' -f (& $encode $column))
    }

    [void]$builder.AppendLine('</tr></thead><tbody>')

    foreach ($row in $rowArray) {
        [void]$builder.Append('<tr>')

        foreach ($column in $Columns) {
            $property = $row.PSObject.Properties[$column]
            $text = ''

            if ($null -ne $property -and $null -ne $property.Value) {
                $text = [string]$property.Value
            }

            $cssClass = ''

            if ($column -in @('EffectiveResult', 'ResourceEffective')) {
                if ($text -like 'Applies*') {
                    $cssClass = 'good'
                }
                elseif (
                    $text -like 'Blocked*' -or
                    $text -like 'Filtered*' -or
                    $text -like 'Does not apply*'
                ) {
                    $cssClass = 'bad'
                }
                elseif ($text -like 'Exclusion*') {
                    $cssClass = 'warn'
                }
            }
            elseif ($column -in @('FilterAllowsDevice', 'RuleMatchesSearchedDevice', 'FilterRuleMatchesDevice')) {
                if ($text -in @('Yes', 'True')) {
                    $cssClass = 'good'
                }
                elseif ($text -in @('No', 'False')) {
                    $cssClass = 'bad'
                }
                elseif ($text -eq 'Unknown') {
                    $cssClass = 'warn'
                }
            }
            elseif ($column -eq 'Status') {
                if ($text -eq 'Success') {
                    $cssClass = 'good'
                }
                elseif ($text -eq 'Failed') {
                    $cssClass = 'bad'
                }
                elseif ($text -eq 'Partial') {
                    $cssClass = 'warn'
                }
            }
            elseif ($column -eq 'Change') {
                if ($text -eq 'Added') {
                    $cssClass = 'good'
                }
                elseif ($text -eq 'Removed') {
                    $cssClass = 'bad'
                }
                elseif ($text -eq 'Changed') {
                    $cssClass = 'warn'
                }
            }

            if ($cssClass) {
                [void]$builder.Append(('<td class="{0}">{1}</td>' -f $cssClass, (& $encode $text)))
            }
            else {
                [void]$builder.Append('<td>{0}</td>' -f (& $encode $text))
            }
        }

        [void]$builder.AppendLine('</tr>')
    }

    [void]$builder.AppendLine('</tbody></table></div>')
    [void]$builder.AppendLine('</section>')

    return $builder.ToString()
}

function New-HtmlReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title,

        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [array]$SummaryItems,

        [Parameter(Mandatory = $true)]
        [array]$Sections
    )

    $encode = { param($Text) [System.Net.WebUtility]::HtmlEncode([string]$Text) }
    $builder = New-Object System.Text.StringBuilder

    [void]$builder.AppendLine('<!DOCTYPE html>')
    [void]$builder.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    [void]$builder.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$builder.AppendLine('<title>{0}</title>' -f (& $encode $Title))
    [void]$builder.AppendLine(@'
<style>
:root { --bg:#ffffff; --fg:#1f2328; --muted:#59636e; --line:#d1d9e0; --card:#f6f8fa; --good:#1a7f37; --bad:#cf222e; --warn:#9a6700; --accent:#0969da; }
@media (prefers-color-scheme: dark) { :root { --bg:#0d1117; --fg:#e6edf3; --muted:#9198a1; --line:#30363d; --card:#161b22; --good:#3fb950; --bad:#f85149; --warn:#d29922; --accent:#4493f8; } }
body { margin:0; padding:24px; background:var(--bg); color:var(--fg); font:14px/1.45 "Segoe UI", system-ui, sans-serif; }
h1 { font-size:22px; margin:0 0 4px; }
h2 { font-size:17px; margin:0 0 6px; }
.count { color:var(--muted); font-weight:400; }
.sub { color:var(--muted); margin:0 0 16px; }
.cards { display:flex; flex-wrap:wrap; gap:10px; margin:0 0 20px; }
.card { background:var(--card); border:1px solid var(--line); border-radius:8px; padding:10px 14px; min-width:140px; text-align:left; color:inherit; font:inherit; }
button.card { cursor:pointer; }
button.card:hover { border-color:var(--accent); }
button.card:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
button.card.active { border-color:var(--accent); box-shadow:inset 0 0 0 1px var(--accent); }
.card .value { font-size:20px; font-weight:600; }
.card .label { color:var(--muted); font-size:12px; }
.hint { color:var(--muted); margin:0 0 8px; font-size:12px; }
.showall { background:none; border:0; color:var(--accent); cursor:pointer; font:inherit; padding:0; text-decoration:underline; }
.showall[hidden] { display:none; }
nav { margin:0 0 20px; display:flex; flex-wrap:wrap; gap:6px 14px; }
nav a { color:var(--accent); text-decoration:none; }
section { margin:0 0 30px; }
.note { color:var(--muted); margin:0 0 8px; }
.empty { color:var(--muted); font-style:italic; }
.filter { width:100%; max-width:320px; padding:6px 8px; margin:0 0 8px; border:1px solid var(--line); border-radius:6px; background:var(--bg); color:var(--fg); }
.scroll { overflow-x:auto; border:1px solid var(--line); border-radius:8px; }
table { border-collapse:collapse; width:100%; }
th, td { text-align:left; padding:6px 10px; border-bottom:1px solid var(--line); vertical-align:top; }
th { position:sticky; top:0; background:var(--card); white-space:nowrap; }
tr:last-child td { border-bottom:0; }
td.good { color:var(--good); font-weight:600; }
td.bad { color:var(--bad); font-weight:600; }
td.warn { color:var(--warn); font-weight:600; }
</style>
'@)
    [void]$builder.AppendLine('</head><body>')
    [void]$builder.AppendLine('<h1>{0}</h1>' -f (& $encode $Title))
    [void]$builder.AppendLine('<p class="sub">Generated {0}</p>' -f (Get-Date -Format 'yyyy-MM-dd HH:mm'))
    [void]$builder.AppendLine(
        '<p class="hint">Click a card to show only that data. Click it again to show everything. <button type="button" class="showall" id="showall" onclick="showAll()" hidden>Show all</button></p>'
    )
    [void]$builder.AppendLine('<div class="cards">')

    foreach ($item in $SummaryItems) {
        $cardInner = (
            '<div class="value">{0}</div><div class="label">{1}</div>' -f
            (& $encode $item.Value),
            (& $encode $item.Label)
        )

        $sectionId = ''
        $filterColumn = ''
        $filterOperator = ''
        $filterValue = ''

        if ($item.PSObject.Properties['Section'] -and $item.Section) {
            $sectionId = [string]$item.Section
        }

        if ($item.PSObject.Properties['FilterColumn'] -and $item.FilterColumn) {
            $filterColumn = [string]$item.FilterColumn
            $filterOperator = [string]$item.FilterOperator
            $filterValue = [string]$item.FilterValue
        }

        if ([string]::IsNullOrWhiteSpace($sectionId)) {
            [void]$builder.AppendLine(('<div class="card">{0}</div>' -f $cardInner))
        }
        else {
            [void]$builder.AppendLine(
                (
                    '<button type="button" class="card" data-section="{0}" data-col="{1}" data-op="{2}" data-val="{3}" onclick="selectCard(this)">{4}</button>' -f
                    (& $encode $sectionId),
                    (& $encode $filterColumn),
                    (& $encode $filterOperator),
                    (& $encode $filterValue),
                    $cardInner
                )
            )
        }
    }

    [void]$builder.AppendLine('</div>')

    foreach ($section in $Sections) {
        [void]$builder.AppendLine($section)
    }

    [void]$builder.AppendLine(@'
<script>
var activeCard = null;

function columnIndex(table, name) {
  var cells = table.tHead.rows[0].cells;
  for (var i = 0; i < cells.length; i++) {
    if (cells[i].innerText.trim() === name) { return i; }
  }
  return -1;
}

function updateRows(table) {
  var rows = table.tBodies[0].rows;
  var preset = table._preset || null;
  var needle = table._text || '';
  var column = preset ? columnIndex(table, preset.col) : -1;
  var shown = 0;
  for (var i = 0; i < rows.length; i++) {
    var visible = true;
    if (preset && column > -1) {
      var cell = rows[i].cells[column].innerText.trim();
      visible = preset.op === 'ne' ? cell !== preset.val : cell === preset.val;
    }
    if (visible && needle) {
      visible = rows[i].innerText.toLowerCase().indexOf(needle) > -1;
    }
    rows[i].style.display = visible ? '' : 'none';
    if (visible) { shown++; }
  }
  var label = document.getElementById('count_' + table.id.replace('table_', ''));
  if (label) {
    var total = rows.length;
    label.innerText = shown === total ? '(' + total + ')' : '(' + shown + ' of ' + total + ')';
  }
}

function filterTable(input, tableId) {
  var table = document.getElementById(tableId);
  table._text = input.value.toLowerCase();
  updateRows(table);
}

function selectCard(card) {
  if (activeCard === card) { showAll(); return; }
  activeCard = card;
  var cards = document.querySelectorAll('button.card');
  for (var i = 0; i < cards.length; i++) {
    cards[i].classList.toggle('active', cards[i] === card);
  }
  var sections = document.querySelectorAll('section');
  for (var j = 0; j < sections.length; j++) {
    sections[j].style.display = sections[j].id === card.dataset.section ? '' : 'none';
  }
  var tables = document.querySelectorAll('table');
  for (var k = 0; k < tables.length; k++) {
    var isTarget = tables[k].id === 'table_' + card.dataset.section;
    tables[k]._preset = (isTarget && card.dataset.col) ? { col: card.dataset.col, op: card.dataset.op, val: card.dataset.val } : null;
    updateRows(tables[k]);
  }
  document.getElementById('showall').hidden = false;
  var target = document.getElementById(card.dataset.section);
  if (target) { target.scrollIntoView(); }
}

function showAll() {
  activeCard = null;
  var cards = document.querySelectorAll('button.card');
  for (var i = 0; i < cards.length; i++) { cards[i].classList.remove('active'); }
  var sections = document.querySelectorAll('section');
  for (var j = 0; j < sections.length; j++) { sections[j].style.display = ''; }
  var tables = document.querySelectorAll('table');
  for (var k = 0; k < tables.length; k++) {
    tables[k]._preset = null;
    updateRows(tables[k]);
  }
  document.getElementById('showall').hidden = true;
  window.scrollTo(0, 0);
}
</script>
</body></html>
'@)

    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($Path, $builder.ToString(), $utf8Bom)
}

#endregion Reporting functions

#region Main script

try {
    Connect-ToMicrosoftGraph

    Write-Section 'Object selection'

    if ([string]::IsNullOrWhiteSpace($SearchValue)) {
        $SearchValue = Read-Host (
            'Enter a group, user, or device name, email/UPN, or supported object/device ID'
        )
    }

    if ([string]::IsNullOrWhiteSpace($SearchValue)) {
        throw 'A group, user, or device search value is required.'
    }

    $resolvedObject = Resolve-SearchObject `
        -Value $SearchValue `
        -RequestedType $ObjectType

    $selectedObjectType = $resolvedObject.Type
    $selectedObject = $resolvedObject.Object

    Write-Section 'Resolved object'

    Write-Host "Object type:  $selectedObjectType" -ForegroundColor Green
    Write-Host "Display name: $($selectedObject.displayName)"

    if ($selectedObjectType -eq 'User') {
        Write-Host "Entra user object ID: $($selectedObject.id)"
        Write-Host "UPN:                  $($selectedObject.userPrincipalName)"
        Write-Host "Mail:                 $($selectedObject.mail)"
        Write-Host "Enabled:              $($selectedObject.accountEnabled)"
        Write-Host "User type:            $($selectedObject.userType)"
    }
    elseif ($selectedObjectType -eq 'Device') {
        Write-Host "Intune managed name:  $($selectedObject.ManagedDeviceName)"
        Write-Host "Intune managedDevice ID: $($selectedObject.ManagedDeviceId)" -ForegroundColor Cyan
        Write-Host "Entra display name:   $($selectedObject.EntraDeviceDisplayName)"
        Write-Host "Entra device object ID:  $($selectedObject.EntraDeviceObjectId)" -ForegroundColor Cyan
        Write-Host "Azure AD device ID:      $($selectedObject.AzureAdDeviceId)" -ForegroundColor Cyan

        if ([string]::IsNullOrWhiteSpace([string]$selectedObject.ManagedDeviceId)) {
            Write-Warning 'No corresponding Intune managedDevice record was found. Managed-device direct targeting cannot be matched.'
        }

        if ([string]::IsNullOrWhiteSpace([string]$selectedObject.EntraDeviceObjectId)) {
            Write-Warning 'No corresponding Entra device record was found. Device group memberships cannot be resolved.'
        }
    }
    else {
        Write-Host "Entra group object ID: $($selectedObject.id)"
        Write-Host "Mail:                  $($selectedObject.mail)"
        Write-Host "Mail nickname:         $($selectedObject.mailNickname)"
        Write-Host "Security:              $($selectedObject.securityEnabled)"
        Write-Host "Mail enabled:          $($selectedObject.mailEnabled)"
    }

    $deviceIdLookup = @{}
    $primaryUserId = ''
    $deviceFilterProperties = $null

    if ($selectedObjectType -eq 'Device') {
        $deviceIdLookup = New-DeviceIdLookup -DeviceCandidate $selectedObject

        $primaryUserId = [string](
            Get-GraphObjectProperty `
                -InputObject $selectedObject.ManagedDevice `
                -Name 'userId'
        )

        # Shared or userless devices report an all-zero user ID.
        if ($primaryUserId -eq '00000000-0000-0000-0000-000000000000') {
            $primaryUserId = ''
        }

        if ([string]::IsNullOrWhiteSpace($primaryUserId)) {
            Write-Warning 'The device has no primary user. User-targeted assignments cannot be matched to this device.'
        }
        else {
            $primaryUserName = [string](
                Get-GraphObjectProperty `
                    -InputObject $selectedObject.ManagedDevice `
                    -Name 'userPrincipalName'
            )

            Write-Host "Primary user:            $primaryUserName" -ForegroundColor Cyan
            Write-Host "Primary user object ID:  $primaryUserId" -ForegroundColor Cyan
        }

        # Gather device properties used to evaluate assignment filter rules.
        $fullManagedDevice = $null

        if (-not [string]::IsNullOrWhiteSpace([string]$selectedObject.ManagedDeviceId)) {
            $fullManagedDevice = Get-ManagedDeviceFullRecord `
                -ManagedDeviceId ([string]$selectedObject.ManagedDeviceId)
        }

        if ($null -eq $fullManagedDevice) {
            $fullManagedDevice = $selectedObject.ManagedDevice
        }

        $deviceFilterProperties = New-DeviceFilterProperties `
            -ManagedDevice $fullManagedDevice `
            -EntraDevice $selectedObject.EntraDevice
    }

    Write-Section 'Resolving assignment groups'

    $targetGroupInformation = New-TargetGroupLookup `
        -ObjectType $selectedObjectType `
        -SelectedObject $selectedObject `
        -PrimaryUserId $primaryUserId

    $groupLookup = $targetGroupInformation.GroupLookup
    $groupKindLookup = $targetGroupInformation.GroupKindLookup
    $membershipResults = @(
        $targetGroupInformation.MembershipResults
    )

    if ($selectedObjectType -eq 'User') {
        Write-Host (
            'Resolved {0} direct or nested user group memberships.' -f
            $membershipResults.Count
        ) -ForegroundColor Green
    }
    elseif ($selectedObjectType -eq 'Device') {
        Write-Host (
            'Resolved {0} direct or nested device and primary-user group memberships.' -f
            $membershipResults.Count
        ) -ForegroundColor Green
    }
    else {
        $parentGroupCount = @(
            $membershipResults |
                Where-Object {
                    $_.Relationship -eq 'Parent group'
                }
        ).Count

        Write-Host (
            'Resolved the selected group and {0} parent group(s).' -f
            $parentGroupCount
        ) -ForegroundColor Green
    }

    Write-Section 'Searching Intune assignments'

    $searchParameters = @{
        GroupLookup       = $groupLookup
        GroupKindLookup   = $groupKindLookup
        SearchObjectType  = $selectedObjectType
        SearchObjectId    = [string]$selectedObject.id
        DeviceIdLookup    = $deviceIdLookup
        PrimaryUserId     = $primaryUserId
        SkipCleanup       = [bool]$SkipCleanupReport
        BatchSize         = $BatchSize
        MaximumRetryCount = $MaximumRetryCount
    }

    if ($null -ne $deviceFilterProperties) {
        $searchParameters['DeviceFilterProperties'] = $deviceFilterProperties
    }

    $searchResults = Search-IntuneAssignments @searchParameters

    if ($selectedObjectType -eq 'Device') {
        foreach ($result in @($searchResults.Assignments)) {
            $result | Add-Member -NotePropertyName SearchManagedDeviceId -NotePropertyValue $selectedObject.ManagedDeviceId -Force
            $result | Add-Member -NotePropertyName SearchEntraDeviceObjectId -NotePropertyValue $selectedObject.EntraDeviceObjectId -Force
            $result | Add-Member -NotePropertyName SearchAzureAdDeviceId -NotePropertyValue $selectedObject.AzureAdDeviceId -Force
        }
    }

    $assignmentResults = @(
        $searchResults.Assignments |
            Sort-Object `
                Category,
                ResourceType,
                ResourceName,
                AssignmentMode,
                TargetName
    )

    $cleanupResults = @(
        $searchResults.CleanupReport |
            Sort-Object FindingType, Category, ResourceType, ResourceName
    )

    $enrollmentProfileResults = @(
        $searchResults.EnrollmentProfiles |
            Sort-Object EnrollmentType, TokenName, ProfileName
    )

    $changeResults = @()

    if (-not [string]::IsNullOrWhiteSpace($ComparePreviousExport)) {
        $changeResults = @(
            Compare-AssignmentExport `
                -CurrentRows $assignmentResults `
                -PreviousPath $ComparePreviousExport
        )
    }

    $endpointResults = @(
        $searchResults.EndpointStatus |
            Sort-Object Category, ResourceType
    )

    $filterReportResults = @(
        $searchResults.FilterReport |
            Sort-Object FilterName
    )

    $filterUsageResults = @(
        $searchResults.FilterUsage |
            Sort-Object `
                FilterName,
                FilterMode,
                Category,
                ResourceType,
                ResourceName,
                TargetName
    )

    $assignmentSummary = @(
        $assignmentResults |
            Group-Object Category, ResourceType, AssignmentMode |
            ForEach-Object {
                $firstResult = $_.Group |
                    Select-Object -First 1

                [pscustomobject]@{
                    Category        = $firstResult.Category
                    ResourceType    = $firstResult.ResourceType
                    AssignmentMode  = $firstResult.AssignmentMode
                    AssignmentCount = $_.Count
                }
            } |
            Sort-Object Category, ResourceType, AssignmentMode
    )

    if (-not (Test-Path -Path $ExportFolder)) {
        New-Item `
            -Path $ExportFolder `
            -ItemType Directory `
            -Force |
            Out-Null
    }

    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'

    $safeObjectName = ConvertTo-SafeFileName `
        -Name $selectedObject.displayName

    $assignmentExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_IntuneAssignments_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $summaryExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_AssignmentSummary_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $membershipExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_AssignmentGroups_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $endpointExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_EndpointStatus_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $filterReportExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_AssignmentFilters_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $filterUsageExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_AssignmentFilterUsage_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $cleanupExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_CleanupReport_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $enrollmentProfileExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_EnrollmentProfiles_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $changesExport = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_ChangesSincePreviousExport_{2}.csv' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $htmlReportPath = Join-Path `
        -Path $ExportFolder `
        -ChildPath (
            '{0}_{1}_IntuneAssignmentReport_{2}.html' -f
            $selectedObjectType,
            $safeObjectName,
            $timestamp
        )

    $deviceDetailsExport = $null

    if ($selectedObjectType -eq 'Device') {
        $deviceDetailsExport = Join-Path `
            -Path $ExportFolder `
            -ChildPath (
                'Device_{0}_DeviceDetails_{1}.csv' -f
                $safeObjectName,
                $timestamp
            )

        [pscustomobject]@{
            DisplayName                = $selectedObject.displayName
            IntuneManagedDeviceName    = $selectedObject.ManagedDeviceName
            IntuneManagedDeviceId      = $selectedObject.ManagedDeviceId
            EntraDeviceDisplayName     = $selectedObject.EntraDeviceDisplayName
            EntraDeviceObjectId        = $selectedObject.EntraDeviceObjectId
            AzureAdDeviceId            = $selectedObject.AzureAdDeviceId
            OperatingSystem            = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'operatingSystem'
            OsVersion                  = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'osVersion'
            Manufacturer               = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'manufacturer'
            Model                      = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'model'
            SerialNumber               = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'serialNumber'
            ComplianceState            = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'complianceState'
            ManagementAgent            = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'managementAgent'
            ManagedDeviceOwnerType     = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'managedDeviceOwnerType'
            LastSyncDateTime           = Get-GraphObjectProperty -InputObject $selectedObject.ManagedDevice -Name 'lastSyncDateTime'
            EntraAccountEnabled        = Get-GraphObjectProperty -InputObject $selectedObject.EntraDevice -Name 'accountEnabled'
            EntraTrustType             = Get-GraphObjectProperty -InputObject $selectedObject.EntraDevice -Name 'trustType'
            EntraIsManaged             = Get-GraphObjectProperty -InputObject $selectedObject.EntraDevice -Name 'isManaged'
            EntraIsCompliant           = Get-GraphObjectProperty -InputObject $selectedObject.EntraDevice -Name 'isCompliant'
        } |
            Export-Csv `
                -Path $deviceDetailsExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($assignmentResults.Count -gt 0) {
        $assignmentResults |
            Export-Csv `
                -Path $assignmentExport `
                -NoTypeInformation `
                -Encoding UTF8

        $assignmentSummary |
            Export-Csv `
                -Path $summaryExport `
                -NoTypeInformation `
                -Encoding UTF8
    }
    else {
        [pscustomobject]@{
            SearchObjectType          = $selectedObjectType
            SearchObjectName          = $selectedObject.displayName
            SearchObjectId            = $selectedObject.id
            IntuneManagedDeviceId     = $selectedObject.ManagedDeviceId
            EntraDeviceObjectId       = $selectedObject.EntraDeviceObjectId
            AzureAdDeviceId           = $selectedObject.AzureAdDeviceId
            Message                   = 'No matching Intune assignments were found.'
        } |
            Export-Csv `
                -Path $assignmentExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($membershipResults.Count -gt 0) {
        $membershipResults |
            Sort-Object Relationship, GroupName |
            Export-Csv `
                -Path $membershipExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    $endpointResults |
        Export-Csv `
            -Path $endpointExport `
            -NoTypeInformation `
            -Encoding UTF8

    if ($filterReportResults.Count -gt 0) {
        $filterReportResults |
            Export-Csv `
                -Path $filterReportExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($filterUsageResults.Count -gt 0) {
        $filterUsageResults |
            Export-Csv `
                -Path $filterUsageExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($cleanupResults.Count -gt 0) {
        $cleanupResults |
            Export-Csv `
                -Path $cleanupExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($enrollmentProfileResults.Count -gt 0) {
        $enrollmentProfileResults |
            Export-Csv `
                -Path $enrollmentProfileExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    if ($changeResults.Count -gt 0) {
        $changeResults |
            Export-Csv `
                -Path $changesExport `
                -NoTypeInformation `
                -Encoding UTF8
    }

    Write-Section 'Results'

    Write-Host (
        'Matching assignment rows: {0}' -f
        $assignmentResults.Count
    ) -ForegroundColor Green

    $includedCount = @(
        $assignmentResults |
            Where-Object {
                $_.AssignmentMode -eq 'Include'
            }
    ).Count

    $excludedCount = @(
        $assignmentResults |
            Where-Object {
                $_.AssignmentMode -eq 'Exclude'
            }
    ).Count

    Write-Host "Include assignments:      $includedCount"
    Write-Host "Exclusion assignments:    $excludedCount"

    $resourceOutcomeGroups = @(
        $assignmentResults |
            Group-Object -Property {
                '{0}|{1}|{2}' -f $_.Category, $_.ResourceType, $_.ResourceId
            }
    )

    $applyingResourceCount = @(
        $resourceOutcomeGroups |
            Where-Object { $_.Group[0].ResourceEffective -eq 'Applies' }
    ).Count
    $notApplyingResources = @(
        $resourceOutcomeGroups |
            Where-Object { $_.Group[0].ResourceEffective -ne 'Applies' }
    )

    Write-Host "Resources that apply:     $applyingResourceCount" -ForegroundColor Green
    Write-Host (
        'Assigned but not applying: {0}' -f
        $notApplyingResources.Count
    ) -ForegroundColor Yellow

    if ($notApplyingResources.Count -gt 0) {
        Write-Host ''
        Write-Host 'Resources that match the searched object but do not apply:' -ForegroundColor Yellow

        foreach ($notApplyingGroup in $notApplyingResources) {
            $sampleRow = $notApplyingGroup.Group[0]
            $reasons = @(
                $notApplyingGroup.Group |
                    ForEach-Object { [string]$_.EffectiveResult } |
                    Sort-Object -Unique
            ) -join ' | '

            Write-Host (
                '  [{0}] {1}: {2}' -f
                $sampleRow.ResourceType,
                $sampleRow.ResourceName,
                $reasons
            )
        }
    }

    $failedEndpoints = @(
        $endpointResults |
            Where-Object {
                $_.Status -eq 'Failed'
            }
    )

    $partialEndpoints = @(
        $endpointResults |
            Where-Object {
                $_.Status -eq 'Partial'
            }
    )

    Write-Host "Endpoints unavailable:    $($failedEndpoints.Count)"
    Write-Host "Endpoints partially read: $($partialEndpoints.Count)"

    if ($assignmentSummary.Count -gt 0) {
        Write-Host ''

        $assignmentSummary |
            Format-Table `
                Category,
                ResourceType,
                AssignmentMode,
                AssignmentCount `
                -AutoSize
    }
    else {
        Write-Host ''
        Write-Host 'No matching Intune assignments were found.' `
            -ForegroundColor Yellow
    }

    Write-Section 'Assignment filters detected in the environment'

    if ($filterReportResults.Count -eq 0) {
        Write-Host 'No assignment filters were found.' -ForegroundColor Yellow
    }
    else {
        $inUseFilterCount = @(
            $filterReportResults |
                Where-Object { $_.UsageStatus -eq 'In use' }
        ).Count

        Write-Host (
            'Filters found: {0} ({1} in use, {2} unused)' -f
            $filterReportResults.Count,
            $inUseFilterCount,
            ($filterReportResults.Count - $inUseFilterCount)
        ) -ForegroundColor Green
        Write-Host (
            'Assignments using a filter: {0}' -f
            $filterUsageResults.Count
        )

        $maximumUsageLinesPerFilter = 25

        foreach ($filterRow in $filterReportResults) {
            Write-Host ''
            Write-Host (
                '{0}  [{1}]' -f
                $filterRow.FilterName,
                $filterRow.Platform
            ) -ForegroundColor Cyan
            Write-Host "  Filter ID: $($filterRow.FilterId)" -ForegroundColor DarkGray
            Write-Host "  Rule:      $($filterRow.Rule)"

            if ($filterRow.RuleMatchesSearchedDevice -ne 'N/A') {
                $deviceRuleNote = "  Device:    rule matches the searched device = $($filterRow.RuleMatchesSearchedDevice)"

                if ($filterRow.RuleMatchesSearchedDevice -eq 'Unknown') {
                    $deviceRuleNote = '{0} ({1})' -f $deviceRuleNote, $filterRow.DeviceEvaluationDetail
                }

                Write-Host $deviceRuleNote
            }

            Write-Host (
                '  Usage:     {0} assignment(s): {1} Include filter / {2} Exclude filter ({3})' -f
                $filterRow.TotalAssignments,
                $filterRow.IncludeFilterAssignments,
                $filterRow.ExcludeFilterAssignments,
                $filterRow.UsageStatus
            )

            $filterRowKey = ([string]$filterRow.FilterId).ToLowerInvariant()
            $usageRowsForFilter = @(
                $filterUsageResults |
                    Where-Object {
                        ([string]$_.FilterId).ToLowerInvariant() -eq $filterRowKey
                    }
            )

            $displayedUsageCount = 0

            foreach ($usageRow in $usageRowsForFilter) {
                if ($displayedUsageCount -ge $maximumUsageLinesPerFilter) {
                    Write-Host (
                        '    ... {0} more assignment(s); see the filter usage export.' -f
                        ($usageRowsForFilter.Count - $displayedUsageCount)
                    ) -ForegroundColor DarkGray
                    break
                }

                $matchNote = ''

                if ($usageRow.MatchesSearchedObject) {
                    $matchNote = '  <-- applies to the searched object'
                }

                Write-Host (
                    '    [{0} filter] {1}: {2} -> {3} ({4}, {5}){6}' -f
                    $usageRow.FilterMode,
                    $usageRow.ResourceType,
                    $usageRow.ResourceName,
                    $usageRow.TargetName,
                    $usageRow.AssignmentMode,
                    $usageRow.Intent,
                    $matchNote
                )

                $displayedUsageCount++
            }
        }
    }

    Write-Section 'Cleanup findings'

    if ($SkipCleanupReport) {
        Write-Host 'The cleanup report was skipped (-SkipCleanupReport).' -ForegroundColor Yellow
    }
    elseif ($cleanupResults.Count -eq 0) {
        Write-Host 'No cleanup findings.' -ForegroundColor Green
    }
    else {
        Write-Host (
            'Scanned {0} resource(s) and {1} assignment(s) tenant-wide. Findings: {2}' -f
            $searchResults.ResourcesScanned,
            $searchResults.AssignmentsScanned,
            $cleanupResults.Count
        ) -ForegroundColor Yellow
        Write-Host ''

        $cleanupResults |
            Group-Object FindingType |
            Sort-Object Name |
            ForEach-Object {
                [pscustomobject]@{
                    Finding = $_.Name
                    Count   = $_.Count
                }
            } |
            Format-Table Finding, Count -AutoSize
    }

    Write-Section 'Enrollment profiles (not group-assigned)'

    Write-Host (
        'Enrollment profiles found: {0}' -f
        $enrollmentProfileResults.Count
    )

    if ($enrollmentProfileResults.Count -gt 0) {
        $enrollmentProfileResults |
            Group-Object EnrollmentType |
            Sort-Object Name |
            ForEach-Object {
                [pscustomobject]@{
                    EnrollmentType = $_.Name
                    Count          = $_.Count
                }
            } |
            Format-Table EnrollmentType, Count -AutoSize
    }

    if (-not [string]::IsNullOrWhiteSpace($ComparePreviousExport)) {
        Write-Section 'Changes since the previous export'

        if ($changeResults.Count -eq 0) {
            Write-Host 'No differences from the previous export.' -ForegroundColor Green
        }
        else {
            $changeResults |
                Group-Object Change |
                Sort-Object Name |
                ForEach-Object {
                    [pscustomobject]@{
                        Change = $_.Name
                        Count  = $_.Count
                    }
                } |
                Format-Table Change, Count -AutoSize
        }
    }

    Write-Host ''
    Write-Host 'Assignment export:' -ForegroundColor Cyan
    Write-Host $assignmentExport

    if ($assignmentSummary.Count -gt 0) {
        Write-Host 'Summary export:' -ForegroundColor Cyan
        Write-Host $summaryExport
    }

    Write-Host 'Assignment-group export:' -ForegroundColor Cyan
    Write-Host $membershipExport

    Write-Host 'Endpoint-status export:' -ForegroundColor Cyan
    Write-Host $endpointExport

    if ($filterReportResults.Count -gt 0) {
        Write-Host 'Assignment-filter export:' -ForegroundColor Cyan
        Write-Host $filterReportExport
    }

    if ($filterUsageResults.Count -gt 0) {
        Write-Host 'Assignment-filter usage export:' -ForegroundColor Cyan
        Write-Host $filterUsageExport
    }

    if ($cleanupResults.Count -gt 0) {
        Write-Host 'Cleanup-report export:' -ForegroundColor Cyan
        Write-Host $cleanupExport
    }

    if ($enrollmentProfileResults.Count -gt 0) {
        Write-Host 'Enrollment-profile export:' -ForegroundColor Cyan
        Write-Host $enrollmentProfileExport
    }

    if ($changeResults.Count -gt 0) {
        Write-Host 'Changes export:' -ForegroundColor Cyan
        Write-Host $changesExport
    }

    if ($selectedObjectType -eq 'Device') {
        Write-Host 'Device-details export:' -ForegroundColor Cyan
        Write-Host $deviceDetailsExport
    }

    if (-not $SkipHtmlReport) {
        $summaryItems = @(
            [pscustomobject]@{ Label = 'Matching assignment rows'; Value = $assignmentResults.Count; Section = 'assignments' }
            [pscustomobject]@{ Label = 'Resources that apply'; Value = $applyingResourceCount; Section = 'assignments'; FilterColumn = 'ResourceEffective'; FilterOperator = 'eq'; FilterValue = 'Applies' }
            [pscustomobject]@{ Label = 'Assigned but not applying'; Value = $notApplyingResources.Count; Section = 'assignments'; FilterColumn = 'ResourceEffective'; FilterOperator = 'ne'; FilterValue = 'Applies' }
            [pscustomobject]@{ Label = 'Assignment filters'; Value = $filterReportResults.Count; Section = 'filters' }
            [pscustomobject]@{ Label = 'Assignments using a filter'; Value = $filterUsageResults.Count; Section = 'filterusage' }
            [pscustomobject]@{ Label = 'Cleanup findings'; Value = $cleanupResults.Count; Section = 'cleanup' }
            [pscustomobject]@{ Label = 'Enrollment profiles'; Value = $enrollmentProfileResults.Count; Section = 'enrollment' }
            [pscustomobject]@{ Label = 'Endpoints unavailable'; Value = $failedEndpoints.Count; Section = 'endpoints'; FilterColumn = 'Status'; FilterOperator = 'eq'; FilterValue = 'Failed' }
        )

        $htmlSections = New-Object System.Collections.Generic.List[string]

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title ('Intune assignments for {0}: {1}' -f $selectedObjectType, $selectedObject.displayName) `
                    -Id 'assignments' `
                    -Rows $assignmentResults `
                    -Columns @(
                        'Category', 'ResourceType', 'ResourceName', 'ResourceEffective',
                        'EffectiveResult', 'AssignmentMode', 'Intent', 'AppliesVia',
                        'TargetName', 'MatchReason', 'FilterName', 'FilterMode',
                        'FilterAllowsDevice', 'ScopeTags'
                    ) `
                    -Description 'Assignments that target the searched object. EffectiveResult accounts for exclusions (same user/device side only) and, for devices, whether the device satisfies each assignment filter.' `
                    -EmptyMessage 'No matching Intune assignments were found.'
            )
        )

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title 'Assignment filters in the environment' `
                    -Id 'filters' `
                    -Rows $filterReportResults `
                    -Columns @(
                        'FilterName', 'Platform', 'Rule', 'UsageStatus', 'TotalAssignments',
                        'IncludeFilterAssignments', 'ExcludeFilterAssignments',
                        'AssignedTargets', 'RuleMatchesSearchedDevice', 'ManagementType'
                    ) `
                    -EmptyMessage 'No assignment filters were found.'
            )
        )

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title 'Assignment filter usage' `
                    -Id 'filterusage' `
                    -Rows $filterUsageResults `
                    -Columns @(
                        'FilterName', 'FilterMode', 'Category', 'ResourceType', 'ResourceName',
                        'AssignmentMode', 'Intent', 'TargetName', 'MatchesSearchedObject',
                        'FilterAllowsDevice', 'ScopeTags'
                    ) `
                    -Description 'Every assignment in the tenant that uses a filter. FilterMode shows whether the filter is applied as Include or Exclude.' `
                    -EmptyMessage 'No assignments use a filter.'
            )
        )

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title 'Cleanup findings' `
                    -Id 'cleanup' `
                    -Rows $cleanupResults `
                    -Columns @(
                        'FindingType', 'Category', 'ResourceType', 'ResourceName',
                        'TargetName', 'Detail'
                    ) `
                    -EmptyMessage 'No cleanup findings (or the cleanup report was skipped).'
            )
        )

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title 'Enrollment profiles' `
                    -Id 'enrollment' `
                    -Rows $enrollmentProfileResults `
                    -Columns @(
                        'EnrollmentType', 'Platform', 'ProfileName', 'TokenName',
                        'EnrollmentMode', 'EnrolledDeviceCount', 'TokenExpirationDateTime',
                        'AssignmentNote'
                    ) `
                    -EmptyMessage 'No enrollment profiles were found.'
            )
        )

        if (-not [string]::IsNullOrWhiteSpace($ComparePreviousExport)) {
            $htmlSections.Add(
                (
                    ConvertTo-HtmlTableSection `
                        -Title 'Changes since the previous export' `
                        -Id 'changes' `
                        -Rows $changeResults `
                        -Columns @(
                            'Change', 'Category', 'ResourceType', 'ResourceName',
                            'AssignmentMode', 'TargetName', 'Detail'
                        ) `
                        -Description ('Compared with {0}' -f $ComparePreviousExport) `
                        -EmptyMessage 'No differences from the previous export.'
                )
            )
        }

        $htmlSections.Add(
            (
                ConvertTo-HtmlTableSection `
                    -Title 'Endpoint status' `
                    -Id 'endpoints' `
                    -Rows $endpointResults `
                    -Columns @(
                        'Category', 'ResourceType', 'Status', 'ResourceCount',
                        'ExpandedAssignments', 'AssignmentFailures', 'Error'
                    ) `
                    -EmptyMessage 'No endpoint status was recorded.'
            )
        )

        New-HtmlReport `
            -Title ('Intune assignment report: {0} {1}' -f $selectedObjectType, $selectedObject.displayName) `
            -Path $htmlReportPath `
            -SummaryItems $summaryItems `
            -Sections $htmlSections.ToArray()

        Write-Host 'HTML report:' -ForegroundColor Cyan
        Write-Host $htmlReportPath

        if (-not $SkipGridView) {
            try {
                Start-Process -FilePath $htmlReportPath
            }
            catch {
                Write-Verbose 'The HTML report could not be opened automatically.'
            }
        }
    }

    if (
        $assignmentResults.Count -gt 0 -and
        -not $SkipGridView
    ) {
        $gridViewCommand = Get-Command `
            -Name Out-GridView `
            -ErrorAction SilentlyContinue

        if ($gridViewCommand) {
            $assignmentResults |
                Out-GridView `
                    -Title (
                        'Intune assignments for {0}: {1}' -f
                        $selectedObjectType,
                        $selectedObject.displayName
                    )
        }
        else {
            $assignmentResults |
                Format-Table `
                    Category,
                    ResourceType,
                    ResourceName,
                    AssignmentMode,
                    Intent,
                    TargetName,
                    FilterName,
                    FilterMode `
                    -AutoSize
        }
    }

    if (
        $filterUsageResults.Count -gt 0 -and
        -not $SkipGridView -and
        (Get-Command -Name Out-GridView -ErrorAction SilentlyContinue)
    ) {
        $filterUsageResults |
            Out-GridView -Title 'Intune assignment filter usage (all assignments in the tenant)'
    }

    Write-Host ''
    Write-Host 'Search complete.' -ForegroundColor Green

    if ($PassThru) {
        [pscustomobject]@{
            SearchObjectType   = $selectedObjectType
            SearchObject       = $selectedObject
            Assignments        = $assignmentResults
            AssignmentGroups   = $membershipResults
            FilterReport       = $filterReportResults
            FilterUsage        = $filterUsageResults
            CleanupReport      = $cleanupResults
            EnrollmentProfiles = $enrollmentProfileResults
            Changes            = $changeResults
            EndpointStatus     = $endpointResults
            HtmlReport         = $(if ($SkipHtmlReport) { $null } else { $htmlReportPath })
            AssignmentExport   = $assignmentExport
        }
    }
}
catch {
    Write-Host ''
    Write-Host 'The Intune assignment search failed.' -ForegroundColor Red
    Write-Host (Get-GraphErrorMessage -ErrorRecord $_) -ForegroundColor Red

    if (
        $_.InvocationInfo -and
        $_.InvocationInfo.PositionMessage
    ) {
        Write-Host $_.InvocationInfo.PositionMessage -ForegroundColor DarkRed
    }

    throw
}

#endregion Main script
