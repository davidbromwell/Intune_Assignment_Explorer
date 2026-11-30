<#
Script Name: Start-IntuneAssignmentExplorer.ps1
Version: 1.0.0
Author: David Bromwell
Description: Windows desktop viewer for Intune assignment lookups and saved exports.
    Compares two assignment snapshots, shows every collected path for a resource,
    and copies an investigation summary on request. The collector remains separate.
Required Modules: Windows PowerShell 5.1 built-in modules. Live searches also
    require Microsoft.Graph.Authentication, installed for CurrentUser if missing.
Log Location: C:\ACR\Logs\Start-IntuneAssignmentExplorer_Log.txt

.PARAMETER CollectorPath
    Path to the existing Get-IntuneObjectAssignments PowerShell script.
    The original download name with (2) and the standard name are detected.
.PARAMETER ExportFolder
    Initial export directory. Live runs use a unique subdirectory beneath it.
.PARAMETER OpenRun
    An existing *_IntuneAssignments_yyyyMMdd_HHmmss.csv from the collector.
.PARAMETER Demo
    Start with a synthetic current run and baseline held in memory.
.PARAMETER SelfTest
    Validate the Windows UI and the three investigation actions using synthetic
    records. Exit without showing the main window, signing in, or copying data.
.PARAMETER DryRun
    Allow offline viewing and comparison. Disable live collection, dependency
    installation, and clipboard writes. The diagnostic log is still written.
.EXAMPLE
    .\Start-IntuneAssignmentExplorer.ps1 -Demo
.EXAMPLE
    .\Start-IntuneAssignmentExplorer.ps1 -CollectorPath '.\Get-IntuneObjectAssignments(2).ps1'
.NOTES
    Run from a local, interactive Windows PowerShell 5.1 STA session.
    Exit 0: Window closed normally.
    Exit 1: Startup, input, dependency, or unhandled application failure.
    Exit 2: Unsupported platform, PowerShell version, or apartment state.
    Recoverable actions report errors in the window and allow retry.
#>
[CmdletBinding(DefaultParameterSetName = 'Browse')]
param(
    [string]$CollectorPath,
    [string]$ExportFolder = 'C:\Temp\IntuneAssignmentLookup',
    [Parameter(Mandatory = $true, ParameterSetName = 'File')]
    [string]$OpenRun,
    [Parameter(Mandatory = $true, ParameterSetName = 'Demo')]
    [switch]$Demo,
    [Parameter(Mandatory = $true, ParameterSetName = 'Test')]
    [switch]$SelfTest,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$script:LogWriter = $null
$script:ExitCode = 0
$script:UI = @{}
$script:State = @{
    Run = $null
    Baseline = $null
    CompareRows = @()
    PathRows = @()
    Busy = $false
    Loading = $false
    Worker = $null
    Pending = $null
    Space = $null
    Table = $null
    ReportName = ''
}
$script:ReportFiles = [ordered]@{
    Assignments = 'IntuneAssignments'
    'Assignment summary' = 'AssignmentSummary'
    'Assignment groups' = 'AssignmentGroups'
    'Device details' = 'DeviceDetails'
    'Endpoint status' = 'EndpointStatus'
    'Filter inventory (tenant)' = 'AssignmentFilters'
    'Filter usage (tenant)' = 'AssignmentFilterUsage'
    'Cleanup findings (tenant)' = 'CleanupReport'
    'Enrollment profiles (tenant)' = 'EnrollmentProfiles'
    'Collector comparison' = 'ChangesSincePreviousExport'
}
$script:AssignmentColumns = @('ResourceName','ResourceType','EffectiveResult','AppliesVia','TargetName','AssignmentMode','Intent')
$script:CompareFields = @('Intent','AssignmentMode','TargetId','TargetType','TargetSide','AppliesVia','FilterId','FilterMode','FilterRule','FilterAllowsDevice','EffectiveResult','ResourceEffective')
$script:LogPath = 'C:\ACR\Logs\Start-IntuneAssignmentExplorer_Log.txt'

function Write-Log {
    param([ValidateSet('INFO','VERBOSE','WARNING','ERROR','SUCCESS')][string]$Level, [string]$Message)
    if ($null -ne $script:LogWriter) {
        $line = '{0} [{1}] {2}' -f [datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level, $Message
        $script:LogWriter.WriteLine($line)
    }
}

function Get-LocalPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { throw 'A file system path is required.' }
    $provider = $null
    $drive = $null
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path,[ref]$provider,[ref]$drive)
    if ($null -eq $provider -or $provider.Name -ne 'FileSystem') { throw 'Select a file system path.' }
    return $full
}

function Assert-SafeWritePath {
    param([string]$Path)
    $item = [IO.Path]::GetFullPath($Path)
    while ($item) {
        if ([IO.Directory]::Exists($item) -or [IO.File]::Exists($item)) {
            if (([IO.File]::GetAttributes($item) -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
                throw 'Choose a destination without redirected folders or symbolic links.'
            }
        }
        $parent = [IO.Path]::GetDirectoryName($item)
        if ($parent -eq $item) { break }
        $item = $parent
    }
}

function Initialize-Log {
    Assert-SafeWritePath $script:LogPath
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($script:LogPath))
    # Take the write handle before truncating so a second instance cannot erase an active log.
    $stream = [IO.File]::Open($script:LogPath,'OpenOrCreate','Write','Read')
    try {
        $stream.SetLength(0)
        $script:LogWriter = [IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false))
        $script:LogWriter.AutoFlush = $true
    } catch {
        $stream.Dispose()
        throw
    }
}

function Get-Field {
    param($Row, [string]$Name)
    if ($null -eq $Row) { return '' }
    $p = $Row.PSObject.Properties[$Name]
    if ($null -eq $p) { return '' }
    return [string]$p.Value
}

function New-Run {
    param([string]$Kind,[string]$Name,[string]$Stamp,[string]$File)
    return [pscustomobject]@{
        Kind = $Kind; Name = $Name; Stamp = $Stamp; File = $File
        Rows = @(); Files = @{}; Cache = @{}; Html = ''; HtmlSections = @{}
        Warnings = @(); Coverage = ''; Demo = $false
    }
}

function Read-AssignmentRows {
    param([string]$File)
    $records = @(Import-Csv -LiteralPath $File -Encoding UTF8 -ErrorAction Stop)
    if ($records.Count -eq 1 -and (Get-Field $records[0] 'Message') -eq 'No matching Intune assignments were found.') { return }
    if ($records.Count -eq 0) { throw 'The assignment CSV is empty. Select the original assignment export.' }
    foreach ($row in $records) {
        if (-not (Get-Field $row 'ResourceId') -or -not (Get-Field $row 'ResourceName')) {
            throw 'The CSV is missing resource identifiers or names. Select an IntuneAssignments export.'
        }
        $row
    }
}

function Set-Coverage {
    param($Run, [array]$Endpoints)
    if (-not $Endpoints.Count) {
        $Run.Warnings = @('Endpoint coverage is unknown. No endpoint status rows were available.')
        $Run.Coverage = $Run.Warnings[0]
        return
    }
    $Run.Warnings = @(foreach ($ep in $Endpoints) {
        $status = Get-Field $ep 'Status'
        $failures = Get-Field $ep 'AssignmentFailures'
        if ($status -ne 'Success' -or ($failures -and $failures -ne '0')) {
            '{0}: {1}. Assignment failures: {2}.' -f $ep.ResourceType, $status, $failures
        }
    })
    if ($Run.Warnings.Count) {
        $Run.Coverage = 'Partial coverage: {0} of {1} endpoint rows require review.' -f $Run.Warnings.Count,$Endpoints.Count
    } else {
        $Run.Coverage = 'All {0} recorded endpoint rows succeeded.' -f $Endpoints.Count
    }
}

function Read-Run {
    param([string]$File)
    $path = Get-LocalPath $File
    if (-not [IO.File]::Exists($path)) { throw 'The selected assignment CSV does not exist.' }
    $name = [IO.Path]::GetFileName($path)
    if ($name -notmatch '^(?<kind>Device|User|Group)_(?<name>.+)_IntuneAssignments_(?<stamp>\d{8}_\d{6})\.csv$') {
        throw 'Select the original Device, User, or Group IntuneAssignments CSV with its timestamped filename.'
    }
    $run = New-Run $Matches.kind $Matches.name $Matches.stamp $path
    $run.Rows = @(Read-AssignmentRows $path)
    $run.Cache['Assignments'] = $run.Rows
    $dir = [IO.Path]::GetDirectoryName($path)
    $prefix = '{0}_{1}_' -f $run.Kind,$run.Name
    foreach ($key in $script:ReportFiles.Keys) {
        $fileName = $prefix + $script:ReportFiles[$key] + '_' + $run.Stamp + '.csv'
        $sibling = [IO.Path]::Combine($dir,$fileName)
        if ([IO.File]::Exists($sibling)) { $run.Files[$key] = $sibling }
    }
    $html = [IO.Path]::Combine($dir,($prefix + 'IntuneAssignmentReport_' + $run.Stamp + '.html'))
    if ([IO.File]::Exists($html)) { $run.Html = $html }
    $ep = @()
    if ($run.Files.ContainsKey('Endpoint status')) {
        try {
            $ep = @(Import-Csv -LiteralPath $run.Files['Endpoint status'] -Encoding UTF8)
            $run.Cache['Endpoint status'] = $ep
        } catch {
            Write-Log WARNING 'Endpoint status could not be read. The assignment rows remain available.'
        }
    }
    Set-Coverage $run $ep
    return $run
}

function Get-IdentityKey {
    param($Row, [string[]]$Fields)
    $parts = foreach ($field in $Fields) {
        $value = Get-Field $Row $field
        '{0}:{1}' -f $value.Length,$value
    }
    return ($parts -join '|')
}

function Get-ResourcePaths {
    param($Run, $Row)
    $fields = @('Category','ResourceType','ResourceId')
    $key = Get-IdentityKey $Row $fields
    foreach ($path in $Run.Rows) {
        if ((Get-IdentityKey $path $fields) -eq $key) { $path }
    }
}

function New-Change {
    param([string]$Change,$Row,[string]$Detail)
    [pscustomobject][ordered]@{
        Change = $Change; ResourceName = $Row.ResourceName; ResourceType = $Row.ResourceType
        AssignmentMode = $Row.AssignmentMode; TargetName = $Row.TargetName; Detail = $Detail
        ResourceId = $Row.ResourceId; AssignmentId = $Row.AssignmentId
    }
}

function Get-RunChanges {
    param($Current,$Previous)
    # Match each assignment by ID when both snapshots support it. Legacy rows
    # use target identity; ambiguous legacy duplicates are explicitly reported.
    $useIds = $true
    foreach ($set in @($Current,$Previous)) {
        foreach ($row in $set.Rows) {
            if (-not (Get-Field $row 'AssignmentId')) { $useIds = $false; break }
        }
    }
    $fields = @('Category','ResourceType','ResourceId')
    if ($useIds) { $fields += 'AssignmentId' } else { $fields += @('TargetType','TargetId','AssignmentMode') }
    $index = @{}
    foreach ($side in @('Before','After')) {
        $set = $Current
        if ($side -eq 'Before') { $set = $Previous }
        foreach ($row in $set.Rows) {
            $key = Get-IdentityKey $row $fields
            if (-not $index.ContainsKey($key)) {
                $index[$key] = @{ Before = [Collections.Generic.List[object]]::new(); After = [Collections.Generic.List[object]]::new() }
            }
            $index[$key][$side].Add($row)
        }
    }
    foreach ($entry in $index.Values) {
        $before = $entry.Before
        $after = $entry.After
        if ($before.Count -gt 1 -or $after.Count -gt 1) {
            $sample = $null
            if ($after.Count) { $sample = $after[0] } else { $sample = $before[0] }
            New-Change 'Review' $sample ("Ambiguous matching key. Baseline rows: {0}. Current rows: {1}." -f $before.Count,$after.Count)
        } elseif (-not $before.Count) {
            New-Change 'Added' $after[0] 'Observed only in the current export.'
        } elseif (-not $after.Count) {
            New-Change 'Removed' $before[0] 'Observed only in the baseline export.'
        } else {
            $differences = foreach ($field in $script:CompareFields) {
                if ($null -eq $before[0].PSObject.Properties[$field] -or $null -eq $after[0].PSObject.Properties[$field]) { continue }
                $old = Get-Field $before[0] $field
                $new = Get-Field $after[0] $field
                if ($old -cne $new) { "{0}: '{1}' -> '{2}'" -f $field,$old,$new }
            }
            if ($differences) { New-Change 'Changed' $after[0] ($differences -join [Environment]::NewLine) }
        }
    }
}

function Get-InvestigationSummary {
    param($Run,$Row,$Baseline)
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add(('Intune assignment investigation | {0}: {1}' -f $Run.Kind,$Run.Name))
    $lines.Add(('Export: {0} | Resource: {1} | ID: {2}' -f $Run.Stamp,$Row.ResourceName,$Row.ResourceId))
    $lines.Add(('Resource outcome reported by collector: {0}' -f $Row.ResourceEffective))
    $lines.Add(('Selected assignment: {0} | {1} | {2}' -f $Row.AssignmentMode,$Row.TargetName,$Row.EffectiveResult))
    foreach ($path in @(Get-ResourcePaths $Run $Row)) {
        $filter = 'No assignment filter'
        if ((Get-Field $path 'FilterId') -and $path.FilterId -ne [guid]::Empty.ToString()) {
            $filter = '{0} filter {1} ({2}), allows device: {3}' -f $path.FilterMode,$path.FilterName,$path.FilterId,$path.FilterAllowsDevice
        }
        $lines.Add(('- {0} via {1} | Target: {2} | Intent: {3} | {4} | Result: {5}' -f $path.AssignmentMode,$path.AppliesVia,$path.TargetName,$path.Intent,$filter,$path.EffectiveResult))
        if ($path.MatchReason) { $lines.Add(('  Match: {0}' -f $path.MatchReason)) }
    }
    $lines.Add(('Current coverage: {0}' -f $Run.Coverage))
    foreach ($warning in $Run.Warnings) { $lines.Add(('  '+$warning)) }
    if ($Baseline) {
        $lines.Add(('Comparison baseline: {0} {1} | {2} | {3}' -f $Baseline.Kind,$Baseline.Name,$Baseline.Stamp,$Baseline.Coverage))
        foreach ($warning in $Baseline.Warnings) { $lines.Add(('  '+$warning)) }
    }
    return ($lines -join [Environment]::NewLine)
}

function New-DemoRun {
    param([switch]$Baseline)
    $stamp = '20261130_094200'
    if ($Baseline) { $stamp = '20261123_094200' }
    $run = New-Run 'Device' 'DEMO-PILOT-007' $stamp ''
    $run.Demo = $true
    $specs = @(
        @('Windows 11 25H2 - Monday - Required','Feature update','demo-policy','include-1','Include','Device','Windows 11 pilot','required','Applies'),
        @('Microsoft 365 Apps','Mobile app','demo-office','include-2','Include','Primary user','Corporate users','required','Applies')
    )
    if ($Baseline) {
        $specs += ,@('Legacy profile','Configuration','demo-legacy','include-3','Include','Device','Windows 11 pilot','','Applies')
    } else {
        $specs[0][8] = 'Blocked by exclusion: Feature update hold'
        $specs += ,@('Windows 11 25H2 - Monday - Required','Feature update','demo-policy','exclude-1','Exclude','Device','Feature update hold','','Exclusion in effect')
    }
    $run.Rows = @(foreach ($s in $specs) {
        $effective = 'Applies'
        if ($s[2] -eq 'demo-policy' -and -not $Baseline) { $effective = 'Does not apply' }
        [pscustomobject][ordered]@{
            ResourceName=$s[0]; ResourceType=$s[1]; Category=$s[1]; ResourceId=$s[2]; AssignmentId=$s[3]
            AssignmentMode=$s[4]; AppliesVia=$s[5]; TargetSide=$s[5]; TargetName=$s[6]; TargetId=$s[6]
            Intent=$s[7]; EffectiveResult=$s[8]; ResourceEffective=$effective
            MatchReason=('Matched group: '+$s[6]); FilterMode=''; FilterId=''; FilterName=''; FilterAllowsDevice='N/A'
        }
    })
    $ep = @([pscustomobject]@{ResourceType='Feature update';Status='Success';AssignmentFailures='0'})
    if (-not $Baseline) {
        $ep += [pscustomobject]@{ResourceType='Driver update';Status='Failed';AssignmentFailures='0';Error='Sample access denial.'}
    }
    $run.Cache = @{'Assignments'=$run.Rows;'Endpoint status'=$ep}
    Set-Coverage $run $ep
    return $run
}

function Get-HtmlSections {
    param([string]$File)
    # The collector HTML-encodes cell values. Read its section/table markup as
    # data and display it in native controls without executing report scripts.
    $source = [IO.File]::ReadAllText($File)
    foreach ($m in [regex]::Matches($source,'(?s)<section id="[^"]+">(?<body>.*?)</section>')) {
        $html = $m.Groups['body'].Value
        $title = [regex]::Match($html,'<h2>(?<name>[^<]+)')
        if ($title.Success) {
            [pscustomobject]@{Title=[Net.WebUtility]::HtmlDecode($title.Groups['name'].Value).Trim(); Body=$html}
        }
    }
}

function Read-HtmlSectionRows {
    param([string]$Html)
    $headers = @([regex]::Matches($Html,'(?s)<th>(.*?)</th>') | ForEach-Object { [Net.WebUtility]::HtmlDecode($_.Groups[1].Value) })
    if (-not $headers.Count) { return }
    $body = [regex]::Match($Html,'(?s)<tbody>(.*?)</tbody>').Groups[1].Value
    foreach ($tr in [regex]::Matches($body,'(?s)<tr>(.*?)</tr>')) {
        $cells = [regex]::Matches($tr.Groups[1].Value,'(?s)<td(?: class="[^"]*")?>(.*?)</td>')
        if ($cells.Count -ne $headers.Count) { throw 'The HTML table does not match its column headers.' }
        $record = [ordered]@{}
        for ($i=0; $i -lt $headers.Count; $i++) {
            $record[$headers[$i]] = [Net.WebUtility]::HtmlDecode($cells[$i].Groups[1].Value)
        }
        [pscustomobject]$record
    }
}

function Get-ViewRows {
    param([string]$Name)
    $run = $script:State.Run
    if ($Name -eq 'Assignment paths') { return $script:State.PathRows }
    if ($Name -eq 'Baseline comparison') { return $script:State.CompareRows }
    if ($run.Cache.ContainsKey($Name)) { return $run.Cache[$Name] }
    if ($run.Files.ContainsKey($Name)) {
        $run.Cache[$Name] = @(Import-Csv -LiteralPath $run.Files[$Name] -Encoding UTF8)
    } elseif ($run.HtmlSections.ContainsKey($Name)) {
        $run.Cache[$Name] = @(Read-HtmlSectionRows $run.HtmlSections[$Name])
    } else { throw 'This report is unavailable in the selected run.' }
    return $run.Cache[$Name]
}

function Get-PickedRow {
    $item = $script:UI.Grid.SelectedItem
    if ($null -eq $item -or $null -eq $script:State.Table) { return $null }
    return $script:State.VisibleSource[[int]$item.Row[$script:State.IndexColumn]]
}

function Show-Selection {
    $r = Get-PickedRow
    $script:UI.Details.Text = ''
    $isAssignment = $null -ne $r -and $script:State.ReportName -in @('Assignments','Assignment paths')
    $script:UI.Paths.IsEnabled = $isAssignment
    $script:UI.Copy.IsEnabled = $isAssignment -and -not $DryRun
    if ($null -ne $r) {
        $lines = foreach ($property in $r.PSObject.Properties) {
            if (-not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
                '{0}: {1}' -f $property.Name,$property.Value
            }
        }
        $script:UI.Details.Text = $lines -join ([Environment]::NewLine + [Environment]::NewLine)
    }
}

function Show-Grid {
    if ($script:State.Loading -or -not $script:State.Run -or -not $script:UI.Views.SelectedItem) { return }
    $name = [string]$script:UI.Views.SelectedItem
    $records = @(Get-ViewRows $name)
    $allFields = @()
    if ($records.Count) { $allFields = @($records[0].PSObject.Properties.Name) }
    $columns = $allFields
    if ($name -in @('Assignments','Assignment paths')) {
        $columns = @($script:AssignmentColumns | Where-Object { $_ -in $allFields })
    }
    $table = [Data.DataTable]::new()
    $indexName = '__ExplorerRow'
    while ($indexName -in $allFields) { $indexName += '_' }
    [void]$table.Columns.Add($indexName,[int])
    foreach ($field in $columns) { [void]$table.Columns.Add($field,[string]) }
    $query = $script:UI.Filter.Text.Trim()
    $table.BeginLoadData()
    for ($i=0; $i -lt $records.Count; $i++) {
        $record = $records[$i]
        if ($query) {
            $found = $false
            foreach ($p in $record.PSObject.Properties) {
                if (([string]$p.Value).IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0) { $found=$true; break }
            }
            if (-not $found) { continue }
        }
        $dr = $table.NewRow()
        $dr[$indexName] = $i
        foreach ($field in $columns) { $dr[$field] = Get-Field $record $field }
        $table.Rows.Add($dr)
    }
    $table.EndLoadData()
    $script:UI.Grid.ItemsSource = $null
    $script:State.Table = $table
    $script:State.VisibleSource = $records
    $script:State.IndexColumn = $indexName
    $script:State.ReportName = $name
    $script:UI.Grid.ItemsSource = $table.DefaultView
    $script:UI.Heading.Text = $name
    $script:UI.Count.Text = '{0} of {1} rows' -f $table.Rows.Count,$records.Count
    $script:UI.Context.Text = $script:State.Run.Coverage
    if ($name -eq 'Baseline comparison' -and $script:State.Baseline) {
        $b = $script:State.Baseline
        $script:UI.Context.Text = 'Baseline: {0} {1} | {2} | {3}   Current: {4}' -f $b.Kind,$b.Name,$b.Stamp,$b.Coverage,$script:State.Run.Coverage
        if ($b.Warnings.Count -or $script:State.Run.Warnings.Count) {
            $script:UI.Context.Text += ' Missing rows can reflect incomplete collection.'
        }
        if (-not $records.Count) { $script:UI.Count.Text = 'No differences in the compared fields.' }
    }
    if ($name -eq 'Assignment paths' -and $records.Count) { $script:UI.Heading.Text = 'Assignment paths | '+$records[0].ResourceName }
    if ($table.Rows.Count) { $script:UI.Grid.SelectedIndex=0 }
    Show-Selection
}

function Select-View {
    param([string]$Name)
    $script:State.Loading = $true
    try {
        if (-not $script:UI.Views.Items.Contains($Name)) { [void]$script:UI.Views.Items.Add($Name) }
        $script:UI.Views.SelectedItem = $Name
        $script:UI.Filter.Clear()
    } finally { $script:State.Loading = $false }
    Show-Grid
}

function Show-Run {
    param($Run)
    $script:State.Run=$Run
    $script:State.Baseline=$null
    $script:State.PathRows=@()
    $script:State.CompareRows=@()
    $script:State.Loading=$true
    try {
        $script:UI.Views.Items.Clear()
        foreach ($name in $script:ReportFiles.Keys) {
            if ($Run.Files.ContainsKey($name) -or $Run.Cache.ContainsKey($name)) { [void]$script:UI.Views.Items.Add($name) }
        }
        if ($Run.Html) { [void]$script:UI.Views.Items.Add('HTML report') }
        $script:UI.Title.Text='{0} | {1}' -f $Run.Kind,$Run.Name
        $script:UI.Stamp.Text='Export: '+$Run.Stamp
        if ($Run.Demo) { $script:UI.Stamp.Text+=' | Sample data' }
        $script:UI.Compare.IsEnabled=$true
    } finally { $script:State.Loading=$false }
    Select-View 'Assignments'
    Write-Log INFO ('Opened run with {0} assignment rows.' -f $Run.Rows.Count)
    if ($Run.Warnings.Count) { Write-Log WARNING $Run.Coverage }
}

function Choose-Csv {
    param([string]$Title)
    $dialog = [Microsoft.Win32.OpenFileDialog]::new()
    $dialog.Title=$Title
    $dialog.Filter='Assignment exports (*_IntuneAssignments_*.csv)|*_IntuneAssignments_*.csv|CSV files (*.csv)|*.csv'
    if ($script:State.Run -and $script:State.Run.File) {
        $dialog.InitialDirectory=[IO.Path]::GetDirectoryName($script:State.Run.File)
    } elseif ([IO.Directory]::Exists($script:ExportRoot)) {
        $dialog.InitialDirectory=$script:ExportRoot
    }
    if ($dialog.ShowDialog($script:Window) -eq $true) { return $dialog.FileName }
}

function Show-Comparison {
    param($Baseline)
    $current=$script:State.Run
    if ($current.File -and $current.File -eq $Baseline.File) { throw 'Select a different run as the baseline.' }
    $different = $current.Kind -ne $Baseline.Kind -or $current.Name -ne $Baseline.Name
    if ($current.Kind -eq 'Device' -and $Baseline.Kind -eq 'Device' -and $current.Rows.Count -and $Baseline.Rows.Count) {
        foreach ($idField in @('SearchEntraDeviceObjectId','SearchAzureAdDeviceId','SearchManagedDeviceId')) {
            $currentId = Get-Field $current.Rows[0] $idField
            $oldId = Get-Field $Baseline.Rows[0] $idField
            if ($currentId -and $oldId -and $currentId -ne $oldId) { $different = $true; break }
        }
    }
    if ($different) {
        $question='The target names, types, or device IDs differ. Compare baseline {0} {1} against current {2} {3}? Differences can reflect the search targets.' -f $Baseline.Kind,$Baseline.Name,$current.Kind,$current.Name
        if ([Windows.MessageBox]::Show($script:Window,$question,'Different search targets','YesNo','Question') -ne 'Yes') { return }
    }
    $changes = @(Get-RunChanges $current $Baseline | Sort-Object Change,ResourceType,ResourceName)
    $script:State.Baseline=$Baseline
    $script:State.CompareRows=$changes
    Select-View 'Baseline comparison'
    Write-Log SUCCESS ('Compared snapshots. Difference or review rows: {0}.' -f $changes.Count)
}

function Invoke-UiAction {
    param([scriptblock]$Action)
    try { & $Action } catch {
        # Log only the type. Graph errors and export data can include tenant information.
        Write-Log ERROR ('Action failed ({0}).' -f $_.Exception.GetType().Name)
        $script:UI.Status.Text='Action failed. Review the message and retry.'
        [void][Windows.MessageBox]::Show($script:Window,$_.Exception.Message,'Assignment Explorer','OK','Warning')
    }
}

function Install-ExplorerDependency {
    param([string]$Name)
    if ($Name -ne 'Microsoft.Graph.Authentication') { throw 'Unexpected module dependency.' }
    foreach ($cmd in @('Get-Module','Import-Module')) {
        if (-not (Get-Command $cmd -ErrorAction SilentlyContinue)) { throw "Required command unavailable: $cmd." }
    }
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        if (-not (Get-Command Install-Module -ErrorAction SilentlyContinue)) { throw 'PowerShellGet Install-Module is required to install the missing Graph module.' }
        if (-not (Get-Command Get-PackageProvider -ErrorAction SilentlyContinue)) { throw 'PackageManagement is required to install Graph Authentication.' }
        $nugetAvailable = @(Get-PackageProvider -ListAvailable -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'NuGet' -and $_.Version -ge [version]'2.8.5.201' })
        if (-not $nugetAvailable.Count) {
            if (-not (Get-Command Install-PackageProvider -ErrorAction SilentlyContinue)) { throw 'Install-PackageProvider is required to install the missing NuGet provider.' }
            Install-PackageProvider -Name NuGet -MinimumVersion '2.8.5.201' -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
        }
        Install-Module -Name $Name -Scope CurrentUser -Repository PSGallery -Force -ErrorAction Stop
    }
    Import-Module $Name -ErrorAction Stop
    foreach ($cmd in @('Connect-MgGraph','Get-MgContext','Invoke-MgGraphRequest','Set-MgGraphOption')) {
        if (-not (Get-Command $cmd -Module $Name -ErrorAction SilentlyContinue)) { throw "Graph Authentication lacks $cmd. Install a WAM-capable release." }
    }
    $option=Get-Command Set-MgGraphOption -Module $Name
    if ($option.Parameters.ContainsKey('EnableLoginByWAM')) {
        Set-MgGraphOption -EnableLoginByWAM $true -ErrorAction Stop
    } elseif (-not $option.Parameters.ContainsKey('DisableLoginByWAM')) {
        throw 'The installed Graph module does not expose a recognized WAM configuration. Update it before running a live search.'
    }
    # On current releases WAM is always enabled for the default Graph client ID.
}

function Show-CollectorChoice {
    param([array]$Candidates,[string]$Kind)
    $picker=[Windows.Window]::new()
    $picker.Title="Select the matching $Kind"
    $picker.Width=820
    $picker.Height=370
    $picker.WindowStartupLocation='CenterScreen'
    $panel=[Windows.Controls.DockPanel]::new()
    $panel.Margin=12
    $button=[Windows.Controls.Button]::new()
    $button.Content='Use selected match'
    $button.IsDefault=$true
    $button.Margin='0,8,0,0'
    [Windows.Controls.DockPanel]::SetDock($button,'Bottom')
    [void]$panel.Children.Add($button)
    $list=[Windows.Controls.ListBox]::new()
    foreach ($c in $Candidates) {
        $label = if ($Kind -eq 'Device') {
            '{0} | Intune: {1} | Entra: {2}' -f $c.displayName,$c.ManagedDeviceId,$c.EntraDeviceObjectId
        } elseif ($Kind -eq 'User') {
            '{0} | {1} | {2}' -f $c.displayName,$c.userPrincipalName,$c.id
        } else { '{0} | {1} | {2}' -f $c.displayName,$c.mail,$c.id }
        [void]$list.Items.Add($label)
    }
    $button.Add_Click({if ($list.SelectedIndex -ge 0) { $picker.DialogResult=$true }})
    [void]$panel.Children.Add($list)
    $picker.Content=$panel
    if ($picker.ShowDialog() -ne $true) { throw 'Object selection was canceled.' }
    return [string]($list.SelectedIndex+1)
}

$script:Collect = {
    param($File,$Kind,$Search,$Destination)
    $ErrorActionPreference='Stop'
    # Only the collector's numbered selection prompt can occur when object
    # type and search value are provided. Expose its actual candidates in WPF.
    function Read-Host {
        param([string]$Prompt)
        if ($Prompt -like 'Select a result from 1 to *' -and $Results.Count -gt 1) {
            return Show-CollectorChoice -Candidates $Results -Kind $ResultType
        }
        throw 'The collector requested unexpected console input. Check the collector version.'
    }
    [void](Install-ExplorerDependency 'Microsoft.Graph.Authentication')
    $output = & $File -ObjectType $Kind -SearchValue $Search -ExportFolder $Destination -SkipGridView -PassThru
    $result = @($output | Where-Object { $_.PSObject.Properties['AssignmentExport'] })
    if ($result.Count -ne 1 -or -not [IO.File]::Exists($result[0].AssignmentExport)) { throw 'The collector did not return a completed assignment export.' }
    return [string]$result[0].AssignmentExport
}

function Close-Worker {
    if ($script:State.Worker) { $script:State.Worker.Dispose() }
    if ($script:State.Space) { $script:State.Space.Dispose() }
    $script:State.Worker=$null
    $script:State.Space=$null
    $script:State.Pending=$null
    $script:State.Busy=$false
    $script:UI.Start.IsEnabled=-not $DryRun
    $script:UI.Open.IsEnabled=$true
}

function Start-Lookup {
    if ($DryRun -or $script:State.Busy) { return }
    if ([string]::IsNullOrWhiteSpace($script:UI.Search.Text)) { throw 'Enter a name, user principal name, or object ID.' }
    if (-not $script:Engine -or -not [IO.File]::Exists($script:Engine)) {
        throw 'Place the collector beside the launcher or supply its path using -CollectorPath.'
    }
    $kind=[string]$script:UI.Kind.SelectedItem
    $value=$script:UI.Search.Text.Trim()
    $cmd=Get-Command -Name $script:Engine -CommandType ExternalScript -ErrorAction Stop
    foreach ($p in @('ObjectType','SearchValue','ExportFolder','SkipGridView','PassThru')) {
        if (-not $cmd.Parameters.ContainsKey($p)) { throw "The selected collector does not implement -$p." }
    }
    $destination=[IO.Path]::Combine($script:ExportRoot,('Run_'+[datetime]::Now.ToString('yyyyMMdd_HHmmss')+'_'+[guid]::NewGuid().ToString('N').Substring(0,8)))
    Assert-SafeWritePath $destination
    $initial=[Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    foreach ($helper in @('Install-ExplorerDependency','Show-CollectorChoice')) {
        $definition=(Get-Command $helper -CommandType Function).Definition
        $initial.Commands.Add([Management.Automation.Runspaces.SessionStateFunctionEntry]::new($helper,$definition))
    }
    $script:State.Busy=$true
    try {
        $space=[RunspaceFactory]::CreateRunspace($initial)
        $script:State.Space=$space
        $space.ApartmentState='STA'
        $space.ThreadOptions='ReuseThread'
        $space.Open()
        $worker=[PowerShell]::Create()
        $script:State.Worker=$worker
        $worker.Runspace=$space
        [void]$worker.AddScript($script:Collect.ToString()).AddArgument($script:Engine).AddArgument($kind).AddArgument($value).AddArgument($destination)
        $script:State.Pending=$worker.BeginInvoke()
        $script:UI.Start.IsEnabled=$false
        $script:UI.Open.IsEnabled=$false
        $script:UI.Status.Text='Collecting. Complete the Graph sign-in or object selection dialog if prompted.'
        Write-Log INFO 'Live lookup started in a background STA runspace.'
        $script:Timer.Start()
    } catch { Close-Worker; throw }
}

function Complete-Lookup {
    if (-not $script:State.Pending -or -not $script:State.Pending.IsCompleted) { return }
    $script:Timer.Stop()
    try {
        $files=@($script:State.Worker.EndInvoke($script:State.Pending))
        if ($files.Count -ne 1) { throw 'No completed run was returned.' }
        $run=Read-Run ([string]$files[0])
        $collectionWarnings=@($script:State.Worker.Streams.Warning)
        if ($collectionWarnings.Count) {
            $run.Warnings += @($collectionWarnings | ForEach-Object { $_.Message })
            $run.Coverage += ' Collector warnings: '+$collectionWarnings.Count+'.'
        }
        Show-Run $run
        $script:UI.Status.Text='Collection complete. Exports: '+[IO.Path]::GetDirectoryName($run.File)
        Write-Log SUCCESS 'Live lookup completed.'
    } finally { Close-Worker }
}

$layout = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
 xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="Intune Assignment Explorer"
 Width="1280" Height="780" MinWidth="830" MinHeight="570" Background="#F4F7F8"
 WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13">
 <Window.Resources>
  <Style TargetType="Button"><Setter Property="Padding" Value="12,6"/><Setter Property="Margin" Value="3"/><Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#B3C5CA"/><Setter Property="BorderThickness" Value="1"/></Style>
  <Style TargetType="TextBox"><Setter Property="Padding" Value="6,4"/></Style>
 </Window.Resources>
 <DockPanel>
  <Border DockPanel.Dock="Top" Background="#162F3C" Padding="16,10">
   <DockPanel><Button x:Name="Open" DockPanel.Dock="Right" Content="Open saved run..."/>
    <StackPanel><TextBlock Foreground="White" FontSize="21" FontWeight="SemiBold" Text="Assignment Explorer"/>
    <TextBlock Foreground="#BCDBDC" Text="Microsoft Intune"/></StackPanel>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Top" Background="White" Padding="12,8">
   <DockPanel><Button x:Name="Start" DockPanel.Dock="Right" Content="Run lookup"/>
    <ComboBox x:Name="Kind" DockPanel.Dock="Left" Width="96" Margin="4" VerticalContentAlignment="Center" AutomationProperties.Name="Search object type"/>
    <TextBox x:Name="Search" Margin="4" VerticalContentAlignment="Center" ToolTip="Device or group name, UPN, or object ID" AutomationProperties.Name="Search value"/>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Bottom" Background="#E5EDEF" Padding="12,7">
   <TextBlock x:Name="Status" TextWrapping="Wrap" Text="Run a lookup or open the IntuneAssignments CSV from a saved run."/>
  </Border>
  <Border DockPanel.Dock="Left" Width="182" Background="#203D49" Padding="8,16">
   <DockPanel><TextBlock DockPanel.Dock="Top" Foreground="#C3DCDF" FontWeight="SemiBold" Text="REPORTS" Margin="7,0,0,12"/>
    <ListBox x:Name="Views" Background="#203D49" Foreground="White" BorderThickness="0" AutomationProperties.Name="Report views">
     <ListBox.ItemContainerStyle><Style TargetType="ListBoxItem"><Setter Property="Padding" Value="6,6"/>
      <Style.Triggers><Trigger Property="IsSelected" Value="True"><Setter Property="Foreground" Value="#112F38"/><Setter Property="Background" Value="#ACDBD2"/></Trigger></Style.Triggers>
     </Style></ListBox.ItemContainerStyle>
    </ListBox>
   </DockPanel>
  </Border>
  <Grid Margin="16">
   <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
   <StackPanel Grid.Row="0"><TextBlock x:Name="Title" Text="Assignment lookup" FontWeight="SemiBold" FontSize="25"/>
    <TextBlock x:Name="Stamp" Foreground="#536B76"/></StackPanel>
   <Border Grid.Row="1" Background="#E5F0EE" Padding="8" Margin="0,8"><TextBlock x:Name="Context" TextWrapping="Wrap" Text="Open a saved run to review assignments, targeting paths, and collection coverage."/></Border>
   <WrapPanel Grid.Row="2"><Button x:Name="Compare" Content="Compare baseline..." IsEnabled="False"/>
    <Button x:Name="Paths" Content="Show all paths" IsEnabled="False"/>
    <Button x:Name="Copy" Content="Copy investigation summary" IsEnabled="False"/></WrapPanel>
   <DockPanel Grid.Row="3" Margin="0,6"><Button DockPanel.Dock="Right" x:Name="Apply" Content="Filter"/>
    <TextBox x:Name="Filter" DockPanel.Dock="Right" Width="150" VerticalContentAlignment="Center" ToolTip="Filter rows, then press Enter" AutomationProperties.Name="Filter rows"/>
    <TextBlock x:Name="Heading" FontSize="17" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap" Text="Results"/></DockPanel>
   <Grid Grid.Row="4"><Grid.ColumnDefinitions><ColumnDefinition Width="3*" MinWidth="180"/><ColumnDefinition Width="5"/><ColumnDefinition Width="*" MinWidth="150"/></Grid.ColumnDefinitions>
    <DataGrid x:Name="Grid" Grid.Column="0" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False" AutoGenerateColumns="True"
      SelectionUnit="FullRow" SelectionMode="Single" EnableRowVirtualization="True" EnableColumnVirtualization="True"
      HeadersVisibility="Column" AlternatingRowBackground="#F0F7F5" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#D8E4E4"
      BorderBrush="#CBD8DC" Background="White" MaxColumnWidth="350"/>
    <GridSplitter Grid.Column="1" Width="5" HorizontalAlignment="Stretch" Background="#D5E0E1"/>
    <DockPanel Grid.Column="2" Background="White"><TextBlock DockPanel.Dock="Top" Margin="8" Text="Row details" FontWeight="SemiBold" Foreground="#1A675E"/>
     <TextBox x:Name="Details" IsReadOnly="True" BorderThickness="0" TextWrapping="Wrap" VerticalScrollBarVisibility="Auto" AutomationProperties.Name="Row details"/>
    </DockPanel></Grid>
   <TextBlock x:Name="Count" Grid.Row="5" Margin="0,4,0,0" Foreground="#4B626C"/>
  </Grid>
 </DockPanel>
</Window>
'@

function Invoke-ExplorerSelfTest {
    $current = New-DemoRun
    $previous = New-DemoRun -Baseline
    Show-Run $current
    # Force WPF layout and binding even though no desktop window is opened.
    $script:Window.Measure([Windows.Size]::new(1280,780))
    $script:Window.Arrange([Windows.Rect]::new(0,0,1280,780))
    $script:Window.UpdateLayout()
    if ($script:UI.Grid.Items.Count -ne 3) { throw 'Self-test failed: the assignment grid did not load.' }
    Show-Comparison $previous
    foreach ($kind in @('Added','Removed','Changed')) {
        $matching = @($script:State.CompareRows | Where-Object { $_.Change -eq $kind })
        if ($matching.Count -ne 1) { throw "Self-test failed: expected one $kind comparison row." }
    }
    if (@(Get-RunChanges $current $current).Count) { throw 'Self-test failed: an identical snapshot produced differences.' }
    $paths = @(Get-ResourcePaths $current $current.Rows[0])
    if ($paths.Count -ne 2 -or $paths[1].AssignmentMode -ne 'Exclude') { throw 'Self-test failed: expected both matching paths.' }
    $summary = Get-InvestigationSummary $current $current.Rows[0] $previous
    foreach ($value in @('DEMO-PILOT-007','Windows 11 pilot','Feature update hold','Driver update: Failed','20261123_094200')) {
        if (-not $summary.Contains($value)) { throw 'Self-test failed: the summary is incomplete.' }
    }
    Select-View 'Assignments'
    $script:UI.Filter.Text='Corporate users'
    Show-Grid
    if ($script:State.Table.Rows.Count -ne 1 -or (Get-PickedRow).ResourceId -ne 'demo-office') { throw 'Self-test failed: filtered selection resolved to the wrong assignment.' }
    if ($DryRun -and ($script:UI.Start.IsEnabled -or $script:UI.Copy.IsEnabled)) { throw 'Self-test failed: dry-run protections are inactive.' }
    $empty=New-Run 'Device' 'DEMO-PILOT-007' '20261130_100000' ''
    if (@(Get-RunChanges $empty $current).Count -ne 3) { throw 'Self-test failed: empty current run comparison.' }
    $rejected=$false
    try { [void](Read-Run $script:LogPath) } catch { $rejected=$true }
    if (-not $rejected) { throw 'Self-test failed: invalid input was accepted.' }
    $script:LogWriter.Flush()
    if (([IO.FileInfo]::new($script:LogPath)).Length -eq 0) { throw 'Self-test failed: the diagnostic log is empty.' }
}

function Show-SelectedView {
    if ($script:State.Loading -or $null -eq $script:UI.Views.SelectedItem) { return }
    $name = [string]$script:UI.Views.SelectedItem
    if ($name -eq 'HTML report') {
        $run=$script:State.Run
        if (-not $run.HtmlSections.Count) {
            foreach ($section in @(Get-HtmlSections $run.Html)) {
                $run.HtmlSections['HTML | '+$section.Title]=$section.Body
            }
        }
        if (-not $run.HtmlSections.Count) { throw 'No supported report sections were found in the HTML export.' }
        $script:State.Loading=$true
        try {
            foreach ($sectionName in @($run.HtmlSections.Keys | Sort-Object)) {
                if (-not $script:UI.Views.Items.Contains($sectionName)) { [void]$script:UI.Views.Items.Add($sectionName) }
            }
        } finally { $script:State.Loading=$false }
        $first=@($run.HtmlSections.Keys | Sort-Object)[0]
        Select-View $first
    } else {
        $script:UI.Filter.Clear()
        Show-Grid
    }
}

try {
    if ($env:OS -ne 'Windows_NT' -or $PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -ne 1 -or [Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        $script:ExitCode=2
        throw 'Start this launcher with Windows PowerShell 5.1 powershell.exe -STA -File.'
    }
    Initialize-Log
    Write-Log INFO 'Starting Intune Assignment Explorer 1.0.0.'
    foreach ($command in @('Add-Type','Import-Csv','Get-Command','Where-Object','ForEach-Object','Sort-Object','Get-Module','Import-Module','Out-Null')) {
        if (-not (Get-Command $command -ErrorAction SilentlyContinue)) { throw "Required Windows PowerShell command unavailable: $command." }
    }
    foreach ($dependency in @('WindowsBase','PresentationCore','PresentationFramework','System.Data')) {
        Add-Type -AssemblyName $dependency -ErrorAction Stop
    }
    $script:ExportRoot=Get-LocalPath $ExportFolder
    if ([IO.File]::Exists($script:ExportRoot)) { throw 'ExportFolder points to a file. Select a directory.' }
    $script:Engine=$null
    if ($CollectorPath) {
        $script:Engine=Get-LocalPath $CollectorPath
        if (-not [IO.File]::Exists($script:Engine) -or [IO.Path]::GetExtension($script:Engine) -ne '.ps1') { throw 'CollectorPath must identify an existing PowerShell script.' }
    } else {
        foreach ($candidate in @('Get-IntuneObjectAssignments(2).ps1','Get-IntuneObjectAssignments.ps1')) {
            $path=[IO.Path]::Combine($PSScriptRoot,$candidate)
            if ([IO.File]::Exists($path)) { $script:Engine=$path; break }
        }
    }
    $reader=[Xml.XmlNodeReader]::new([xml]$layout)
    try { $script:Window=[Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
    foreach ($name in @('Open','Start','Kind','Search','Status','Views','Title','Stamp','Context','Compare','Paths','Copy','Apply','Filter','Heading','Grid','Details','Count')) {
        $script:UI[$name]=$script:Window.FindName($name)
        if ($null -eq $script:UI[$name]) { throw "Window control unavailable: $name." }
    }
    foreach ($kind in @('Device','User','Group')) { [void]$script:UI.Kind.Items.Add($kind) }
    $script:UI.Kind.SelectedIndex=0
    $script:UI.Start.IsEnabled=-not $DryRun
    $script:Timer=[Windows.Threading.DispatcherTimer]::new()
    $script:Timer.Interval=[timespan]::FromMilliseconds(400)
    $script:Timer.Add_Tick({Invoke-UiAction {Complete-Lookup}})
    $script:UI.Open.Add_Click({Invoke-UiAction {
        $path=Choose-Csv 'Open the assignment export for the current run'
        if ($path) { Show-Run (Read-Run $path); $script:UI.Status.Text='Opened '+$path }
    }})
    $script:UI.Start.Add_Click({Invoke-UiAction {Start-Lookup}})
    $script:UI.Search.Add_KeyDown({param($sender,$eventArgs)
        if ($eventArgs.Key -eq 'Return') { $eventArgs.Handled=$true; Invoke-UiAction {Start-Lookup} }
    })
    $script:UI.Compare.Add_Click({Invoke-UiAction {
        if ($script:State.Run.Demo) {
            Show-Comparison (New-DemoRun -Baseline)
        } else {
            $path=Choose-Csv 'Choose the baseline assignment export'
            if ($path) { Show-Comparison (Read-Run $path) }
        }
    }})
    $script:UI.Paths.Add_Click({Invoke-UiAction {
        $row=Get-PickedRow
        if ($row) {
            $script:State.PathRows=@(Get-ResourcePaths $script:State.Run $row)
            Select-View 'Assignment paths'
            Write-Log VERBOSE ('Displayed {0} resource paths.' -f $script:State.PathRows.Count)
        }
    }})
    $script:UI.Copy.Add_Click({Invoke-UiAction {
        $row=Get-PickedRow
        if ($row -and -not $DryRun) {
            $summary=Get-InvestigationSummary $script:State.Run $row $script:State.Baseline
            [Windows.Clipboard]::SetText($summary)
            $script:UI.Status.Text='Investigation summary copied to the clipboard.'
            Write-Log SUCCESS 'Copied the selected investigation summary.'
        }
    }})
    $script:UI.Views.Add_SelectionChanged({Invoke-UiAction {Show-SelectedView}})
    $script:UI.Grid.Add_AutoGeneratingColumn({param($sender,$eventArgs)
        if ($eventArgs.PropertyName -eq $script:State.IndexColumn) { $eventArgs.Cancel=$true }
    })
    $script:UI.Grid.Add_SelectionChanged({Invoke-UiAction {Show-Selection}})
    $script:UI.Apply.Add_Click({Invoke-UiAction {Show-Grid}})
    $script:UI.Filter.Add_KeyDown({param($sender,$eventArgs)
        if ($eventArgs.Key -eq 'Return') { $eventArgs.Handled=$true; Invoke-UiAction {Show-Grid} }
    })
    $script:Window.Add_Closing({param($sender,$eventArgs)
        if ($script:State.Busy) {
            $eventArgs.Cancel=$true
            $script:UI.Status.Text='A lookup is in progress. Complete or cancel its sign-in or selection dialog, then close the window.'
        }
    })
    Write-Log VERBOSE 'Desktop controls initialized.'
    if ($OpenRun) { Show-Run (Read-Run $OpenRun) }
    if ($Demo) {
        Show-Run (New-DemoRun)
        $script:UI.Status.Text='Sample run. Select Compare baseline to see added, removed, and changed assignments.'
    }
    if ($DryRun) {
        $script:UI.Status.Text='Dry run. Offline viewing and comparison are available. Live collection and clipboard writes are disabled.'
        Write-Log INFO 'Dry run enabled.'
    }
    if ($SelfTest) {
        Invoke-ExplorerSelfTest
        [Console]::WriteLine('PASS: offline UI, comparison, assignment paths, summary, and expected errors.')
        Write-Log SUCCESS 'Offline self-test passed.'
    } else {
        [void]$script:Window.ShowDialog()
    }
    Write-Log SUCCESS 'Explorer closed normally.'
} catch {
    if ($script:ExitCode -eq 0) { $script:ExitCode=1 }
    Write-Log ERROR ('Explorer startup or execution failed ({0}).' -f $_.Exception.GetType().Name)
    [Console]::Error.WriteLine($_.Exception.Message)
} finally {
    if ($script:Timer) { $script:Timer.Stop() }
    if ($script:State.Worker -and -not $script:State.Busy) { Close-Worker }
    if ($script:LogWriter) { $script:LogWriter.Dispose() }
}
exit $script:ExitCode
