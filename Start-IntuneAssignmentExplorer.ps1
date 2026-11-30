<#
Script Name: Start-IntuneAssignmentExplorer.ps1
Version: 1.0.5
Author: David Bromwell
Description: Windows desktop viewer for Intune assignment lookups and saved exports.
    Compares two assignment snapshots, shows every collected path for a resource,
    and copies an investigation summary on request. Live report progress measures
    eight workflow stages, using resource-type counts during assignment processing.
    Report grids are prepared on a background runspace and reused within a run.
    Each lookup uses the User, Group, or Device type selected in the window.
    Live completion displays the export folder and actual filenames. Export
    saves the displayed grid as CSV or bundles the original run files as ZIP.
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
    records. Includes a temporary CSV and ZIP round trip unless -DryRun is set.
    Exit without showing the main window, signing in, or copying to the clipboard.
.PARAMETER DryRun
    Allow offline viewing and comparison. Disable live collection, dependency
    installation, manual export writes, and clipboard writes. The diagnostic log is still written.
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
    Progress = $null
    Space = $null
    Table = $null
    ReportName = ''
    ViewCache = @{}
    ViewJob = $null
    ViewSpace = $null
    WantedView = $null
    BindingGrid = $false
    OpeningLiveReport = $false
    ExportJob = $null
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

function New-ReportViewModel {
    param(
        [string]$Name, [object[]]$Records, [string[]]$AssignmentColumns,
        [string]$CsvPath, [string]$HtmlPath, [string]$SectionHtml, [string]$Query
    )
    $ErrorActionPreference = 'Stop'
    if ($HtmlPath) {
        $sections = @{}
        foreach ($section in (Get-HtmlSections $HtmlPath)) {
            $sections['HTML | '+$section.Title] = $section.Body
        }
        if (-not $sections.Count) { throw 'No supported report sections were found in the HTML export.' }
        return [pscustomobject]@{ Sections = $sections }
    }
    if ($CsvPath) {
        $Records = @(Import-Csv -LiteralPath $CsvPath -Encoding UTF8 -ErrorAction Stop)
    } elseif ($SectionHtml) {
        $Records = @(Read-HtmlSectionRows $SectionHtml)
    }
    if ($null -eq $Records) { $Records = @() }

    $allFields = @()
    if ($Records.Count) { $allFields = @($Records[0].PSObject.Properties.Name) }
    $columns = $allFields
    if ($Name -in @('Assignments','Assignment paths')) {
        $columns = @($AssignmentColumns | Where-Object { $_ -in $allFields })
    }
    $table = [Data.DataTable]::new()
    $indexName = '__ExplorerRow'
    while ($indexName -in $allFields) { $indexName += '_' }
    [void]$table.Columns.Add($indexName,[int])
    foreach ($field in $columns) { [void]$table.Columns.Add($field,[string]) }
    $table.BeginLoadData()
    try {
        for ($i = 0; $i -lt $Records.Count; $i++) {
            $properties = $Records[$i].PSObject.Properties
            if ($Query) {
                $found = $false
                foreach ($property in $properties) {
                    if (([string]$property.Value).IndexOf($Query,[StringComparison]::OrdinalIgnoreCase) -ge 0) {
                        $found = $true
                        break
                    }
                }
                if (-not $found) { continue }
            }
            $values = [object[]]::new($columns.Count + 1)
            $values[0] = $i
            for ($c = 0; $c -lt $columns.Count; $c++) {
                $values[$c + 1] = [string]$properties[$columns[$c]].Value
            }
            [void]$table.Rows.Add($values)
        }
    } finally { $table.EndLoadData() }

    # Build the index before the dispatcher binds the view. From here the
    # worker only reads the source records, never a table owned by WPF.
    return [pscustomobject]@{
        Records = $Records; Table = $table; View = $table.DefaultView; IndexColumn = $indexName
    }
}

function Get-PickedRow {
    $item = $script:UI.Grid.SelectedItem
    if ($null -eq $item -or $null -eq $script:State.Table) { return $null }
    return $script:State.VisibleSource[[int]$item.Row[$script:State.IndexColumn]]
}

function Show-Selection {
    if ($script:State.BindingGrid) { return }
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

function Set-ReportView {
    param([string]$Name,$Model)
    if ($Name -eq 'HTML report') {
        $script:State.Run.HtmlSections = $Model.Sections
        $names = @($Model.Sections.Keys | Sort-Object)
        foreach ($section in $names) {
            if (-not $script:UI.Views.Items.Contains($section)) { [void]$script:UI.Views.Items.Add($section) }
        }
        Select-View $names[0]
        return
    }
    $script:State.BindingGrid = $true
    try {
        $script:State.Table = $Model.Table
        $script:State.VisibleSource = $Model.Records
        $script:State.IndexColumn = $Model.IndexColumn
        $script:State.ReportName = $Name
        $script:UI.Grid.ItemsSource = $Model.View
        if ($Model.View.Count) { $script:UI.Grid.SelectedIndex = 0 }
    } finally { $script:State.BindingGrid = $false }
    $script:UI.Heading.Text = $Name
    $script:UI.Count.Text = '{0} of {1} rows' -f $Model.View.Count,$Model.Records.Count
    $run = $script:State.Run
    $script:UI.Context.Text = $run.Coverage
    if ($Name -eq 'Baseline comparison' -and $script:State.Baseline) {
        $b = $script:State.Baseline
        $script:UI.Context.Text = 'Baseline: {0} {1} | {2} | {3}   Current: {4}' -f $b.Kind,$b.Name,$b.Stamp,$b.Coverage,$run.Coverage
        if ($b.Warnings.Count -or $run.Warnings.Count) {
            $script:UI.Context.Text += ' Missing rows can reflect incomplete collection.'
        }
        if (-not $Model.Records.Count) { $script:UI.Count.Text = 'No differences in the compared fields.' }
    }
    if ($Name -eq 'Assignment paths' -and $Model.Records.Count) {
        $script:UI.Heading.Text = 'Assignment paths | '+$Model.Records[0].ResourceName
    }
    Show-Selection
    if ($script:State.OpeningLiveReport) {
        $caption = 'Report ready'
        if ($run.Warnings.Count) { $caption = 'Report ready with collection warnings. Review endpoint status.' }
        Show-LookupProgress 100 $caption
        $script:State.OpeningLiveReport = $false
    }
}

function Start-ReportViewLoad {
    param($Request)
    if (-not $script:State.ViewSpace) {
        $initial = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        foreach ($helper in @('New-ReportViewModel','Get-HtmlSections','Read-HtmlSectionRows')) {
            $definition = (Get-Command $helper -CommandType Function).Definition
            $initial.Commands.Add([Management.Automation.Runspaces.SessionStateFunctionEntry]::new($helper,$definition))
        }
        $space = [RunspaceFactory]::CreateRunspace($initial)
        try { $space.Open() } catch { $space.Dispose(); throw }
        $script:State.ViewSpace = $space
    }
    $name = $Request.Name
    $entry = $Request.Entry
    $run = $script:State.Run
    $argsForView = @{ Name = $name; AssignmentColumns = $script:AssignmentColumns }
    $query = ''
    if ($null -ne $entry.Base) {
        $query = $Request.Query
        $argsForView.Records = $entry.Base.Records
        $argsForView.Query = $query
    } elseif ($name -eq 'HTML report') {
        $argsForView.HtmlPath = $run.Html
    } elseif ($name -eq 'Assignment paths') {
        $argsForView.Records = $script:State.PathRows
    } elseif ($name -eq 'Baseline comparison') {
        $argsForView.Records = $script:State.CompareRows
    } elseif ($run.Cache.ContainsKey($name)) {
        $argsForView.Records = $run.Cache[$name]
    } elseif ($run.Files.ContainsKey($name)) {
        $argsForView.CsvPath = $run.Files[$name]
    } elseif ($run.HtmlSections.ContainsKey($name)) {
        $argsForView.SectionHtml = $run.HtmlSections[$name]
    } else { throw 'This report is unavailable in the selected run.' }

    $pipeline = [PowerShell]::Create()
    try {
        $pipeline.Runspace = $script:State.ViewSpace
        [void]$pipeline.AddCommand('New-ReportViewModel').AddParameters($argsForView)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $pending = $pipeline.BeginInvoke()
        $script:State.ViewJob = [pscustomobject]@{
            Name = $name; Entry = $entry; Query = $query; Pipeline = $pipeline; Pending = $pending; Clock = $clock
        }
        $script:ViewTimer.Start()
    } catch { $pipeline.Dispose(); throw }
}

function Complete-ReportViewLoad {
    $job = $script:State.ViewJob
    if ($null -eq $job -or -not $job.Pending.IsCompleted) { return }
    $script:ViewTimer.Stop()
    $script:State.ViewJob = $null
    $wanted = $script:State.WantedView
    $err = $null
    try {
        $output = @($job.Pipeline.EndInvoke($job.Pending))
        if ($output.Count -ne 1) { throw 'The report reader returned an unexpected result.' }
        $model = $output[0]
        if (-not $job.Query) { $job.Entry.Base = $model }
        $label = $job.Name
        if ($label.StartsWith('HTML | ')) { $label = 'HTML section' }
        Write-Log VERBOSE ('Prepared {0} in {1} ms.' -f $label,$job.Clock.ElapsedMilliseconds)
    } catch { $err = $_ } finally { $job.Pipeline.Dispose() }

    # Only the latest request may update the visible grid. Entries also have
    # distinct identities when switching runs, paths, or comparison baselines.
    if ($null -eq $wanted) { return }
    $sameEntry = [object]::ReferenceEquals($wanted.Entry,$job.Entry)
    if ($sameEntry -and ($wanted.Query -ceq $job.Query -or ($err -and -not $job.Query))) {
        $script:State.WantedView = $null
        if ($err) {
            $script:UI.Count.Text = 'Could not load the report. Select Filter to retry.'
            if ($script:State.OpeningLiveReport) {
                $script:State.OpeningLiveReport = $false
                Show-LookupProgress 87 'The exports were created, but the report view could not be opened.' -Failed
            }
            throw $err
        }
        Set-ReportView $job.Name $model
        return
    }
    # Use the submitted query even if the user is typing another filter.
    Show-Grid -RequestedQuery $wanted.Query
}

function Show-Grid {
    param([string]$RequestedQuery = $script:UI.Filter.Text.Trim())
    if ($script:State.Loading -or -not $script:State.Run -or -not $script:UI.Views.SelectedItem) { return }
    $name = [string]$script:UI.Views.SelectedItem
    $query = $RequestedQuery
    if ($name -eq 'HTML report') { $query = '' }
    if (-not $script:State.ViewCache.ContainsKey($name)) {
        $script:State.ViewCache[$name] = @{ Base = $null }
    }
    $entry = $script:State.ViewCache[$name]
    if (-not $query -and $null -ne $entry.Base) {
        $script:State.WantedView = $null
        $clock = [Diagnostics.Stopwatch]::StartNew()
        Set-ReportView $name $entry.Base
        if ($name -ne 'HTML report') {
            $label = $name
            if ($label.StartsWith('HTML | ')) { $label = 'HTML section' }
            Write-Log VERBOSE ('Reused {0} grid with {1} rows. Binding took {2} ms.' -f $label,$entry.Base.View.Count,$clock.ElapsedMilliseconds)
        }
        return
    }
    $request = [pscustomobject]@{ Name = $name; Entry = $entry; Query = $query }
    $script:State.WantedView = $request
    $script:State.Table = $null
    $script:State.VisibleSource = $null
    $script:State.ReportName = ''
    $script:UI.Grid.ItemsSource = $null
    $script:UI.Details.Clear()
    $script:UI.Copy.IsEnabled = $false
    $script:UI.Paths.IsEnabled = $false
    $script:UI.Context.Text = $script:State.Run.Coverage
    $script:UI.Heading.Text = $name
    $script:UI.Count.Text = 'Loading report...'
    if ($query) { $script:UI.Count.Text = 'Filtering rows...' }
    if (-not $script:State.ViewJob) { Start-ReportViewLoad $request }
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
    param($Run,[switch]$Live)
    $script:State.WantedView = $null
    $script:State.ViewCache = @{}
    $script:State.OpeningLiveReport = [bool]$Live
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
    Set-ExportAvailability
    Select-View 'Assignments'
    Write-Log INFO ('Opened run with {0} assignment rows.' -f $Run.Rows.Count)
    if ($Run.Warnings.Count) { Write-Log WARNING $Run.Coverage }
}

function Get-RunExportFiles {
    param($Run)
    foreach ($key in $script:ReportFiles.Keys) {
        if ($Run.Files.ContainsKey($key)) { [string]$Run.Files[$key] }
    }
    if ($Run.Html) { [string]$Run.Html }
}

function Show-RunReceipt {
    param($Run)
    $names = @(foreach ($path in (Get-RunExportFiles $Run)) {
        if ([IO.File]::Exists($path)) { [IO.Path]::GetFileName($path) }
    })
    $folder = [IO.Path]::GetDirectoryName($Run.File)
    $dialog = [Windows.Window]::new()
    $dialog.Owner = $script:Window
    $dialog.Title = 'Assignment Explorer | Lookup complete'
    $dialog.WindowStartupLocation = 'CenterOwner'
    $dialog.Width = 760
    $dialog.Height = 425
    $dialog.MinWidth = 380
    $dialog.MinHeight = 250
    $panel = [Windows.Controls.DockPanel]::new()
    $panel.Margin = 16
    $heading = [Windows.Controls.TextBlock]::new()
    $heading.FontSize = 18
    $heading.Text = 'Lookup complete. Report files exported: {0}.' -f $names.Count
    [Windows.Controls.DockPanel]::SetDock($heading,'Top')
    [void]$panel.Children.Add($heading)
    $ok = [Windows.Controls.Button]::new()
    $ok.Content = 'OK'
    $ok.Width = 82
    $ok.Margin = '0,8,0,0'
    $ok.HorizontalAlignment = 'Right'
    $ok.IsDefault = $true
    $ok.IsCancel = $true
    $ok.Add_Click({ $dialog.DialogResult = $true })
    [Windows.Controls.DockPanel]::SetDock($ok,'Bottom')
    [void]$panel.Children.Add($ok)
    $details = [Windows.Controls.TextBox]::new()
    $details.IsReadOnly = $true
    $details.Margin = '0,10,0,0'
    $details.Padding = 8
    $details.VerticalScrollBarVisibility = 'Auto'
    $details.TextWrapping = 'Wrap'
    $lines = @("Target: $($Run.Kind) | $($Run.Name)",$Run.Coverage,'','Export folder',$folder,'','Exported files') + $names
    $details.Text = $lines -join [Environment]::NewLine
    [void]$panel.Children.Add($details)
    $dialog.Content = $panel
    [void]$dialog.ShowDialog()
}

function Write-ExportContent {
    param($Plan,[IO.Stream]$Stream)
    if ($Plan.Format -eq 'Zip') {
        $archive = [IO.Compression.ZipArchive]::new($Stream,[IO.Compression.ZipArchiveMode]::Create,$true)
        try {
            foreach ($sourcePath in $Plan.Files) {
                $source = [IO.File]::OpenRead($sourcePath)
                try {
                    $entry = $archive.CreateEntry([IO.Path]::GetFileName($sourcePath),[IO.Compression.CompressionLevel]::Fastest)
                    $target = $entry.Open()
                    try { $source.CopyTo($target) } finally { $target.Dispose() }
                } finally { $source.Dispose() }
            }
        } finally { $archive.Dispose() }
        return
    }

    # The prepared table contains the applied filter. Give the export its own
    # view of the immutable rows so navigation and sorting can continue.
    $view = [Data.DataView]::new($Plan.Table,'',$Plan.Sort,[Data.DataViewRowState]::CurrentRows)
    try {
        $writer = [IO.StreamWriter]::new($Stream,[Text.UTF8Encoding]::new($true),65536,$true)
        try {
            $values = [string[]]::new($Plan.Columns.Count)
            for ($i = 0; $i -lt $values.Length; $i++) {
                $values[$i] = '"' + $Plan.Columns[$i].Replace('"','""') + '"'
            }
            $writer.WriteLine([string]::Join(',',$values))
            foreach ($row in $view) {
                for ($i = 0; $i -lt $values.Length; $i++) {
                    $value = [string]$row.Row[$Plan.Columns[$i]]
                    $values[$i] = '"' + $value.Replace('"','""') + '"'
                }
                $writer.WriteLine([string]::Join(',',$values))
            }
        } finally { $writer.Dispose() }
    } finally { $view.Dispose() }
}

function Save-ReportExport {
    param($Plan)
    $ErrorActionPreference = 'Stop'
    $path = $Plan.Path
    Assert-SafeWritePath $path
    $dir = [IO.Path]::GetDirectoryName($path)
    if (-not [IO.Directory]::Exists($dir)) { throw 'The export destination folder is unavailable.' }
    if ($Plan.Files -contains $path) { throw 'Choose a filename different from the original run exports.' }
    $temporary = [IO.Path]::Combine($dir,('.intune-export-' + [guid]::NewGuid().ToString('N') + '.tmp'))
    $stream = [IO.File]::Open($temporary,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
    try {
        try { Write-ExportContent $Plan $stream } finally { $stream.Dispose() }
        Assert-SafeWritePath $path
        if ($null -ne $Plan.OriginalWriteTime) {
            $existing = [IO.FileInfo]::new($path)
            if (-not $existing.Exists -or $existing.Length -ne $Plan.OriginalLength -or $existing.LastWriteTimeUtc -ne $Plan.OriginalWriteTime) {
                throw 'The destination changed after selection. Choose the destination again.'
            }
            [IO.File]::Replace($temporary,$path,[System.Management.Automation.Language.NullString]::Value)
        } else {
            [IO.File]::Move($temporary,$path)
        }
    } finally {
        # The only cleanup target is the unique staging file created above.
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
    return $path
}

function Set-ExportAvailability {
    $script:UI.Export.IsEnabled = $null -ne $script:State.Run -and -not $DryRun -and
        -not $script:State.Busy -and $null -eq $script:State.ExportJob
}

function Start-ManualExport {
    param([ValidateSet('Csv','Zip')][string]$Format)
    $run = $script:State.Run
    if (-not $run -or $DryRun -or $script:State.Busy -or $script:State.ExportJob) { return }
    $plan = @{
        Format = $Format; Files = @(Get-RunExportFiles $run); Columns = @()
        Table = $null; Sort = ''; Path = ''; OriginalWriteTime = $null; OriginalLength = 0
    }
    $dialog = [Microsoft.Win32.SaveFileDialog]::new()
    $dialog.AddExtension = $true
    $dialog.CheckPathExists = $true
    $dialog.OverwritePrompt = $false
    $suffix = 'Reports'
    if ($Format -eq 'Csv') {
        if (-not $script:State.Table) { throw 'Select a report and wait for its rows to load.' }
        $plan.Table = $script:State.Table
        $plan.Sort = $plan.Table.DefaultView.Sort
        $plan.Columns = @(foreach ($column in @($script:UI.Grid.Columns | Sort-Object DisplayIndex)) {
            $field = [string]$column.Header
            if ($column.Visibility -eq 'Visible' -and $field -ne $script:State.IndexColumn -and $plan.Table.Columns.Contains($field)) { $field }
        })
        if (-not $plan.Columns.Count) { throw 'The selected report has no columns to export.' }
        $dialog.Title = 'Export current report view'
        $dialog.Filter = 'CSV report (*.csv)|*.csv'
        $suffix = $script:State.ReportName
    } else {
        if (-not $plan.Files.Count) { throw 'Open a saved run or complete a live lookup to export the original files.' }
        $dialog.Title = 'Export all original run files'
        $dialog.Filter = 'ZIP archive (*.zip)|*.zip'
    }
    $extension = '.' + $Format.ToLowerInvariant()
    $dialog.DefaultExt = $extension
    $stem = '{0}_{1}_{2}' -f $run.Kind,$run.Name,$suffix
    foreach ($invalid in [IO.Path]::GetInvalidFileNameChars()) { $stem = $stem.Replace([char]$invalid,[char]'_') }
    if ($stem.Length -gt 120) { $stem = $stem.Substring(0,120) }
    $dialog.FileName = $stem + '_' + $run.Stamp + $extension
    if ($run.File) { $dialog.InitialDirectory = [IO.Path]::GetDirectoryName($run.File) }
    if ($dialog.ShowDialog($script:Window) -ne $true) { return }
    $plan.Path = [IO.Path]::GetFullPath($dialog.FileName)
    if ([IO.Path]::GetExtension($plan.Path) -ne $extension) { throw "Choose a filename ending in $extension." }
    if ($plan.Files -contains $plan.Path) { throw 'Choose a different filename to preserve the original run export.' }
    Assert-SafeWritePath $plan.Path
    $existing = [IO.FileInfo]::new($plan.Path)
    if ($existing.Exists) {
        $plan.OriginalWriteTime = $existing.LastWriteTimeUtc
        $plan.OriginalLength = $existing.Length
        if ([Windows.MessageBox]::Show($script:Window,"Replace the existing file?`r`n$($plan.Path)",'Export reports','YesNo','Question') -ne 'Yes') { return }
    }
    $pipeline = [PowerShell]::Create()
    try {
        $definitions = foreach ($helper in @('Assert-SafeWritePath','Write-ExportContent','Save-ReportExport')) {
            $definition = (Get-Command $helper -CommandType Function).Definition
            "function $helper {$definition}"
        }
        $workerBody = (@('param($Plan)') + $definitions + 'Save-ReportExport $Plan') -join [Environment]::NewLine
        [void]$pipeline.AddScript($workerBody).AddArgument($plan)
        $pending = $pipeline.BeginInvoke()
        $script:State.ExportJob = [pscustomobject]@{ Pipeline = $pipeline; Pending = $pending; Format = $Format }
    } catch { $pipeline.Dispose(); throw }
    Set-ExportAvailability
    $script:UI.Status.Text = 'Writing the selected export...'
    Write-Log INFO ("Started {0} report export." -f $Format)
    $script:ExportTimer.Start()
}

function Complete-ManualExport {
    $job = $script:State.ExportJob
    if (-not $job -or -not $job.Pending.IsCompleted) { return }
    $script:ExportTimer.Stop()
    try {
        $paths = @($job.Pipeline.EndInvoke($job.Pending))
        if ($paths.Count -ne 1 -or -not [IO.File]::Exists([string]$paths[0])) { throw 'The export did not return a saved file.' }
        $script:UI.Status.Text = 'Export saved: ' + [string]$paths[0]
        Write-Log SUCCESS ("Finished {0} report export." -f $job.Format)
    } finally {
        $script:State.ExportJob = $null
        $job.Pipeline.Dispose()
        Set-ExportAvailability
    }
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
    [void]$script:State.ViewCache.Remove('Baseline comparison')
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

function Update-CollectorMilestone {
    param([hashtable]$Channel, [string]$Message)

    # The collector already emits these milestones on the information stream.
    # Each stage has equal weight. A type announcement starts that type, so
    # only preceding types count as processed. Graph paging has no known ETA.
    $completed = 0.0
    switch -Exact ($Message) {
        'Microsoft Graph connection' { $caption = 'Connecting to Microsoft Graph' }
        'Object selection' { $completed = 1; $caption = 'Finding the search target' }
        'Resolved object' { $completed = 1; $caption = 'Reading the selected target' }
        'Resolving assignment groups' { $completed = 1; $caption = 'Resolving group memberships' }
        'Searching Intune assignments' { $completed = 2; $caption = 'Collecting Intune resource inventories' }
        'Retrieving assignment filters...' { $completed = 4; $caption = 'Retrieving assignment filters' }
        'Evaluating assignment filter rules against the searched device...' { $completed = 4; $caption = 'Evaluating device filters' }
        'Resolving assignment target groups...' { $completed = 4; $caption = 'Resolving assignment targets' }
        'Building the cleanup report...' { $completed = 4; $caption = 'Building cleanup findings' }
        'Retrieving enrollment profiles...' { $completed = 5; $caption = 'Collecting enrollment profiles and preparing exports' }
        'Results' { $completed = 6; $caption = 'CSV exports ready. Generating the report' }
        default {
            if ($Message -notmatch '^\[(?<index>[1-9]\d{0,6})/(?<total>[1-9]\d{0,6})\] Processing (?<type>[^\r\n]+): \d+ resource\(s\)\.\.\.$') { return }
            $index = [int]$Matches['index']
            $total = [int]$Matches['total']
            if ($index -gt $total) { return }
            $completed = 3 + (($index - 1.0) / $total)
            $caption = 'Processing assignments for type {0} of {1}: {2}' -f $index,$total,$Matches['type']
        }
    }
    $percent = [int][Math]::Floor(100.0 * $completed / 8)
    if ($percent -ge $Channel.Current.Percent) {
        # Replace one immutable snapshot so percent and caption are read together.
        $Channel.Current = [pscustomobject]@{ Percent = $percent; Caption = $caption }
    }
}

function Show-LookupProgress {
    param([int]$Percent, [string]$Caption, [switch]$Failed)
    $script:UI.ProgressArea.Visibility = 'Visible'
    $script:UI.ReportProgress.Value = $Percent
    $script:UI.ProgressPercent.Text = '{0}%' -f $Percent
    $script:UI.ProgressCaption.Text = $Caption
    if ($Failed) {
        $script:UI.ReportProgress.Foreground = [Windows.Media.Brushes]::Firebrick
    } else {
        $script:UI.ReportProgress.Foreground = [Windows.Media.Brushes]::Teal
    }
}

$script:Collect = {
    param($File,$Kind,$Search,$Destination,$ProgressChannel)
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
    $output = & $File -ObjectType $Kind -SearchValue $Search -ExportFolder $Destination -SkipGridView -PassThru 6>&1 | ForEach-Object {
        if ($_ -is [Management.Automation.InformationRecord]) {
            if ($_.Tags -contains 'PSHOST') {
                Update-CollectorMilestone $ProgressChannel ([string]$_.MessageData.Message)
            }
        } else {
            $_
        }
    }
    $result = @($output | Where-Object { $_.PSObject.Properties['AssignmentExport'] })
    if ($result.Count -ne 1 -or -not [IO.File]::Exists($result[0].AssignmentExport)) { throw 'The collector did not return a completed assignment export.' }
    $ProgressChannel.Current = [pscustomobject]@{ Percent = 87; Caption = 'Opening the generated report' }
    return [string]$result[0].AssignmentExport
}

function Close-Worker {
    if ($script:State.Worker) { $script:State.Worker.Dispose() }
    if ($script:State.Space) { $script:State.Space.Dispose() }
    $script:State.Worker=$null
    $script:State.Space=$null
    $script:State.Pending=$null
    $script:State.Progress=$null
    $script:State.Busy=$false
    $script:UI.Start.IsEnabled=-not $DryRun
    $script:UI.Open.IsEnabled=$true
    Set-ExportAvailability
}

function Start-Lookup {
    if ($DryRun -or $script:State.Busy) { return }
    if ([string]::IsNullOrWhiteSpace($script:UI.Search.Text)) { throw 'Enter a name, user principal name, or object ID.' }
    if (-not $script:Engine -or -not [IO.File]::Exists($script:Engine)) {
        throw 'Place the collector beside the launcher or supply its path using -CollectorPath.'
    }
    $value=$script:UI.Search.Text.Trim()
    $kind=[string]$script:UI.Kind.SelectedItem
    $cmd=Get-Command -Name $script:Engine -CommandType ExternalScript -ErrorAction Stop
    foreach ($p in @('ObjectType','SearchValue','ExportFolder','SkipGridView','PassThru')) {
        if (-not $cmd.Parameters.ContainsKey($p)) { throw "The selected collector does not implement -$p." }
    }
    $destination=[IO.Path]::Combine($script:ExportRoot,('Run_'+[datetime]::Now.ToString('yyyyMMdd_HHmmss')+'_'+[guid]::NewGuid().ToString('N').Substring(0,8)))
    Assert-SafeWritePath $destination
    $initial=[Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    foreach ($helper in @('Install-ExplorerDependency','Show-CollectorChoice','Update-CollectorMilestone')) {
        $definition=(Get-Command $helper -CommandType Function).Definition
        $initial.Commands.Add([Management.Automation.Runspaces.SessionStateFunctionEntry]::new($helper,$definition))
    }
    $initialProgress = [pscustomobject]@{ Percent = 0; Caption = 'Preparing the report and checking dependencies' }
    $script:State.Progress = [hashtable]::Synchronized(@{ Current = $initialProgress })
    Show-LookupProgress $initialProgress.Percent $initialProgress.Caption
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
        [void]$worker.AddScript($script:Collect.ToString()).AddArgument($script:Engine).AddArgument($kind).AddArgument($value).AddArgument($destination).AddArgument($script:State.Progress)
        $script:State.Pending=$worker.BeginInvoke()
        $script:State.OpeningLiveReport=$false
        $script:UI.Start.IsEnabled=$false
        $script:UI.Open.IsEnabled=$false
        Set-ExportAvailability
        $script:UI.Status.Text="$kind lookup in progress. Complete the Graph sign-in or object selection dialog if prompted."
        Write-Log INFO "$kind lookup started in a background STA runspace."
        $script:Timer.Start()
    } catch {
        Show-LookupProgress 0 'Report could not start' -Failed
        Close-Worker
        throw
    }
}

function Complete-Lookup {
    if (-not $script:State.Pending) { return }
    $snapshot = $script:State.Progress.Current
    if ($script:UI.ProgressCaption.Text -ne $snapshot.Caption -or $script:UI.ReportProgress.Value -ne $snapshot.Percent) {
        Show-LookupProgress $snapshot.Percent $snapshot.Caption
        # Give WPF a render pass before loading a potentially large export.
        if ($snapshot.Percent -eq 87) { return }
    }
    if (-not $script:State.Pending.IsCompleted) { return }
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
        Show-Run $run -Live
        $script:UI.Status.Text='Collection complete. Exports: '+[IO.Path]::GetDirectoryName($run.File)
        Write-Log SUCCESS 'Live lookup completed.'
    } catch {
        $last = $script:State.Progress.Current
        Show-LookupProgress $last.Percent ('Report stopped while: '+$last.Caption) -Failed
        Write-Log WARNING ('Report stopped at {0}%.' -f $last.Percent)
        if ($_.Exception -is [Management.Automation.MethodInvocationException] -and $_.Exception.InnerException) {
            throw $_.Exception.InnerException
        }
        throw
    } finally { Close-Worker }
    Show-RunReceipt $run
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
   <DockPanel><Button x:Name="Export" DockPanel.Dock="Right" Content="Export reports..." IsEnabled="False"/>
    <Button x:Name="Open" DockPanel.Dock="Right" Content="Open saved run..."/>
    <StackPanel><TextBlock Foreground="White" FontSize="21" FontWeight="SemiBold" Text="Assignment Explorer"/>
    <TextBlock Foreground="#BCDBDC" Text="Microsoft Intune"/></StackPanel>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Top" Background="White" Padding="12,8">
   <DockPanel><Button x:Name="Start" DockPanel.Dock="Right" Content="Run lookup"/>
    <ComboBox x:Name="Kind" DockPanel.Dock="Left" Width="96" Margin="4" VerticalContentAlignment="Center" ToolTip="Select the type of object to look up." AutomationProperties.Name="Search object type"/>
    <TextBox x:Name="Search" Margin="4" VerticalContentAlignment="Center" ToolTip="Device or group name, UPN, or object ID" AutomationProperties.Name="Search value"/>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Bottom" Background="#E5EDEF" Padding="12,7">
   <StackPanel>
    <Grid x:Name="ProgressArea" Visibility="Collapsed" Margin="0,1,0,6">
     <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
     <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
     <TextBlock x:Name="ProgressCaption" TextWrapping="Wrap" Foreground="#163E4C" FontWeight="SemiBold"/>
     <TextBlock x:Name="ProgressPercent" Grid.Column="1" Margin="10,0,0,0" FontWeight="SemiBold"/>
     <ProgressBar x:Name="ReportProgress" Grid.Row="1" Grid.ColumnSpan="2" Height="9" Minimum="0" Maximum="100"
       Margin="0,4,0,0" Foreground="Teal" Background="#D2E0E2" AutomationProperties.Name="Report generation progress"
       ToolTip="Progress through eight report stages. Graph paging and retries can extend a stage."/>
    </Grid>
    <TextBlock x:Name="Status" TextWrapping="Wrap" Text="Run a lookup or open the IntuneAssignments CSV from a saved run."/>
   </StackPanel>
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

function Wait-SelfTestView {
    # The offline self-test does not run a window dispatcher loop.
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while ($script:State.ViewJob) {
        if ($clock.Elapsed.TotalSeconds -gt 60) { throw 'Self-test timed out while preparing a report.' }
        [Threading.Thread]::Sleep(10)
        Complete-ReportViewLoad
    }
}

function Test-ReportExport {
    # The in-memory checks also run in dry-run mode.
    $table = [Data.DataTable]::new()
    [void]$table.Columns.Add('Name',[string])
    [void]$table.Columns.Add('Details',[string])
    [void]$table.Columns.Add('__ExplorerRow',[int])
    [void]$table.Rows.Add([object[]]@('Beta','second',0))
    [void]$table.Rows.Add([object[]]@('Alpha',"quote `" and comma,`r`nnext",1))
    $plan = @{ Format='Csv'; Table=$table; Columns=@('Details','Name'); Sort='Name ASC'; Files=@(); OriginalWriteTime=$null }
    $memory = [IO.MemoryStream]::new()
    try {
        Write-ExportContent $plan $memory
        $text = [Text.Encoding]::UTF8.GetString($memory.ToArray()).TrimStart([char]0xFEFF)
        $expected = @('"Details","Name"','"quote "" and comma,','next","Alpha"','"second","Beta"','') -join [Environment]::NewLine
        if ($text -cne $expected) { throw 'Self-test failed: CSV columns, sort order, or escaping.' }
    } finally { $memory.Dispose() }

    $sample = New-Run 'Device' 'Example' '20261130_094200' ''
    $sample.Files['Assignments']='Assignments.csv'
    $sample.Files['Endpoint status']='Endpoints.csv'
    $sample.Html='Report.html'
    if ((@(Get-RunExportFiles $sample) -join '|') -ne 'Assignments.csv|Endpoints.csv|Report.html') {
        throw 'Self-test failed: run file list.'
    }
    if ($DryRun) { return }

    $dir = [IO.Path]::Combine([IO.Path]::GetTempPath(),('IntuneExportTest_' + [guid]::NewGuid().ToString('N')))
    Assert-SafeWritePath $dir
    [void][IO.Directory]::CreateDirectory($dir)
    $csv = [IO.Path]::Combine($dir,'Example.csv')
    $zip = [IO.Path]::Combine($dir,'Run.zip')
    try {
        $plan.Path = $csv
        [void](Save-ReportExport $plan)
        $collision = $false
        try { [void](Save-ReportExport $plan) } catch { $collision = $true }
        if (-not $collision -or [IO.File]::ReadAllText($csv) -cne $expected) { throw 'Self-test failed: CSV write or collision handling.' }
        $plan = @{ Format='Zip'; Files=@($csv); Path=$zip; OriginalWriteTime=$null }
        [void](Save-ReportExport $plan)
        $inputStream = [IO.File]::OpenRead($zip)
        try {
            $archive = [IO.Compression.ZipArchive]::new($inputStream,[IO.Compression.ZipArchiveMode]::Read,$true)
            try {
                $entry = $archive.GetEntry('Example.csv')
                if ($archive.Entries.Count -ne 1 -or -not $entry) { throw 'Self-test failed: ZIP entry name.' }
                $reader = [IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8,$true)
                try {
                    if ($reader.ReadToEnd() -cne $expected) { throw 'Self-test failed: ZIP file contents.' }
                } finally { $reader.Dispose() }
            } finally { $archive.Dispose() }
        } finally { $inputStream.Dispose() }
    } finally {
        foreach ($file in @($csv,$zip)) {
            Assert-SafeWritePath $file
            if ([IO.File]::Exists($file)) { [IO.File]::Delete($file) }
        }
        Assert-SafeWritePath $dir
        [IO.Directory]::Delete($dir,$false)
    }
}

function Invoke-ExplorerSelfTest {
    Test-ReportExport
    if (($script:UI.Kind.Items -join ',') -ne 'User,Group,Device' -or $script:UI.Kind.SelectedItem -ne 'User') {
        throw 'Self-test failed: unexpected lookup types or initial selection.'
    }
    $channel = [hashtable]::Synchronized(@{ Current = [pscustomobject]@{ Percent = 0; Caption = '' } })
    # Exercise the actual worker pipeline with an offline collector. Use this
    # existing file as a stand-in for an export to avoid writing test data.
    $testWorker = [PowerShell]::Create()
    try {
        $fixture = {
            param($WorkerBody,$MilestoneBody,$SharedChannel,$ExistingFile)
            function Install-ExplorerDependency { param($Name) }
            function Test-ReportCollector {
                param($ObjectType,$SearchValue,$ExportFolder,[switch]$SkipGridView,[switch]$PassThru)
                Write-Host 'Object selection'
                if ($SharedChannel.Current.Percent -ne 12) { throw 'Self-test failed: connection milestone did not reach the UI channel.' }
                Write-Host '[2/4] Processing Mobile App: 0 resource(s)...'
                if ($SharedChannel.Current.Percent -ne 40) { throw 'Self-test failed: live type count did not reach the UI channel.' }
                Write-Warning 'Sample partial collection.'
                [pscustomobject]@{ AssignmentExport = $ExistingFile }
            }
            Set-Item Function:\Update-CollectorMilestone ([scriptblock]::Create($MilestoneBody))
            & ([scriptblock]::Create($WorkerBody)) 'Test-ReportCollector' 'Device' 'Demo' '' $SharedChannel
        }
        $definition = (Get-Command Update-CollectorMilestone -CommandType Function).Definition
        [void]$testWorker.AddScript($fixture.ToString()).AddArgument($script:Collect.ToString()).AddArgument($definition).AddArgument($channel).AddArgument($PSCommandPath)
        $testOutput = @($testWorker.Invoke())
        if ($testWorker.HadErrors -or $testOutput.Count -ne 1 -or [string]$testOutput[0] -ne $PSCommandPath -or $testWorker.Streams.Warning.Count -ne 1 -or $channel.Current.Percent -ne 87) {
            throw 'Self-test failed: the report worker failed to deliver progress, preserve warnings, or return the export.'
        }
    } finally { $testWorker.Dispose() }
    $channel.Current = [pscustomobject]@{ Percent = 0; Caption = '' }
    Update-CollectorMilestone $channel '[2/4] Processing Mobile App: 0 resource(s)...'
    if ($channel.Current.Percent -ne 40 -or $channel.Current.Caption -notlike '*2 of 4*') { throw 'Self-test failed: resource-type progress.' }
    Update-CollectorMilestone $channel 'Object selection'
    Update-CollectorMilestone $channel '[9/4] Processing Mobile App: 4 resource(s)...'
    if ($channel.Current.Percent -ne 40) { throw 'Self-test failed: stale or invalid progress.' }
    Update-CollectorMilestone $channel 'Results'
    Show-LookupProgress $channel.Current.Percent $channel.Current.Caption
    if ($script:UI.ReportProgress.Value -ne 75 -or $script:UI.ProgressPercent.Text -ne '75%') { throw 'Self-test failed: progress display.' }
    Show-LookupProgress 75 'Report stopped' -Failed
    if ($script:UI.ReportProgress.Value -eq 100 -or $script:UI.ReportProgress.Foreground -ne [Windows.Media.Brushes]::Firebrick) { throw 'Self-test failed: failed report progress.' }
    Show-LookupProgress 0 'Preparing a new report'
    if ($script:UI.ReportProgress.Value -ne 0 -or $script:UI.ReportProgress.Foreground -ne [Windows.Media.Brushes]::Teal) { throw 'Self-test failed: progress reset.' }
    $current = New-DemoRun
    $previous = New-DemoRun -Baseline
    Show-Run $current
    Wait-SelfTestView
    $firstTable = $script:State.Table
    Select-View 'Endpoint status'
    Select-View 'Assignments'
    if (-not [object]::ReferenceEquals($firstTable,$script:State.Table)) { throw 'Self-test failed: revisiting assignments rebuilt the grid.' }
    Wait-SelfTestView
    if ($script:State.ReportName -ne 'Assignments') { throw 'Self-test failed: a stale load replaced the selected report.' }
    Select-View 'Endpoint status'
    if ($script:State.ViewJob -or $script:State.Table.Rows.Count -ne 2) { throw 'Self-test failed: cached endpoint report.' }
    Select-View 'Assignments'
    # Force WPF layout and binding even though no desktop window is opened.
    $script:Window.Measure([Windows.Size]::new(1280,780))
    $script:Window.Arrange([Windows.Rect]::new(0,0,1280,780))
    $script:Window.UpdateLayout()
    if ($script:UI.Grid.Items.Count -ne 3) { throw 'Self-test failed: the assignment grid did not load.' }
    Show-Comparison $previous
    Wait-SelfTestView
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
    Wait-SelfTestView
    if ($script:State.Table.Rows.Count -ne 1 -or (Get-PickedRow).ResourceId -ne 'demo-office') { throw 'Self-test failed: filtered selection resolved to the wrong assignment.' }
    $script:UI.Filter.Text='demo-office'
    Show-Grid
    Wait-SelfTestView
    if ($script:State.Table.Rows.Count -ne 1 -or (Get-PickedRow).ResourceName -ne 'Microsoft 365 Apps') { throw 'Self-test failed: search omitted a hidden column.' }
    if ($DryRun -and ($script:UI.Start.IsEnabled -or $script:UI.Copy.IsEnabled -or $script:UI.Export.IsEnabled)) { throw 'Self-test failed: dry-run protections are inactive.' }
    $script:UI.Filter.Clear()
    Show-Grid
    if ($script:State.ViewJob -or -not [object]::ReferenceEquals($firstTable,$script:State.Table)) { throw 'Self-test failed: clearing the filter did not reuse the full grid.' }
    $current.HtmlSections['HTML | Sample']='<table><thead><tr><th>Example</th></tr></thead><tbody><tr><td>A &amp; B</td></tr></tbody></table>'
    Select-View 'HTML | Sample'
    Wait-SelfTestView
    if ((Get-PickedRow).Example -ne 'A & B') { throw 'Self-test failed: background HTML section loading.' }
    Select-View 'Assignments'
    $script:UI.Filter.Text='old run search'
    Show-Grid
    Show-Run $previous
    Wait-SelfTestView
    if ([object]::ReferenceEquals($firstTable,$script:State.Table) -or $script:State.VisibleSource[-1].ResourceId -ne 'demo-legacy') { throw 'Self-test failed: a different run reused stale data.' }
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
    $script:UI.Filter.Clear()
    Show-Grid
}

try {
    if ($env:OS -ne 'Windows_NT' -or $PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -ne 1 -or [Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        $script:ExitCode=2
        throw 'Start this launcher with Windows PowerShell 5.1 powershell.exe -STA -File.'
    }
    Initialize-Log
    Write-Log INFO 'Starting Intune Assignment Explorer 1.0.5.'
    foreach ($command in @('Add-Type','Import-Csv','Get-Command','Where-Object','ForEach-Object','Sort-Object','Get-Module','Import-Module','Out-Null')) {
        if (-not (Get-Command $command -ErrorAction SilentlyContinue)) { throw "Required Windows PowerShell command unavailable: $command." }
    }
    foreach ($dependency in @('WindowsBase','PresentationCore','PresentationFramework','System.Data','System.IO.Compression')) {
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
    foreach ($name in @('Open','Export','Start','Kind','Search','Status','ProgressArea','ProgressCaption','ProgressPercent','ReportProgress','Views','Title','Stamp','Context','Compare','Paths','Copy','Apply','Filter','Heading','Grid','Details','Count')) {
        $script:UI[$name]=$script:Window.FindName($name)
        if ($null -eq $script:UI[$name]) { throw "Window control unavailable: $name." }
    }
    foreach ($kind in @('User','Group','Device')) { [void]$script:UI.Kind.Items.Add($kind) }
    $script:UI.Kind.SelectedIndex=0
    $script:UI.Start.IsEnabled=-not $DryRun
    $script:ViewTimer=[Windows.Threading.DispatcherTimer]::new()
    $script:ViewTimer.Interval=[timespan]::FromMilliseconds(60)
    $script:ViewTimer.Add_Tick({Invoke-UiAction {Complete-ReportViewLoad}})
    $script:ExportTimer=[Windows.Threading.DispatcherTimer]::new()
    $script:ExportTimer.Interval=[timespan]::FromMilliseconds(200)
    $script:ExportTimer.Add_Tick({Invoke-UiAction {Complete-ManualExport}})
    $menu = [Windows.Controls.ContextMenu]::new()
    $csvItem = [Windows.Controls.MenuItem]::new()
    $csvItem.Header = 'Current view as CSV...'
    $csvItem.Add_Click({Invoke-UiAction {Start-ManualExport 'Csv'}})
    $zipItem = [Windows.Controls.MenuItem]::new()
    $zipItem.Header = 'All original run files as ZIP...'
    $zipItem.Add_Click({Invoke-UiAction {Start-ManualExport 'Zip'}})
    [void]$menu.Items.Add($csvItem)
    [void]$menu.Items.Add($zipItem)
    $menu.Add_Opened({
        $csvItem.IsEnabled = $null -ne $script:State.Table -and $script:State.Table.Columns.Count -gt 1
        $zipItem.IsEnabled = $script:State.Run -and $script:State.Run.Files.Count -gt 0
    })
    $script:UI.Export.ContextMenu = $menu
    $script:UI.Export.Add_Click({
        $script:UI.Export.ContextMenu.PlacementTarget = $script:UI.Export
        $script:UI.Export.ContextMenu.Placement = 'Bottom'
        $script:UI.Export.ContextMenu.IsOpen = $true
    })
    $script:Timer=[Windows.Threading.DispatcherTimer]::new()
    $script:Timer.Interval=[timespan]::FromMilliseconds(400)
    $script:Timer.Add_Tick({Invoke-UiAction {Complete-Lookup}})
    $script:UI.Open.Add_Click({Invoke-UiAction {
        $path=Choose-Csv 'Open the assignment export for the current run'
        if ($path) {
            Show-Run (Read-Run $path)
            $script:UI.ProgressArea.Visibility='Collapsed'
            $script:UI.Status.Text='Opened '+$path
        }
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
            [void]$script:State.ViewCache.Remove('Assignment paths')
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
        if ($script:State.ExportJob) {
            $eventArgs.Cancel=$true
            $script:UI.Status.Text='Saving the export. You can close the window when the file has been written.'
        } elseif ($script:State.Busy) {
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
        $script:UI.Status.Text='Dry run. Offline viewing and comparison are available. Live collection, export writes, and clipboard writes are disabled.'
        Write-Log INFO 'Dry run enabled.'
    }
    if ($SelfTest) {
        foreach ($command in @('Set-Item','Write-Host','Write-Warning')) {
            if (-not (Get-Command $command -ErrorAction SilentlyContinue)) { throw "Required self-test command unavailable: $command." }
        }
        Invoke-ExplorerSelfTest
        [Console]::WriteLine('PASS: offline UI, report exports, cached and asynchronous navigation, report progress, comparison, assignment paths, summary, and expected errors.')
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
    if ($script:ExportTimer) { $script:ExportTimer.Stop() }
    if ($script:State.ExportJob) { $script:State.ExportJob.Pipeline.Dispose() }
    if ($script:ViewTimer) { $script:ViewTimer.Stop() }
    if ($script:State.ViewJob) {
        # Cancel only our own outstanding offline read when closing the window.
        try { $script:State.ViewJob.Pipeline.Stop() } finally { $script:State.ViewJob.Pipeline.Dispose() }
    }
    if ($script:State.ViewSpace) { $script:State.ViewSpace.Dispose() }
    if ($script:Timer) { $script:Timer.Stop() }
    if ($script:State.Worker -and -not $script:State.Busy) { Close-Worker }
    if ($script:LogWriter) { $script:LogWriter.Dispose() }
}
exit $script:ExitCode
