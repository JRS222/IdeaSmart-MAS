<#
================================================================================
 Parts Management System - v2 (optimized rewrite of UI-Script.ps1)
================================================================================
 Same workflows and file formats as the original (everything that worked is
 preserved), rebuilt for PowerShell 5.1 with:

  • DOM-based HTML parsing (HTMLFile COM) instead of fragile string splits
  • an in-memory search index (instant searches over the whole parts room
    and every installed book)
  • cached data layer (one load per file, batched saves)
  • one consolidated timer engine + tick loop for jobs / PM tasks / breaks
  • undo stack (Ctrl+Z) for deleted jobs, breaks, books and same-day sites
  • a new "Today" dashboard tab with quick actions
  • remembered tab / date state, runtime theme switching
  • far less repeated code: shared button/table/dialog builders

 Usage:  powershell -ExecutionPolicy Bypass -File .\UI-Script-v2.ps1
 Switches for testing only:
         -BuildOnly   build the whole UI then exit (no window)
         -SelfTest    run headless data/parser tests against the PartsMgmt
                      folder, then exit
================================================================================
#>
param(
    [switch]$BuildOnly,
    [switch]$SelfTest,
    [switch]$NoGui
)
Set-StrictMode -Off
$ErrorActionPreference = 'Continue'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)

# script root - robust across -File, dot-source, ISE, and right-click launches
$script:Root = ''
if ($MyInvocation.MyCommand.Path) { $script:Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $script:Root -and $PSScriptRoot) { $script:Root = $PSScriptRoot }
if (-not $script:Root) { $script:Root = (Get-Location).Path }
$script:Root = [System.IO.Path]::GetFullPath($script:Root)
$script:testMode = ($BuildOnly -or $SelfTest -or $NoGui)
# config discovery mirrors the original app's convention:
#   1. <script dir>\PartsMgmt\Config.json  (original layout)
#   2. <script dir>\Config.json            (config sitting next to the script)
$script:configPath = Join-Path $script:Root 'PartsMgmt\Config.json'
if (-not (Test-Path -LiteralPath $script:configPath)) {
    $sideBySide = Join-Path $script:Root 'Config.json'
    if (Test-Path -LiteralPath $sideBySide) { $script:configPath = $sideBySide }
}
$script:configPath = [System.IO.Path]::GetFullPath($script:configPath)
$script:config = $null
$script:state = @{}          # caches: jobs, breaks, rows, search index...

# ==============================================================================
# Utilities
# ==============================================================================
$script:logPath = Join-Path $script:Root 'UI.log'
function Write-Log([string]$Message) {
    $line = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $Message
    try { Add-Content -LiteralPath $script:logPath -Value $line -Encoding UTF8 } catch {}
    [System.Diagnostics.Debug]::WriteLine($line)
}

function Test-WildcardMatch {
    # *-wildcard match (case-insensitive); $Pattern like '123*456'
    param([string]$Value, [string]$Pattern)
    if ([string]::IsNullOrEmpty($Pattern)) { return $true }
    $re = ('^' + [regex]::Escape($Pattern).Replace('\*', '.*') + '$')
    return [regex]::IsMatch([string]$Value, $re, 'IgnoreCase')
}

# regex cache (Compiled where useful)
$script:regexCache = @{}
function Get-Regex([string]$Pattern, [string]$Options = 'IgnoreCase') {
    $key = "$Options|$Pattern"
    if (-not $script:regexCache.ContainsKey($key)) {
        $script:regexCache[$key] = New-Object regex $Pattern, $Options
    }
    return $script:regexCache[$key]
}
function Get-RegexMatch([string]$Text, [string]$Pattern, [int]$Group = 1) {
    $m = (Get-Regex $Pattern).Match([string]$Text)
    if ($m.Success) {
        if ($Group -gt 0 -and $m.Groups.Count -gt $Group) { return $m.Groups[$Group].Value }
        return $m.Value
    }
    return ''
}

# HTML DOM (fast native parser - replaces the old string splitting)
function New-HtmlDocument([string]$Html) {
    $doc = New-Object -ComObject 'HTMLFile'
    try { $doc.IHTMLDocument2_write($Html) } catch { $doc.write($Html) }
    return $doc
}
function Get-DomCells($row, [string]$Tag = 'td') {
    # returns array of cell text (collapsed) for one <tr> COM element
    $cells = $row.getElementsByTagName($Tag)
    $out = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $cells.length; $i++) {
        $out.Add((($cells.item($i).innerText -replace '\s+', ' ') -replace '&nbsp;', ' ').Trim())
    }
    return $out.ToArray()
}

# fast file IO (helpers tolerate blank paths AND directory paths gracefully)
function Read-TextFileUtf8([string]$Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    return [System.IO.File]::ReadAllText($Path)
}
function Write-TextFileUtf8([string]$Path, [string]$Content) {
    if (-not $Path) { Write-Log 'Write-TextFileUtf8: blank path ignored'; return }
    [System.IO.File]::WriteAllText($Path, $Content, (New-Object System.Text.UTF8Encoding($false)))
}
function Read-CsvRows([string]$Path) {
    # returns array of PSCustomObject (faster + filterable than Import-Csv)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return (New-Object System.Collections.Generic.List[object]).ToArray() }
    $list = New-Object System.Collections.Generic.List[object]
    $rows = Import-Csv -LiteralPath $Path
    foreach ($r in $rows) { $list.Add($r) }
    return $list.ToArray()
}
function Write-CsvRows([string]$Path, $rows) {
    if (-not $Path) { Write-Log 'Write-CsvRows: blank path ignored'; return }
    if ($rows.Count -eq 0) { Write-TextFileUtf8 $Path ''; return }
    ($rows | ConvertTo-Csv -NoTypeInformation) -join "`r`n" | Set-Content -LiteralPath $Path -Encoding UTF8
}
function Read-JsonFile([string]$Path, $default) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        if ($Path -and (Test-Path -LiteralPath $Path)) { Write-Log ("Read-JsonFile: path is a directory, not a file: " + $Path) }
        return $default
    }
    try { return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $default }
}
function Write-JsonFile([string]$Path, $obj) {
    if (-not $Path) { Write-Log 'Write-JsonFile: blank path ignored'; return }
    ($obj | ConvertTo-Json -Depth 12) | Set-Content -LiteralPath $Path -Encoding UTF8
}
function New-List { return (New-Object System.Collections.Generic.List[object]) }
# empty-safe property-name enumeration (StrictMode-safe)
function Get-PropertyNames($obj) {
    $out = New-Object System.Collections.Generic.List[string]
    if ($obj) {
        foreach ($p in $obj.PSObject.Properties) {
            if ($p.MemberType -eq 'NoteProperty') { $out.Add($p.Name) }
        }
    }
    return $out.ToArray()
}

# clipboard (paste-HTML flows)
function Get-ClipboardText {
    Add-Type -AssemblyName System.Windows.Forms
    try { return [System.Windows.Forms.Clipboard]::GetText() } catch { return '' }
}

# HTTP - identical semantics to the original, one helper for GET/POST
function Invoke-PmHttpRequest {
    param(
        [Parameter(Mandatory)][string]$Url,
        [string]$Method = 'GET',
        [hashtable]$Form = $null,
        [int]$TimeoutSec = 60
    )
    try {
        $p = @{ Uri = $Url; UseBasicParsing = $true; TimeoutSec = $TimeoutSec; Method = $Method }
        if ($Form) { $p.Body = $Form; $p.ContentType = 'application/x-www-form-urlencoded' }
        $resp = Invoke-WebRequest @p
        Write-Log "HTTP $Method $Url -> $($resp.StatusCode) ($($resp.RawContentLength) bytes)"
        return $resp.Content
    } catch {
        Write-Log "HTTP $Method $Url FAILED: $($_.Exception.Message)"
        throw
    }
}
function Invoke-PmHttpGet([string]$Url, [int]$TimeoutSec = 60) {
    return Invoke-PmHttpRequest -Url $Url -Method GET -TimeoutSec $TimeoutSec
}
function Invoke-PmHttpPost([string]$Url, [hashtable]$Form, [int]$TimeoutSec = 60) {
    return Invoke-PmHttpRequest -Url $Url -Method POST -Form $Form -TimeoutSec $TimeoutSec
}

# XML helpers (eMARS ROWSET)
function Get-XmlRows([string]$Xml, [string]$RowTag = 'ROW') {
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($Xml)
    return @($doc.SelectNodes("//$RowTag"))
}
function Get-XmlField($node, [string[]]$Names, [int]$Index) {
    foreach ($n in $Names) {
        $el = $node.SelectSingleNode("./$n")
        if ($el) { return $el.InnerText.Trim() }
    }
    $kids = @($node.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
    if ($kids.Count -gt $Index) { return $kids[$Index].InnerText.Trim() }
    return ''
}
function Get-XmlFieldIdx($node, [int]$Index) {
    $kids = @($node.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
    if ($kids.Count -gt $Index) { return $kids[$Index].InnerText.Trim() }
    return ''
}

# formatting
function Format-Hours([double]$h) { return ('{0:F2}' -f $h) }
function Get-DateKey([object]$d) {
    try { return ([datetime]$d).ToString('yyyy-MM-dd') } catch { return '' }
}
function Get-TodayKey { return (Get-Date).ToString('yyyy-MM-dd') }
function New-Id { return ('id-{0:yyyyMMddHHmmss}-{1}' -f (Get-Date), (Get-Random -Maximum 1000000)) }
function Get-FiscalYear([string]$dateKey) {
    $d = [datetime]::ParseExact($dateKey, 'yyyy-MM-dd', $null)
    if ($d.Month -ge 10) { return ('FY{0}' -f ($d.Year + 1)) }
    return ('FY{0}' -f $d.Year)
}
function Convert-ToDateStamp([string]$text) {
    # raw eMARS/eCBM dates -> 'yyyy-MM-dd' (fallback: today)
    $t = ([string]$text).Trim()
    if (-not $t) { return (Get-TodayKey) }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($t, [ref]$d)) { return $d.ToString('yyyy-MM-dd') }
    if ($t -match '^(\d{4})(\d{2})(\d{2})$') { return ('{0}-{1}-{2}' -f $Matches[1], $Matches[2], $Matches[3]) }
    return (Get-TodayKey)
}
function Format-MachineId([string]$raw) {
    # canonical machine id; returns $null when invalid
    $t = $raw.Trim()
    if ($t -match '^([A-Za-z]+)[\s\-_]*0*(\d+)$') {
        return [pscustomobject]@{ Canonical = ('{0} {1}' -f $Matches[1].ToUpperInvariant(), [int]$Matches[2]); Acronym = $Matches[1].ToUpperInvariant(); Mno = [int]$Matches[2]; IsNamed = $true }
    }
    if ($t -match '^0*(\d+)$') {
        return [pscustomobject]@{ Canonical = ('MNO {0}' -f [int]$Matches[1]); Acronym = ''; Mno = [int]$Matches[1]; IsNamed = $false }
    }
    return $null
}

# undo stack (jobs/books/breaks/same-day deletes)
$script:undoStack = New-Object System.Collections.ArrayList
function Push-Undo([string]$Label, [scriptblock]$Restore) {
    [void]$script:undoStack.Add([pscustomobject]@{ Label = $Label; Restore = $Restore; At = (Get-Date) })
    if ($script:undoStack.Count -gt 30) { $script:undoStack.RemoveAt(0) }
    Update-UndoButton
}
function Invoke-Undo {
    if ($script:undoStack.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing to undo.', 'Undo', 'OK', 'Information'); return }
    $item = $script:undoStack[$script:undoStack.Count - 1]
    $script:undoStack.RemoveAt($script:undoStack.Count - 1)
    try {
        & $item.Restore
        Write-Log ("Undo: " + $item.Label)
        [System.Windows.Forms.MessageBox]::Show(('Undid: {0}' -f $item.Label), 'Undo', 'OK', 'Information')
        Invoke-RefreshUi
    } catch {
        Write-Log ("Undo failed: " + $_.Exception.Message)
    }
    Update-UndoButton
}
function Update-UndoButton {
    if ($script:undoBtn) {
        $script:undoBtn.Enabled = ($script:undoStack.Count -gt 0)
        $script:undoBtn.Text = ('Undo ({0})' -f $script:undoStack.Count)
    }
}

# ==============================================================================
# Config
# ==============================================================================
function New-DefaultConfigObject([string]$Root) {
    $dd = Join-Path $Root 'Dropdown CSVs'
    return [ordered]@{
        RootDirectory         = $Root
        ScriptsDirectory      = $script:Root
        DropdownCsvsDirectory = $dd
        PartsRoomDirectory    = (Join-Path $Root 'Parts Room')
        PartsBooksDirectory   = (Join-Path $Root 'Parts Books')
        Books                 = @{}
        SameDayPartsRooms     = @()
        UiTheme               = 'Default'
        Ui                    = [ordered]@{ LastTab = 'Dashboard'; LastSubTab = 'joblog'; JobLogDate = (Get-TodayKey); PmDate = (Get-TodayKey); WsDate = (Get-TodayKey) }
        WorkTracking          = [ordered]@{
            JobsFile                   = 'Work Tracking/Jobs.json'
            BreaksFile                 = 'Work Tracking/Breaks.json'
            StandingWorkOrdersFile     = 'Work Tracking/StandingWorkOrders.json'
            HistorianFile              = 'Work Tracking/Historian.jsonl'
            WeeklyWorksheetsDirectory  = 'Work Tracking/Weekly Worksheets'
            PmChecklistsDirectory      = 'Work Tracking/PM Checklists'
            ReportsDirectory           = 'Work Tracking/Reports'
            eDacUrl                    = ''
            EmarsOrigin                = 'http://emarssu3.eng.usps.gov'
            EmarsUser                  = ''
            SupervisorEmail           = 'default@example.com'
            EmarsSite                  = ''
            EmarsSubsite               = '01'
            EmarsFacId                 = ''
            ReactiveToWorkOrderMinutes = 15
            TechnicianName             = ''
            WorkBudget                 = [ordered]@{
                DayLengthHours        = 8.5
                LunchMinutes          = 30
                WashupMinutes         = 15
                StartupMinutes        = 15
                PaidBreaksMinutes     = @(15, 15)
                EndOfDayWashupMinutes = 15
                PaperworkMinutes      = 15
                WorkTargetHours       = 6.5
            }
        }
    }
}

function Initialize-Config {
    $config = Read-JsonFile $script:configPath $null
    if (-not $config) {
        if ($script:testMode) {
            # tests: in-memory defaults, never write a config file
            $script:configPath = Join-Path $env:TEMP 'pm_v2_test_config.json'
            $config = New-DefaultConfigObject $script:Root
        } else {
            # first run: create a default config the way the original app did
            $rootDir = Join-Path $script:Root 'PartsMgmt'
            if (-not (Test-Path -LiteralPath $rootDir)) {
                try {
                    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
                    $dlg.Description = 'Select your PartsMgmt data folder (or Cancel to use the default location):'
                    if ($dlg.ShowDialog() -eq 'OK') { $rootDir = $dlg.SelectedPath }
                    $dlg.Dispose()
                } catch {}
            }
            $config = New-DefaultConfigObject $rootDir
            $script:configPath = Join-Path $script:Root 'PartsMgmt\Config.json'
            $cfgDir = Split-Path -Parent $script:configPath
            if (-not (Test-Path -LiteralPath $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
            Write-JsonFile $script:configPath $config
            Write-Log ('Wrote a new config at {0} (root: {1})' -f $script:configPath, $rootDir)
        }
    }
    $defaults = New-DefaultConfigObject $config.RootDirectory
    # backfill missing keys
    foreach ($p in Get-PropertyNames $defaults) {
        if (-not (Get-PropertyNames $config -contains $p)) {
            $config | Add-Member -NotePropertyName $p -NotePropertyValue $defaults.$p
        }
    }
    foreach ($p in Get-PropertyNames $defaults.WorkTracking) {
        if (-not (Get-PropertyNames $config.WorkTracking -contains $p)) {
            $config.WorkTracking | Add-Member -NotePropertyName $p -NotePropertyValue $defaults.WorkTracking.$p
        }
    }
    if (-not $config.WorkTracking.WorkBudget) { $config.WorkTracking.WorkBudget = $defaults.WorkTracking.WorkBudget }
    foreach ($p in Get-PropertyNames $defaults.WorkTracking.WorkBudget) {
        if (-not (Get-PropertyNames $config.WorkTracking.WorkBudget -contains $p)) {
            $config.WorkTracking.WorkBudget | Add-Member -NotePropertyName $p -NotePropertyValue $defaults.WorkTracking.WorkBudget.$p
        }
    }
    if (-not $config.Ui) { $config | Add-Member -NotePropertyName 'Ui' -NotePropertyValue $defaults.Ui }
    # if the data root no longer exists, let the user re-point it
    if (-not (Test-Path -LiteralPath "$($config.RootDirectory)") -and -not $script:testMode) {
        try {
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = ('The data root no longer exists: {0} Select your PartsMgmt folder:' -f $config.RootDirectory)
            if ($dlg.ShowDialog() -eq 'OK') {
                $config.RootDirectory = $dlg.SelectedPath
                $config.PartsRoomDirectory = (Join-Path $config.RootDirectory 'Parts Room')
                $config.PartsBooksDirectory = (Join-Path $config.RootDirectory 'Parts Books')
                $config.DropdownCsvsDirectory = (Join-Path $config.RootDirectory 'Dropdown CSVs')
                Write-JsonFile $script:configPath $config
                Write-Log ('Data root re-pointed to ' + $config.RootDirectory)
            }
            $dlg.Dispose()
        } catch {}
    }
    $script:config = $config
}
function Save-Config {
    Write-JsonFile $script:configPath $script:config
    Write-Log 'Config saved.'
}
function Get-CfgPath([string]$Relative) {
    $root = $script:config.RootDirectory
    if ($Relative -like "$root*" -or [System.IO.Path]::IsPathRooted($Relative)) { return $Relative }
    return (Join-Path $root $Relative)
}
function Save-UiState {
    $u = $script:config.Ui
    if ($script:mainTabControl) { $u.LastTab = $script:mainTabControl.SelectedTab.Text }
    if ($script:wtSubTab) { $u.LastSubTab = $script:wtSubTab.SelectedTab.Tag }
    if ($script:jobLogDatePicker) { $u.JobLogDate = $script:jobLogDatePicker.Value.ToString('yyyy-MM-dd') }
    if ($script:pmDatePicker) { $u.PmDate = $script:pmDatePicker.Value.ToString('yyyy-MM-dd') }
    if ($script:wsDatePicker) { $u.WsDate = $script:wsDatePicker.Value.ToString('yyyy-MM-dd') }
    Save-Config
}

# ==============================================================================
# Data layer - jobs
# ==============================================================================
function Get-JobsPath { return (Get-CfgPath $script:config.WorkTracking.JobsFile) }
function Get-BreaksPath { return (Get-CfgPath $script:config.WorkTracking.BreaksFile) }
function Get-HistorianPath { return (Get-CfgPath $script:config.WorkTracking.HistorianFile) }
function Get-StandingWosPath { return (Get-CfgPath $script:config.WorkTracking.StandingWorkOrdersFile) }
function Get-WsDir { return (Get-CfgPath $script:config.WorkTracking.WeeklyWorksheetsDirectory) }
function Get-PmDir { return (Get-CfgPath $script:config.WorkTracking.PmChecklistsDirectory) }
function Get-ReportsDir { return (Get-CfgPath $script:config.WorkTracking.ReportsDirectory) }

function Get-Jobs {
    if (-not $script:state.ContainsKey('jobs')) {
        $script:state.jobs = Read-JsonFile (Get-JobsPath) @()
        if (-not $script:state.jobs) { $script:state.jobs = @() }
    }
    return $script:state.jobs
}
function Save-Jobs {
    if ($script:state.ContainsKey('jobs')) { Write-JsonFile (Get-JobsPath) $script:state.jobs }
}
function Get-Breaks {
    if (-not $script:state.ContainsKey('breaks')) {
        $script:state.breaks = Read-JsonFile (Get-BreaksPath) @()
        if (-not $script:state.breaks) { $script:state.breaks = @() }
    }
    return $script:state.breaks
}
function Save-Breaks {
    if ($script:state.ContainsKey('breaks')) { Write-JsonFile (Get-BreaksPath) $script:state.breaks }
}
function Get-StandingWos {
    if (-not $script:state.ContainsKey('standingWos')) {
        $script:state.standingWos = Read-JsonFile (Get-StandingWosPath) @{}
        if (-not $script:state.standingWos) { $script:state.standingWos = @{} }
    }
    return $script:state.standingWos
}
function Save-StandingWos {
    if ($script:state.ContainsKey('standingWos')) { Write-JsonFile (Get-StandingWosPath) $script:state.standingWos }
}
function New-JobObject([string]$Kind) {
    return [pscustomobject]@{
        id = (New-Id); kind = $Kind; machineId = ''; startTime = ''; endTime = ''
        hoursOverride = $null; description = ''; workOrderNo = ''; parts = @()
        createdAt = (Get-Date).ToString('o')
        sentToHistorian = $false; sentAt = $null; historianEventId = $null
        timerState = 'idle'; timerStartedAt = $null; timerPausedAt = $null
        timerPausedTotalSeconds = 0; timerEndedAt = $null; timerComputedHours = $null
    }
}
function Get-JobTimerState($job) {
    if (-not $job -or -not $job.timerState) { return 'idle' }
    return $job.timerState
}
function Get-JobTimerElapsedSeconds($job) {
    $state = Get-JobTimerState $job
    if ($state -notin @('running', 'paused', 'finished')) { return 0 }
    $started = [datetime]$job.timerStartedAt
    $paused = [double]$job.timerPausedTotalSeconds
    if ($state -eq 'running') { return [Math]::Max(0, [int](((Get-Date) - $started).TotalSeconds - $paused)) }
    if ($state -eq 'paused') {
        $pa = [datetime]$job.timerPausedAt
        return [Math]::Max(0, [int](($pa - $started).TotalSeconds - $paused))
    }
    $ended = [datetime]$job.timerEndedAt
    return [Math]::Max(0, [int](($ended - $started).TotalSeconds - $paused))
}
function Get-JobHours($job) {
    if (-not $job) { return $null }
    if ($job.hoursOverride -ne $null -and "$($job.hoursOverride)" -ne '') { return [double]$job.hoursOverride }
    if ($job.timerComputedHours -ne $null -and "$($job.timerComputedHours)" -ne '') { return [double]$job.timerComputedHours }
    if (-not $job.startTime -or -not $job.endTime) { return $null }
    $s = [datetime]::ParseExact($job.startTime, 'HH:mm', $null)
    $e = [datetime]::ParseExact($job.endTime, 'HH:mm', $null)
    if ($e -lt $s) { $e = $e.AddDays(1) }
    return [Math]::Round(($e - $s).TotalHours, 2)
}
function Test-JobFields($job) {
    $errs = New-Object System.Collections.Generic.List[string]
    if (-not (Format-MachineId $job.machineId)) { $errs.Add("Machine ID must look like 'DBCS 49'.") }
    $timerActive = (Get-JobTimerState $job) -in @('running', 'paused')
    if (-not $job.startTime) { $errs.Add('Start time is required.') }
    if (-not $timerActive -and -not $job.endTime) { $errs.Add('End time is required.') }
    $h = Get-JobHours $job
    if ($h -ne $null -and $h -le 0) { $errs.Add('End time must be after start time.') }
    $needsDetail = ($h -ne $null -and $h -gt 0.5) -or (@($job.parts).Count -gt 0)
    if ($needsDetail) {
        if (-not "$($job.description)".Trim()) { $errs.Add('Description required (>30 min or parts used).') }
        if (-not "$($job.workOrderNo)".Trim()) { $errs.Add('Work order # required (>30 min or parts used).') }
    }
    return $errs.ToArray()
}
function Get-JobById([string]$id) {
    foreach ($j in @(Get-Jobs)) { if ($j.id -eq $id) { return $j } }
    return $null
}
# --- job timer actions (one engine, also used by PM/breaks) ---
function Start-JobTimer($job) {
    $job.timerState = 'running'
    $job.timerStartedAt = (Get-Date).ToString('o')
    $job.timerPausedAt = $null
    $job.timerPausedTotalSeconds = 0
    $job.timerEndedAt = $null
    $job.timerComputedHours = $null
    $job.startTime = (Get-Date).ToString('HH:mm')
    $job.endTime = $null
    Save-Jobs
}
function Pause-JobTimer($job) {
    if ((Get-JobTimerState $job) -ne 'running') { return }
    $job.timerPausedAt = (Get-Date).ToString('o')
    $job.timerState = 'paused'
    Save-Jobs
}
function Resume-JobTimer($job) {
    if ((Get-JobTimerState $job) -ne 'paused') { return }
    $pausedAt = [datetime]$job.timerPausedAt
    $job.timerPausedTotalSeconds = [int]$job.timerPausedTotalSeconds + [int](((Get-Date) - $pausedAt).TotalSeconds)
    $job.timerPausedAt = $null
    $job.timerState = 'running'
    Save-Jobs
}
function Finish-JobTimer($job) {
    if ((Get-JobTimerState $job) -notin @('running', 'paused')) { return }
    $paused = [int]$job.timerPausedTotalSeconds
    if ((Get-JobTimerState $job) -eq 'paused' -and $job.timerPausedAt) {
        $paused += [int](((Get-Date) - [datetime]$job.timerPausedAt).TotalSeconds)
    }
    $sec = [Math]::Max(0, [int](((Get-Date) - [datetime]$job.timerStartedAt).TotalSeconds - $paused))
    $job.timerPausedTotalSeconds = $paused
    $job.timerEndedAt = (Get-Date).ToString('o')
    $job.timerComputedHours = [Math]::Round($sec / 3600.0, 2)
    $job.timerState = 'finished'
    $job.endTime = (Get-Date).ToString('HH:mm')
    Save-Jobs
}
function Reset-JobTimer($job) {
    $job.timerState = 'idle'
    $job.timerStartedAt = $null; $job.timerPausedAt = $null; $job.timerEndedAt = $null
    $job.timerComputedHours = $null; $job.timerPausedTotalSeconds = 0
    $job.startTime = ''; $job.endTime = ''
    Save-Jobs
}

# ==============================================================================
# Data layer - breaks
# ==============================================================================
function Get-TodaysBreaks {
    $today = Get-TodayKey
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($b in @(Get-Breaks)) { if ($b.date -eq $today) { $out.Add($b) } }
    return $out.ToArray()
}
function Get-ConfiguredBreakSchedule {
    $wb = $script:config.WorkTracking.WorkBudget
    $out = New-Object System.Collections.Generic.List[object]
    $v = { param($x) if ([double]$x -gt 0) { [double]$x } else { 0 } }
    if (& $v $wb.StartupMinutes -gt 0) { $out.Add([pscustomobject]@{ Type = 'Startup'; Minutes = (& $v $wb.StartupMinutes) }) }
    if (@($wb.PaidBreaksMinutes).Count -ge 1 -and (& $v $wb.PaidBreaksMinutes[0]) -gt 0) { $out.Add([pscustomobject]@{ Type = 'Paid Break 1'; Minutes = (& $v $wb.PaidBreaksMinutes[0]) }) }
    if (& $v $wb.LunchMinutes -gt 0) { $out.Add([pscustomobject]@{ Type = 'Lunch'; Minutes = (& $v $wb.LunchMinutes) }) }
    if (& $v $wb.WashupMinutes -gt 0) { $out.Add([pscustomobject]@{ Type = 'Wash-up (lunch)'; Minutes = (& $v $wb.WashupMinutes) }) }
    if (@($wb.PaidBreaksMinutes).Count -ge 2 -and (& $v $wb.PaidBreaksMinutes[1]) -gt 0) { $out.Add([pscustomobject]@{ Type = 'Paid Break 2'; Minutes = (& $v $wb.PaidBreaksMinutes[1]) }) }
    if (& $v $wb.EndOfDayWashupMinutes -gt 0) { $out.Add([pscustomobject]@{ Type = 'Wash-up (end)'; Minutes = (& $v $wb.EndOfDayWashupMinutes) }) }
    if (& $v $wb.PaperworkMinutes -gt 0) { $out.Add([pscustomobject]@{ Type = 'Paperwork'; Minutes = (& $v $wb.PaperworkMinutes) }) }
    return $out.ToArray()
}
function Initialize-TodaysBreaks {
    $today = Get-TodayKey
    $existing = New-Object "System.Collections.Generic.Dictionary[string,bool]"
    foreach ($b in @(Get-Breaks)) { if ($b.date -eq $today -and $b.type) { $existing[$b.type] = $true } }
    $added = 0
    foreach ($s in Get-ConfiguredBreakSchedule) {
        if ($existing.ContainsKey($s.Type)) { continue }
        $list = [System.Collections.ArrayList]@(Get-Breaks)
        [void]$list.Add([pscustomobject]@{ id = (New-Id); date = $today; startTime = ''; durationMin = 0; type = $s.Type; notes = '' })
        $script:state.breaks = @($list)
        $added++
    }
    if ($added) { Save-Breaks }
}
function Get-MissedBreaks([string]$dateKey) {
    $schedule = Get-ConfiguredBreakSchedule
    if ($schedule.Count -eq 0) { return @() }
    $logged = New-Object "System.Collections.Generic.Dictionary[string,int]"
    foreach ($b in @(Get-Breaks)) {
        if ($b.date -ne $dateKey) { continue }
        $d = [int]$b.durationMin
        $logged[$b.type] = if ($b.startTime -and $d -le 0) { -1 } else { $d }
    }
    $missed = New-Object System.Collections.Generic.List[object]
    foreach ($s in $schedule) {
        if ($logged.ContainsKey($s.Type) -and $logged[$s.Type] -eq 0) {
            $missed.Add([pscustomobject]@{ Type = $s.Type; ScheduledMin = [int]$s.Minutes })
        }
    }
    return $missed.ToArray()
}
function Get-TodaysJobHours {
    $today = Get-TodayKey
    $total = 0.0
    foreach ($j in @(Get-Jobs)) {
        $d = ''
        try { $d = [datetime]::Parse($j.createdAt).ToString('yyyy-MM-dd') } catch { }
        if ($d -ne $today) { continue }
        $h = Get-JobHours $j
        if ($h -ne $null) { $total += $h }
    }
    return [Math]::Round($total, 2)
}

# ==============================================================================
# Data layer - historian
# ==============================================================================
function Get-HistorianEvents {
    if (-not $script:state.ContainsKey('historian')) {
        $events = New-Object System.Collections.Generic.List[object]
        $path = Get-HistorianPath
        if (Test-Path -LiteralPath $path) {
            foreach ($line in [System.IO.File]::ReadAllLines($path)) {
                if (-not $line.Trim()) { continue }
                try { $events.Add(($line | ConvertFrom-Json)) } catch {}
            }
        }
        $script:state.historian = $events
    }
    return $script:state.historian.ToArray()
}
function Add-HistorianEvent {
    param([hashtable]$Event, [string]$IdempotentKey = '')
    if (-not $Event['id']) { $Event['id'] = (New-Id) }
    if (-not $Event['capturedAt']) { $Event['capturedAt'] = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') }
    if (-not $Event['capturedBy']) { $Event['capturedBy'] = "$($script:config.WorkTracking.TechnicianName)".Trim() }
    if (-not $script:state.ContainsKey('historian')) { [void](Get-HistorianEvents) }
    $events = $script:state.historian
    if ($IdempotentKey) {
        for ($i = $events.Count - 1; $i -ge 0; $i--) {
            $e = $events[$i]
            $key = ''
            if ($e.kind -eq 'pm.checklist' -and $e.payload) { $key = 'pm|{0}|{1}|{2}' -f $e.machineId, $e.payload.checklistNo, $e.payload.checklistDate }
            elseif ($e.kind -eq 'worksheet' -and $e.payload) { $key = 'ws|{0}' -f $e.payload.date }
            elseif ($e.kind -eq 'break.missed' -and $e.payload) { $key = 'bm|{0}' -f $e.payload.date }
            if ($key -and $key -eq $IdempotentKey) { $events.RemoveAt($i) }
        }
    }
    $events.Add(([pscustomobject]$Event))
    # append to file (batched at save points)
    try {
        $line = ($Event | ConvertTo-Json -Depth 10 -Compress)
        Add-Content -LiteralPath (Get-HistorianPath) -Value $line -Encoding UTF8
    } catch { Write-Log ("Historian append failed: " + $_.Exception.Message) }
    Write-Log ("Historian: +{0} ({1})" -f $Event.kind, $Event.summary)
    return $Event
}
function Send-JobToHistorian($job) {
    if (-not $job) { return $false }
    $errs = @(Test-JobFields $job)
    if ($errs.Count) { Write-Log ("Job {0} skipped: {1}" -f $job.id, ($errs -join '; ')); return $false }
    $h = Get-JobHours $job; if ($h -eq $null) { $h = 0 }
    $label = if ($job.kind -eq 'workorder') { 'Work order' } else { 'Reactive call' }
    $wo = if ($job.workOrderNo) { ' · WO ' + $job.workOrderNo } else { '' }
    $detail = New-Object System.Collections.Generic.List[string]
    $detail.Add(('Window: {0} → {1}  ({2} h)' -f $job.startTime, $job.endTime, (Format-Hours $h)))
    if ($job.workOrderNo) { $detail.Add('WO#:    ' + $job.workOrderNo) }
    if ($job.description) { $detail.Add('Notes:  ' + $job.description) }
    if (@($job.parts).Count) {
        $detail.Add('Parts used:')
        foreach ($p in @($job.parts)) { $detail.Add(('  • {0}  {1}  qty={2}' -f $p.PartNumber, $p.Description, $p.Quantity)) }
    }
    $evt = Add-HistorianEvent ([ordered]@{
        source = 'work_tracking'; kind = $job.kind; machineId = "$($job.machineId)"
        eventTime = $job.createdAt
        summary = ('{0} — {1} · {2}h{3}' -f $label, $job.machineId, (Format-Hours $h), $wo)
        detail = ($detail -join "`n")
        payload = [ordered]@{ job = $job }
    })
    return ($null -ne $evt)
}
function Send-AllReadyJobs {
    $sent = 0; $skipped = 0; $reasons = New-Object System.Collections.Generic.List[string]
    foreach ($job in @(Get-Jobs)) {
        if ($job.sentToHistorian) { continue }
        $errs = @(Test-JobFields $job)
        if ($errs.Count) { $skipped++; $reasons.Add(('{0} {1}: {2}' -f $job.machineId, $job.startTime, $errs[0])); continue }
        if (Send-JobToHistorian $job) {
            $job.sentToHistorian = $true
            $job.sentAt = (Get-Date).ToString('o')
            $sent++
        }
    }
    Save-Jobs
    return [pscustomobject]@{ Sent = $sent; Skipped = $skipped; Reasons = $reasons }
}
function Send-PmChecklistToHistorian([string]$dateKey) {
    $written = 0; $blank = 0
    foreach ($m in Get-PmMachines) {
        if ((Get-DateKey $m.checklistDate) -ne $dateKey) { continue }
        $sel = @(Get-PmSelectedTasks $m)
        if ($sel.Count -eq 0) { $blank++; continue }
        $mins = 0; foreach ($t in $sel) { $mins += $t.ActualMin }
        $hours = [Math]::Round($mins / 60.0, 2)
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add('Checklist No: ' + $m.checklistNo)
        $lines.Add('Date:         ' + $m.checklistDate)
        $lines.Add(('Selected:     {0} of {1} tasks  ({2} h)' -f $sel.Count, @($m.Tasks).Count, (Format-Hours $hours)))
        $lines.Add('')
        foreach ($t in $sel) { $lines.Add(('  {0} {1} {2} {3}min  {4}' -f $(if ($t.Override) { '*' } else { ' ' }), $t.ItemNo, $t.PowerState, $t.ActualMin, $t.Component)) }
        [void](Add-HistorianEvent ([ordered]@{
            source = 'work_tracking'; kind = 'pm.checklist'; machineId = $m.machineId
            eventTime = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            summary = ('PM Checklist — {0} · {1} tasks · {2} h' -f $m.machineId, $sel.Count, (Format-Hours $hours))
            detail = ($lines -join "`n")
            payload = [ordered]@{
                machineId = $m.machineId; checklistNo = $m.checklistNo; checklistDate = $m.checklistDate
                estOpenHours = $m.estOpen; estDueToday = $m.estDueToday
                selectedTasks = @($sel); totalHours = $hours
            }
        }) -IdempotentKey ('pm|{0}|{1}|{2}' -f $m.machineId, $m.checklistNo, $m.checklistDate))
        $written++
    }
    return [pscustomobject]@{ Written = $written; Blank = $blank }
}
function Send-BreakMissedToHistorian([string]$dateKey, $missed) {
    if (-not $missed -or $missed.Count -eq 0) { return }
    $totalMin = 0; foreach ($m in $missed) { $totalMin += [int]$m.ScheduledMin }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('Date:     ' + $dateKey)
    $lines.Add(("Missed:   {0} of the day's configured breaks" -f $missed.Count))
    $lines.Add('')
    foreach ($m in $missed) { $lines.Add(('  - {0,-20} scheduled {1,3} min' -f $m.Type, $m.ScheduledMin)) }
    [void](Add-HistorianEvent ([ordered]@{
        source = 'work_tracking'; kind = 'break.missed'; machineId = 'WORKSHEET'
        eventTime = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        summary = ('Missed breaks — {0} · {1}' -f $dateKey, $missed.Count)
        detail = ($lines -join "`n")
        payload = [ordered]@{ date = $dateKey; missed = @($missed); totalScheduledMin = $totalMin }
    }) -IdempotentKey ('bm|' + $dateKey))
}
function Send-WorksheetDayToHistorian([string]$dateKey, $ws) {
    if (-not $ws -or -not $ws.Rows) { return }
    $rows = @($ws.Rows)
    $audit = @($rows | Where-Object { $_.NeedsAudit })
    $sumEst = 0.0; $sumAct = 0.0
    foreach ($r in $rows) { $sumEst += [double]$r.EstimatedHrs; if ($null -ne $r.ActualTime) { $sumAct += [double]$r.ActualTime } }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('Date:     ' + $ws.Date)
    $lines.Add('Rows:     ' + $rows.Count)
    if ($audit.Count) { $lines.Add('NeedsAudit: ' + $audit.Count) }
    $lines.Add('Est:      {0:F2} h' -f $sumEst)
    $lines.Add('Actual:   {0:F2} h' -f $sumAct)
    $lines.Add(('Diff:     {0}{1:F2} h' -f $(if ($sumAct -ge $sumEst) { '+' } else { '' }), ($sumAct - $sumEst)))
    $lines.Add('')
    foreach ($r in $rows) {
        $flag = if ($r.NeedsAudit) { 'AUDIT' } else { '     ' }
        $act = if ($null -ne $r.ActualTime) { ('{0:F2}' -f [double]$r.ActualTime) } else { '  -- ' }
        $lines.Add(('  {0}  {1,-10}  {2,-5} {3,-4}  est {4,-5}  act {5}' -f $flag, $r.WorkOrderNo, $r.Acronym, $r.Equipment, $r.EstimatedHrs, $act))
    }
    [void](Add-HistorianEvent ([ordered]@{
        source = 'work_tracking'; kind = 'worksheet'; machineId = 'WORKSHEET'
        eventTime = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        summary = ('Worksheet — {0} · {1} rows · est {2:F2}h vs actual {3:F2}h{4}' -f $ws.Date, $rows.Count, $sumEst, $sumAct, $(if ($audit.Count) { ' · ' + $audit.Count + ' needs audit' } else { '' }))
        detail = ($lines -join "`n")
        payload = [ordered]@{ date = $ws.Date; rowCount = $rows.Count; estHours = [Math]::Round($sumEst, 2); actHours = [Math]::Round($sumAct, 2); auditCount = $audit.Count; rows = $rows }
    }) -IdempotentKey ('ws|' + $ws.Date))
}

# ==============================================================================
# Data layer - machines / PM checklists / worksheets
# ==============================================================================
function Register-MachineIfNew([string]$acronym, [int]$mno) {
    $csv = Join-Path $script:config.DropdownCsvsDirectory 'Machines.csv'
    $rows = Read-CsvRows $csv
    foreach ($r in $rows) {
        if ("$($r.'Machine Acronym')".ToUpperInvariant() -eq $acronym.ToUpperInvariant() -and [int]$r.'Machine Number' -eq $mno) { return }
    }
    $rows.Add([pscustomobject]@{ 'Machine Acronym' = $acronym.ToUpperInvariant(); 'Machine Number' = [string]$mno })
    Write-CsvRows $csv $rows
    Write-Log ("Registered machine {0} {1}" -f $acronym, $mno)
}

function Get-PmMachines {
    # cached list of loaded PM checklists {machineId, checklistNo, checklistDate,
    #  tasks[], session, file, htmlFile, estOpen, estDueToday, ...}
    if (-not $script:state.ContainsKey('pmMachines')) {
        $list = New-Object System.Collections.Generic.List[object]
        $dir = Get-PmDir
        if (Test-Path $dir) {
            foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.json' | Where-Object { $_.Name -notlike '*.session.json' })) {
                $json = Read-JsonFile $f.FullName $null
                if (-not $json -or -not $json.Meta -or -not $json.Tasks) { continue }
                $meta = $json.Meta
                $machine = [pscustomobject]@{
                    machineId = ('{0} {1}' -f $meta.Acronym, $meta.EquipmentNo).Trim()
                    acronym = $meta.Acronym; mno = $meta.EquipmentNo
                    checklistNo = $meta.ChecklistNo; checklistDate = $meta.ChecklistDate
                    dateStamp = Convert-ToDateStamp $meta.ChecklistDate
                    generatedOn = $meta.GeneratedOn; skills = $meta.Skills
                    estOpen = [double]$meta.EstOpenHours; estDueToday = [double]$meta.EstDueTodayHours
                    file = $f.FullName
                    htmlFile = (Join-Path $dir ($f.BaseName + '.html'))
                    Tasks = @($json.Tasks)
                    session = Read-JsonFile (Join-Path $dir ($f.BaseName + '.session.json')) $null
                }
                if (-not $machine.session) { $machine.session = [pscustomobject]@{ machineId = $machine.machineId; checklistDate = $machine.checklistDate; checklistNo = $machine.checklistNo; updatedAt = $null; selections = @{} } }
                $list.Add($machine)
            }
        }
        $script:state.pmMachines = $list
    }
    return $script:state.pmMachines.ToArray()
}
function Save-PmMachine($machine) {
    $json = [ordered]@{ Meta = [ordered]@{
        ChecklistNo = $machine.checklistNo; Skills = $machine.skills; GeneratedOn = $machine.generatedOn
        WorkCode = '24'; Acronym = $machine.acronym; ClassCode = ''; IdNumber = ''
        Type = 'Preventive Maintenance'; EquipmentNo = $machine.mno; SiteName = ''
        ChecklistDate = $machine.checklistDate
        EstOpenHours = $machine.estOpen; EstDueTodayHours = $machine.estDueToday
    }; Tasks = @($machine.Tasks) }
    Write-JsonFile $machine.file $json
    Write-JsonFile (($machine.file) -replace '\.json$', '.session.json') $machine.session
    Write-Log ("PM session saved: " + $machine.machineId)
}
function Get-PmEntry($machine, [string]$itemNo) {
    $itemNo = $itemNo.Trim()
    if (-not $itemNo) { return $null }
    $sel = $machine.session.selections
    if (-not $sel -or (-not $sel.PSObject.Properties[$itemNo] -and -not $sel.PSObject.Properties['t_' + $itemNo])) {
        if (-not $sel) { $machine.session.selections = @{}; $sel = $machine.session.selections }
        $entry = [pscustomobject]@{ Selected = $false; CustomTimeMin = $null; TimerState = 'idle'; TimerStartedAt = $null; TimerPausedAt = $null; TimerPausedTotalSecs = 0; TimerEndedAt = $null }
        $key = $itemNo
        try { $sel | Add-Member -NotePropertyName $key -NotePropertyValue $entry }
        catch { $key = 't_' + $itemNo; $sel | Add-Member -NotePropertyName $key -NotePropertyValue $entry }
        return $entry
    }
    if ($sel.PSObject.Properties[$itemNo]) { return $sel.PSObject.Properties[$itemNo].Value }
    return $sel.PSObject.Properties['t_' + $itemNo].Value
}
function Get-PmSelectedTasks($machine) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($t in @($machine.Tasks)) {
        $e = Get-PmEntry $machine $t.ItemNo
        if ($e -and $e.Selected) {
            $min = if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$t.EstTimeMin }
            $out.Add([pscustomobject]@{ ItemNo = $t.ItemNo; PowerState = $t.PowerState; Component = $t.Component; ActualMin = $min; Override = ($null -ne $e.CustomTimeMin) })
        }
    }
    return $out.ToArray()
}
function Get-PmSelectedHours([string]$dateKey, [string]$acronym, [int]$mno) {
    $mins = 0
    foreach ($m in Get-PmMachines) {
        if ((Get-DateKey $m.checklistDate) -ne $dateKey) { continue }
        if ($m.acronym -ne $acronym -or [int]$m.mno -ne $mno) { continue }
        foreach ($t in Get-PmSelectedTasks $m) { $mins += $t.ActualMin }
    }
    return [Math]::Round($mins / 60.0, 2)
}
function Get-PmSelectedHoursTotal([string]$dateKey) {
    $mins = 0
    foreach ($m in Get-PmMachines) {
        if ((Get-DateKey $m.checklistDate) -ne $dateKey) { continue }
        foreach ($t in Get-PmSelectedTasks $m) { $mins += $t.ActualMin }
    }
    return [Math]::Round($mins / 60.0, 2)
}
function Test-PmMachineExists([string]$dateKey, [string]$acronym, [int]$mno) {
    foreach ($m in Get-PmMachines) {
        if ((Get-DateKey $m.checklistDate) -eq $dateKey -and $m.acronym -eq $acronym -and [int]$m.mno -eq $mno) { return $true }
    }
    return $false
}
function Import-PmChecklistFromFile([string]$path) {
    $json = Read-JsonFile $path $null
    if (-not $json -or -not $json.Meta -or -not $json.Tasks) { throw 'Unrecognized PM checklist JSON.' }
    $machine = [pscustomobject]@{
        machineId = ('{0} {1}' -f $json.Meta.Acronym, $json.Meta.EquipmentNo).Trim()
        acronym = $json.Meta.Acronym; mno = $json.Meta.EquipmentNo
        checklistNo = $json.Meta.ChecklistNo; checklistDate = $json.Meta.ChecklistDate
        dateStamp = Convert-ToDateStamp $json.Meta.ChecklistDate
        generatedOn = $json.Meta.GeneratedOn; skills = $json.Meta.Skills
        estOpen = [double]$json.Meta.EstOpenHours; estDueToday = [double]$json.Meta.EstDueTodayHours
        file = $path
        htmlFile = ($path -replace '\.json$', '.html')
        Tasks = @($json.Tasks)
        session = Read-JsonFile ($path -replace '\.json$', '.session.json') $null
    }
    if (-not $machine.session) { $machine.session = [pscustomobject]@{ machineId = $machine.machineId; checklistDate = $machine.checklistDate; checklistNo = $machine.checklistNo; updatedAt = $null; selections = @{} } }
    # replace existing machine for the same key
    $list = [System.Collections.ArrayList]@(Get-PmMachines)
    for ($i = 0; $i -lt $list.Count; $i++) {
        if ($list[$i].acronym -eq $machine.acronym -and [int]$list[$i].mno -eq [int]$machine.mno -and $list[$i].checklistNo -eq $machine.checklistNo -and $list[$i].dateStamp -eq $machine.dateStamp) {
            $machine.session = $list[$i].session
            $list[$i] = $machine
            $script:state.pmMachines = @($list)
            Save-PmMachine $machine
            return $machine
        }
    }
    [void]$list.Add($machine)
    $script:state.pmMachines = @($list)
    Save-PmMachine $machine
    return $machine
}

function Get-Worksheet([string]$dateKey) {
    $path = Join-Path (Get-WsDir) ($dateKey + '.json')
    return Read-JsonFile $path $null
}
function Save-Worksheet([string]$dateKey, $ws) {
    $dir = Get-WsDir
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    Write-JsonFile (Join-Path $dir ($dateKey + '.json')) $ws
}

# === the worksheet sync rules (unchanged semantics) ===
function Test-AutoWorksheetRow($row) {
    if (-not $row) { return $false }
    if ($row.AutoRow) { return $true }
    if ("$($row.WorkCode)" -ne '07') { return $false }
    if ("$($row.Route)" -ne '#') { return $false }
    if ("$($row.Frequency)" -ne '`') { return $false }
    if ("$($row.Priority)" -ne 'D') { return $false }
    if ([double]$row.EstimatedHrs -gt 0) { return $false }
    if ("$($row.ChecklistNo)".Trim()) { return $false }
    if ("$($row.PmDescription)".Trim()) { return $false }
    if (-not $row.NeedsAudit) { return $false }
    return $true
}
function Sync-WorksheetActualTimes($ws, [string]$dateKey) {
    foreach ($row in @($ws.Rows)) {
        $acr = "$($row.Acronym)".Trim()
        $mno = 0; [void][int]::TryParse("$($row.Equipment)", [ref]$mno)
        $hasPm = ($acr -and $mno -gt 0 -and (Test-PmMachineExists $dateKey $acr $mno))
        if ($hasPm -and "$($row.ChecklistNo)" -eq '000') {
            $hours = Get-PmSelectedHours $dateKey $acr $mno
            $row.ActualTime = $hours; $row.AutoValue = $hours; $row.ManualOverride = $false
        } elseif (-not $hasPm -and "$($row.RowType)" -eq 'B') {
            $est = [double]$row.EstimatedHrs
            $row.ActualTime = $est; $row.AutoValue = $est; $row.ManualOverride = $false
        } elseif ($null -ne $row.AutoValue -and -not $row.ManualOverride) {
            $row.AutoValue = $null; $row.ActualTime = $null; $row.ManualOverride = $false
        }
    }
}
function Add-WorksheetPlaceholders($ws, [string]$dateKey) {
    $existing = [System.Collections.ArrayList]@($ws.Rows)
    foreach ($m in Get-PmMachines) {
        if ((Get-DateKey $m.checklistDate) -ne $dateKey) { continue }
        $mno = 0; [void][int]::TryParse("$($m.mno)", [ref]$mno)
        if ($mno -le 0) { continue }
        $found = $false
        foreach ($r in $existing) { if ("$($r.Acronym)" -eq $m.acronym -and [int]"$($r.Equipment)" -eq $mno) { $found = $true; break } }
        if (-not $found) {
            [void]$existing.Add([pscustomobject]@{
                RowType = 'PM'; WorkOrderNo = ''; WorkCode = ''; Acronym = $m.acronym; ClassCode = ''
                Equipment = [string]$mno; Route = ''; Frequency = ''; Priority = ''; DueDate = $m.checklistDate
                Description = 'PM Checklist (no worksheet row)'; ChecklistNo = $m.checklistNo
                EstimatedHrs = 0; PmDescription = ''; ActualTime = $null; AutoValue = $null
                ManualOverride = $false; NeedsAudit = $true; AutoRow = $false
            })
        }
    }
    $ws.Rows = @($existing)
}
function Import-WorksheetJobsToJobLog($ws, [string]$dateKey) {
    if (-not $ws -or -not $ws.Rows) { return 0 }
    $existingKeys = New-Object "System.Collections.Generic.Dictionary[string,bool]"
    foreach ($j in @(Get-Jobs)) {
        $wo = "$($j.workOrderNo)".Trim()
        if (-not $wo) { continue }
        $jd = ''; try { $jd = [datetime]::Parse($j.createdAt).ToString('yyyy-MM-dd') } catch {}
        if ($jd) { $existingKeys[($wo + '|' + $jd)] = $true }
    }
    $added = 0
    foreach ($row in @($ws.Rows)) {
        if ("$($row.RowType)" -ne 'W') { continue }
        if ("$($row.Acronym)" -eq 'ADMIN') { continue }
        if ("$($row.Description)".ToUpperInvariant().Contains('REACTIVE')) { continue }
        if (Test-AutoWorksheetRow $row) { continue }
        $wo = "$($row.WorkOrderNo)".Trim()
        if (-not $wo) { continue }
        if ($existingKeys.ContainsKey($wo + '|' + $dateKey)) { continue }
        $machineId = if ($row.Equipment) { "$($row.Acronym) $($row.Equipment)" } else { "$($row.Acronym)" }
        $job = New-JobObject 'workorder'
        $job.machineId = $machineId; $job.workOrderNo = $wo; $job.description = "$($row.Description)"
        $job.createdAt = ([datetime]$dateKey).ToString('o')
        $list = [System.Collections.ArrayList]@(Get-Jobs)
        [void]$list.Add($job)
        $script:state.jobs = @($list)
        $existingKeys[($wo + '|' + $dateKey)] = $true
        $added++
    }
    if ($added) { Save-Jobs }
    return $added
}
function Sync-WorksheetJobHours($ws, [string]$dateKey) {
    if (-not $ws -or -not $ws.Rows) { return }
    $currentWos = New-Object "System.Collections.Generic.Dictionary[string,bool]"
    foreach ($job in @(Get-Jobs)) {
        if ($job.kind -ne 'workorder') { continue }
        $jd = ''; try { $jd = [datetime]::Parse($job.createdAt).ToString('yyyy-MM-dd') } catch {}
        if ($jd -eq $dateKey -and "$($job.workOrderNo)".Trim()) { $currentWos["$($job.workOrderNo)".Trim()] = $true }
    }
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($ws.Rows)) {
        if (Test-AutoWorksheetRow $row) {
            if (-not $currentWos.ContainsKey("$($row.WorkOrderNo)".Trim())) { Write-Log ("Sync: pruning stale auto row WO=" + $row.WorkOrderNo); continue }
        }
        $kept.Add($row)
    }
    # aggregate reactive by acronym
    $reactiveByAcr = New-Object "System.Collections.Generic.Dictionary[string,double]"
    foreach ($job in @(Get-Jobs)) {
        if ($job.kind -ne 'reactive') { continue }
        $jd = ''; try { $jd = [datetime]::Parse($job.createdAt).ToString('yyyy-MM-dd') } catch {}
        if ($jd -ne $dateKey) { continue }
        $acr = "$($job.machineId)".Split(' ')[0].ToUpperInvariant()
        if (-not $acr) { continue }
        $h = Get-JobHours $job; if ($h -eq $null) { $h = 0 }
        if (-not $reactiveByAcr.ContainsKey($acr)) { $reactiveByAcr[$acr] = 0 }
        $reactiveByAcr[$acr] = [Math]::Round(($reactiveByAcr[$acr] + $h), 2)
    }
    $standing = Get-StandingWos
    $fy = Get-FiscalYear $dateKey
    foreach ($acr in $reactiveByAcr.Keys) {
        $hours = $reactiveByAcr[$acr]
        $target = $null
        foreach ($row in $kept) {
            if ("$($row.Acronym)" -eq 'ADMIN' -and "$($row.ClassCode)" -eq 'AA' -and "$($row.Equipment)".ToUpperInvariant() -eq $acr -and "$($row.Description)".ToUpperInvariant().Contains('REACTIVE')) { $target = $row; break }
        }
        if ($target) {
            if ($target.ManualOverride) { Write-Log ("Sync: reactive {0} has manual override; skipping." -f $acr); continue }
            if ("$($target.WorkOrderNo)" -eq 'NEW' -and $standing.$fy -and $standing.$fy.$acr) { $target.WorkOrderNo = $standing.$fy.$acr }
            $target.ActualTime = $hours; $target.AutoValue = $hours; $target.ManualOverride = $false
        } else {
            $wo = if ($standing.$fy -and $standing.$fy.$acr) { $standing.$fy.$acr } else { 'NEW' }
            $kept.Add([pscustomobject]@{
                RowType = 'W'; WorkOrderNo = $wo; WorkCode = '07'; Acronym = 'ADMIN'; ClassCode = 'AA'
                Equipment = $acr; Route = '#'; Frequency = '`'; Priority = 'D'; DueDate = ''
                Description = ($acr + ' REACTIVE MAINTENANCE'); ChecklistNo = ''; EstimatedHrs = 0
                PmDescription = ''; ActualTime = $hours; AutoValue = $hours
                ManualOverride = $false; NeedsAudit = $true; AutoRow = $true
            })
        }
    }
    # work orders -> own row
    foreach ($job in @(Get-Jobs)) {
        if ($job.kind -ne 'workorder') { continue }
        $jd = ''; try { $jd = [datetime]::Parse($job.createdAt).ToString('yyyy-MM-dd') } catch {}
        if ($jd -ne $dateKey) { continue }
        $wo = "$($job.workOrderNo)".Trim()
        if (-not $wo) { continue }
        $h = Get-JobHours $job; if ($h -eq $null) { $h = 0 }
        $target = $null
        foreach ($row in $kept) { if ("$($row.WorkOrderNo)" -eq $wo) { $target = $row; break } }
        if ($target) {
            if ($target.ManualOverride) { continue }
            $target.ActualTime = $h; $target.AutoValue = $h; $target.ManualOverride = $false
        } else {
            $parts = "$($job.machineId)".Split(' ')
            $kept.Add([pscustomobject]@{
                RowType = 'W'; WorkOrderNo = $wo; WorkCode = '07'; Acronym = $parts[0].ToUpperInvariant()
                ClassCode = ''; Equipment = if ($parts.Count -gt 1) { $parts[1] } else { '' }
                Route = '#'; Frequency = '`'; Priority = 'D'; DueDate = ''
                Description = "$($job.description)"; ChecklistNo = ''; EstimatedHrs = 0
                PmDescription = ''; ActualTime = $h; AutoValue = $h
                ManualOverride = $false; NeedsAudit = $true; AutoRow = $true
            })
        }
    }
    $ws.Rows = $kept.ToArray()
}
function Update-StandingCacheFromWorksheet($ws, [string]$dateKey) {
    if (-not $ws -or -not $ws.Rows) { return 0 }
    $fy = Get-FiscalYear $dateKey
    $standing = Get-StandingWos
    if (-not $standing.$fy) { $standing | Add-Member -NotePropertyName $fy -NotePropertyValue @{} }
    $added = 0
    foreach ($row in @($ws.Rows)) {
        if ("$($row.Acronym)" -ne 'ADMIN' -or "$($row.ClassCode)" -ne 'AA') { continue }
        if (-not "$($row.Description)".ToUpperInvariant().Contains('REACTIVE')) { continue }
        $acr = "$($row.Equipment)".ToUpperInvariant()
        $wo = "$($row.WorkOrderNo)".Trim()
        if (-not $acr -or -not $wo) { continue }
        if (-not $standing.$fy.$acr) {
            $standing.$fy | Add-Member -NotePropertyName $acr -NotePropertyValue $wo
            $added++
        }
    }
    if ($added) { Save-StandingWos; Write-Log ("StandingWorkOrders: learned {0} for {1}" -f $added, $fy) }
    return $added
}

# ==============================================================================
# Work budget + job totals text (unchanged output, faster build)
# ==============================================================================
function Get-WorkBudgetText {
    $wb = $script:config.WorkTracking.WorkBudget
    if (-not $wb) { return 'WorkBudget not configured.' }
    $components = [ordered]@{
        'Lunch'           = [double]$wb.LunchMinutes
        'Wash-up (lunch)' = [double]$wb.WashupMinutes
        'Startup'         = [double]$wb.StartupMinutes
        'Paid Break 1'    = if (@($wb.PaidBreaksMinutes).Count -ge 1) { [double]$wb.PaidBreaksMinutes[0] } else { 0 }
        'Paid Break 2'    = if (@($wb.PaidBreaksMinutes).Count -ge 2) { [double]$wb.PaidBreaksMinutes[1] } else { 0 }
        'Wash-up (end)'   = [double]$wb.EndOfDayWashupMinutes
        'Paperwork'       = [double]$wb.PaperworkMinutes
    }
    $nonWorkMin = 0; foreach ($v in $components.Values) { $nonWorkMin += $v }
    $nonWorkH = $nonWorkMin / 60.0
    $target = [double]$wb.WorkTargetHours
    $dayTotal = $target + $nonWorkH
    $breakMin = 0; foreach ($b in Get-TodaysBreaks) { $breakMin += [int]$b.durationMin }
    $breakHrs = [Math]::Round($breakMin / 60.0, 2)
    $jobHours = Get-TodaysJobHours
    $pmHours = Get-PmSelectedHoursTotal (Get-TodayKey)
    $work = [Math]::Round($jobHours + $pmHours, 2)
    $over = [Math]::Round($work - $target, 2)
    $remaining = [Math]::Round($target - $work, 2)
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("Work Budget — $(Get-Date -Format 'yyyy-MM-dd')")
    $lines.Add('')
    $lines.Add('Scheduled non-work')
    foreach ($pair in $components.GetEnumerator()) {
        if ($pair.Value -le 0) { $lines.Add(('  {0,-18} {1,6}' -f $pair.Key, '  --')) }
        else { $lines.Add(('  {0,-18} {1,6:F2} h' -f $pair.Key, ($pair.Value / 60.0))) }
    }
    $lines.Add(('  {0,-18} {1,6:F2} h' -f '  Subtotal', $nonWorkH))
    $lines.Add(('  {0,-18} {1,6:F2} h' -f '  Work target', $target))
    $lines.Add(('  {0,-18} {1,6:F2} h' -f '  = Day total', $dayTotal))
    $lines.Add('')
    $lines.Add('Today so far')
    $lines.Add(('  PM tasks           {0,6:F2} h' -f $pmHours))
    $lines.Add(('  Reactive/WO        {0,6:F2} h' -f $jobHours))
    $lines.Add(('  Work total         {0,6:F2} h' -f $work))
    $lines.Add(('  Breaks logged      {0,6:F2} h' -f $breakHrs))
    $lines.Add('  -------------------------')
    if ($over -gt 0) { $lines.Add(('  OVER BY            {0,6:F2} h' -f $over)) }
    else { $lines.Add(('  Remaining          {0,6:F2} h' -f $remaining)) }
    if ($over -gt 0) {
        $lines.Add('')
        $lines.Add('  ! Work has exceeded your work target.')
        $lines.Add('    If non-work time was skipped to complete this')
        $lines.Add('    work, it may be grievance-worthy per your local')
        $lines.Add('    agreement. Note the skipped components and notify')
        $lines.Add('    your steward.')
    }
    $grandTotal = $work + $breakHrs
    if ($grandTotal -gt $dayTotal) {
        $lines.Add('')
        $lines.Add(('  ! Total time {0:F2}h exceeds day length {1:F2}h.' -f $grandTotal, $dayTotal))
    }
    return [pscustomobject]@{ Text = ($lines -join "`r`n"); Grievance = ($over -gt 0) }
}
function Get-JobTotalsText {
    $today = Get-TodayKey
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("Reactive calls — $today")
    $lines.Add('')
    $reactives = New-Object System.Collections.Generic.List[object]
    $wos = New-Object System.Collections.Generic.List[object]
    foreach ($j in @(Get-Jobs)) {
        $jd = ''; try { $jd = [datetime]::Parse($j.createdAt).ToString('yyyy-MM-dd') } catch {}
        if ($jd -ne $today) { continue }
        $h = Get-JobHours $j; if ($h -eq $null) { $h = 0 }
        if ($j.kind -eq 'workorder') { $wos.Add([pscustomobject]@{ Job = $j; Hours = $h }) }
        else { $reactives.Add([pscustomobject]@{ Job = $j; Hours = $h }) }
    }
    if ($reactives.Count -eq 0) { $lines.Add('  (no reactive calls today)') }
    else {
        foreach ($r in $reactives) { $lines.Add(('  {0,-12} {1,7:F2} h   {2}' -f $r.Job.machineId, $r.Hours, $r.Job.description)) }
        $lines.Add('  ---- by acronym ----')
        $byAcr = New-Object "System.Collections.Generic.Dictionary[string,double]"
        foreach ($r in $reactives) {
            $acr = "$($r.Job.machineId)".Split(' ')[0]
            if (-not $byAcr.ContainsKey($acr)) { $byAcr[$acr] = 0 }
            $byAcr[$acr] = [Math]::Round(($byAcr[$acr] + $r.Hours), 2)
        }
        foreach ($acr in ($byAcr.Keys | Sort-Object)) { $lines.Add(('  {0,-12} reactive work  {1,7:F2} h' -f $acr, $byAcr[$acr])) }
        $total = 0; foreach ($r in $reactives) { $total += $r.Hours }
        $lines.Add(('  REACTIVE TOTAL           {0,7:F2} h' -f [Math]::Round($total, 2)))
    }
    $lines.Add('')
    $lines.Add("Work orders — $today")
    if ($wos.Count -eq 0) { $lines.Add('  (no work orders today)') }
    else {
        foreach ($w in $wos) { $lines.Add(('  {0,-12} {1,-12} {2,7:F2} h   {3}' -f $w.Job.machineId, $w.Job.workOrderNo, $w.Hours, $w.Job.description)) }
        $total = 0; foreach ($w in $wos) { $total += $w.Hours }
        $lines.Add(('  WO TOTAL                 {0,7:F2} h' -f [Math]::Round($total, 2)))
    }
    return ($lines -join "`r`n")
}

# ==============================================================================
# Network endpoints (identical URLs/params to the original)
# ==============================================================================
function Get-EmarsBase { return ("$($script:config.WorkTracking.EmarsOrigin)".TrimEnd('/') + '/pemars') }
function Get-EmarsSetting([string]$name) { return "$($script:config.WorkTracking.$name)".Trim() }
function Invoke-EmarsXmlGet([string]$Proc, [string]$Query, [string]$Label) {
    $url = (Get-EmarsBase) + '/' + $Proc + $(if ($Query) { '?' + $Query } else { '' })
    $content = Invoke-PmHttpGet -Url $url -TimeoutSec 40
    $t = $content.Trim()
    if ($t -notmatch '^\s*(<\?xml|<\s*ROWSET)') { throw "eMARS endpoint '$Label' did not return XML (maybe a sign-in page)." }
    return (Get-XmlRows $content 'ROW')
}
function Get-EmarsMachineList([string]$Acronym) {
    $site = Get-EmarsSetting 'EmarsSite'
    if (-not $site) { throw 'eMARS Site ID is not configured. Set it under Settings → Work Tracking.' }
    $subsites = @()
    if (Get-EmarsSetting 'EmarsSubsite') { $subsites += (Get-EmarsSetting 'EmarsSubsite') }
    foreach ($x in @('01', '1', '00', '0')) { if ($subsites -notcontains $x) { $subsites += $x } }
    $lastError = ''
    foreach ($candidate in $subsites) {
        try {
            $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_report_j.getAllChecklists' -Query ("pSiteID={0}&pSubsiteID={1}&pAcronym={2}" -f $site, $candidate, $Acronym) -Label ("getAllChecklists(" + $Acronym + ')')
            if ($rows.Count -eq 0) { continue }
            $out = New-Object System.Collections.Generic.List[object]
            foreach ($r in $rows) {
                $ptr = Get-XmlField $r @('machineid', 'MACHINEID', 'PTR') 0
                if (-not $ptr) { continue }
                $out.Add([pscustomobject]@{
                    ptr = $ptr
                    no  = Get-XmlField $r @('machineno', 'MACHINENO', 'NO') 1
                    acronym = Get-XmlField $r @('machinetype', 'MACHINETYPE', 'ACRONYM') 2
                    classCode = Get-XmlField $r @('classcode', 'CLASSCODE') 3
                    siteName = Get-XmlField $r @('sitename', 'SITENAME') 4
                })
            }
            if ($out.Count) { return $out.ToArray() }
        } catch { $lastError = $_.Exception.Message; Write-Log ("getAllChecklists subsite {0} failed: {1}" -f $candidate, $lastError) }
    }
    throw ("Could not load the machine list for acronym '{0}'. {1}" -f $Acronym, $lastError)
}
function Get-EmarsOpenChecklist([string]$MachinePtr, [string]$Acronym, [string]$ClassCode) {
    $site = Get-EmarsSetting 'EmarsSite'
    $fac = Get-EmarsSetting 'EmarsFacId'; if (-not $fac) { $fac = $site }
    $queries = @(("p_machine_id={0}&p_site={1}&p_facid={2}" -f $MachinePtr, $site, $fac))
    if ($fac -ne $site) { $queries += ("p_machine_id={0}&p_site={1}&p_facid={2}" -f $MachinePtr, $site, $site) }
    $queries += ("p_machine_id={0}&p_site={1}" -f $MachinePtr, $site)
    $lastError = ''
    foreach ($q in $queries) {
        try {
            $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getOpenlist' -Query $q -Label ("getOpenlist(" + $MachinePtr + ')')
            if ($rows.Count -eq 0) { return $null }
            $r = $rows[0]
            $trackno = Get-XmlField $r @('TRACKNO', 'LISTNO', 'CHECKLIST_NO') 0
            $openYn = Get-XmlField $r @('OPEN_YN', 'OPENYN') 4
            $created = Get-XmlField $r @('DATE_CREATED', 'CREATED', 'REQUEST_DATE', 'CHKLST_DATE') 7
            if (-not $trackno) { return $null }
            if ($openYn -eq '0') { return $null }
            return [pscustomobject]@{ TrackNo = $trackno; OpenYn = $openYn; CreatedDate = $created }
        } catch { $lastError = $_.Exception.Message }
    }
    throw ("Could not query open checklists for machine {0}. {1}" -f $MachinePtr, $lastError)
}
function Get-EmarsBypassCodes {
    try {
        $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getBypassCodes' -Query '' -Label 'getBypassCodes'
        return (($rows | ForEach-Object { Get-XmlFieldIdx $_ 0 } | Where-Object { $_ }) -join ',')
    } catch { Write-Log ("Bypass codes unavailable: " + $_.Exception.Message); return '' }
}
function Get-EmarsMachineDesc([string]$ptr, [string]$acronym, [string]$classCode) {
    $site = Get-EmarsSetting 'EmarsSite'
    $url = (Get-EmarsBase) + ('/ecbm.ECBM_CHECKLIST.getMachineDesc?p_machineid={0}&p_siteid={1}&p_acronym={2}&p_classcode={3}' -f $ptr, $site, $acronym, $classCode)
    $content = Invoke-PmHttpGet -Url $url -TimeoutSec 30
    return (($content -replace '<[^>]+>', ' ') -replace '\s+', ' ').Trim()
}
function Get-EmarsUserList([string]$siteId) {
    $users = New-Object System.Collections.Generic.List[object]
    try {
        $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_user.getUsers' -Query ("p_site=" + $siteId) -Label ("getUsers(" + $siteId + ')')
        foreach ($r in $rows) {
            $uid = Get-XmlField $r @('USERID', 'USER_ID', 'P_USER') 0
            if (-not $uid) { continue }
            $name = Get-XmlField $r @('USERNAME', 'FULLNAME', 'NAME') 1
            $users.Add([pscustomobject]@{ UserId = $uid; Name = $(if ($name) { $name } else { $uid }) })
        }
        if ($users.Count) { return $users.ToArray() }
    } catch { Write-Log ("getUsers failed: " + $_.Exception.Message) }
    $csv = Join-Path $script:config.DropdownCsvsDirectory 'EmarsUsers.csv'
    foreach ($r in (Read-CsvRows $csv)) {
        if ("$($r.'Site ID')" -eq $siteId) {
            $uid = "$($r.'User ID')".Trim()
            if ($uid) { $users.Add([pscustomobject]@{ UserId = $uid; Name = $(if ("$($r.'Full Name')".Trim()) { "$($r.'Full Name')".Trim() } else { $uid }) }) }
        }
    }
    return $users.ToArray()
}
function ConvertFrom-EmarsChecklistXml {
    param($rows, [hashtable]$Ctx)
    $bypass = Get-EmarsBypassCodes
    $tasks = New-Object System.Collections.Generic.List[object]
    $estOpen = 0; $estDue = 0
    foreach ($r in $rows) {
        $status = (Get-XmlFieldIdx $r 11).ToLowerInvariant()
        if (-not $status) { $status = (Get-XmlField $r @('STATUS', 'TASKSTATUS') 11).ToLowerInvariant() }
        $minutes = 0
        if ((Get-XmlFieldIdx $r 5) -match '[\d.]+') { $minutes = [int][double]$Matches[0] }
        $d2l = 9999
        if ((Get-XmlFieldIdx $r 12) -match '[-]?[\d.]+') { $d2l = [double]$Matches[0] }
        if ($status -eq 'pending') {
            $estOpen += $minutes
            if ($d2l -le 1) { $estDue += $minutes }
        }
        $power = 'Power Off'
        if ((Get-XmlFieldIdx $r 8).ToUpperInvariant().Contains('ON')) { $power = 'Power On' }
        $inst = (Get-XmlFieldIdx $r 2)
        if (-not $inst) { $inst = Get-XmlField $r @('STEP', 'INSTRUCTION') 2 }
        $inst = (($inst -replace '<br\s*/?>', "`n") -replace '</(p|li|ol|ul|div|h\d)>', "`n") -replace '<[^>]+>', ''
        $inst = ($inst -replace '[ \t]+', ' ').Trim()
        $component = (Get-XmlFieldIdx $r 1)
        $cat = Get-XmlFieldIdx $r 16
        if ($cat -and -not $component.EndsWith(' - ' + $cat)) { $component = $component + ' - ' + $cat }
        $tasks.Add([pscustomobject]@{
            PowerState = $power
            ItemNo = Get-XmlFieldIdx $r 15
            Component = $component
            EstTimeMin = $minutes
            MinSkillLevel = Get-XmlFieldIdx $r 7
            BypassCode = $bypass
            DueDate = Get-XmlFieldIdx $r 10
            InstructionText = $inst
        })
    }
    $meta = [ordered]@{
        ChecklistNo = "$($Ctx.TrackNo)"; Skills = 'All'
        GeneratedOn = (Get-Date).ToString('F')
        WorkCode = '24'; Acronym = "$($Ctx.Acronym)"; ClassCode = "$($Ctx.ClassCode)"
        IdNumber = "$($Ctx.MachinePtr)"; Type = 'Preventive Maintenance'
        EquipmentNo = "$($Ctx.MachineNo)"; SiteName = "$($Ctx.SiteName)"
        ChecklistDate = Convert-ToDateStamp "$($Ctx.CreatedDate)"
        EstOpenHours = [Math]::Round($estOpen / 60.0, 2)
        EstDueTodayHours = [Math]::Round($estDue / 60.0, 2)
    }
    return [pscustomobject]@{ Meta = $meta; Tasks = @($tasks.ToArray()) }
}
function ConvertTo-EmarsChecklistHtml($meta, $tasks) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<html><head><meta charset="utf-8"></head><body>')
    [void]$sb.AppendLine(('<table align="center" width="790"><tr id="title"><th align="center">{0} PM Checklist</th></tr>' -f $meta.Acronym))
    [void]$sb.AppendLine(('<tr align="center" style="font-size:80%;"><td>(<b>Checklist No. :</b> {0}, <b>Skill(s) :</b> {1}, <b>Time :</b>{2})</td></tr></table><br>' -f $meta.ChecklistNo, $meta.Skills, $meta.GeneratedOn))
    [void]$sb.AppendLine('<table cellspacing="0" cellpadding="0" border="1" rules="none" align="center" width="790">')
    [void]$sb.AppendLine('<tr><td width="40%" align="center"><table cellspacing="0" cellpadding="0" border="1" align="center" width="100%"><tr align="center"><td valign="top">U.S. Postal Service</td></tr><tr align="center"><td valign="middle"><h3>Maintenance Checklist</h3></td></tr></table></td>')
    [void]$sb.AppendLine(('<td align="center" width="60%"><table cellspacing="0" cellpadding="0" border="1" align="center" width="100%"><tr align="center"><td colspan="5">IDENTIFICATION</td></tr><tr align="center"><td>Work Code</td><td>Equipment Acronym</td><td>Class Code</td><td>ID</td><td>Type</td></tr><tr align="center"><th>{0}</th><th>{1}</th><th>{2}</th><th>{3}</th><th>{4}</th></tr></table></td></tr>' -f $meta.WorkCode, $meta.Acronym, $meta.ClassCode, $meta.IdNumber, $meta.Type))
    [void]$sb.AppendLine(('<tr><td width="40%" align="center"><table cellspacing="0" cellpadding="0" border="1" align="center" width="100%"><tr align="left"><td valign="top">Equipment Nomenclature</td></tr><tr align="center"><td valign="bottom"><h5>{0}</h5></td></tr></table></td>' -f $meta.Type))
    [void]$sb.AppendLine(('<td align="center" width="60%"><table cellspacing="0" cellpadding="0" border="1" rules="cols" align="center" width="100%"><tr align="left" valign="top"><td>Eq`t No.</td><td>Site Name</td><td>Checklist Date</td></tr><tr align="center"><th>{0}</th><th>{1}</th><th>{2}</th></tr></table></td></tr></table><br>' -f $meta.EquipmentNo, $meta.SiteName, $meta.ChecklistDate))
    $header = '<table cellspacing="0" cellpadding="0" border="2" rules="all" align="center" width="790"><tr><th width="5%">Item No</th><th width="10%">Part or Component</th><th width="5%">Est. Time Req`d (min)</th><th width="5%">Min. Skill Level</th><th width="5%">Task Bypass Code</th><th width="5%">Due Date</th><th width="65%">Task Statement and Instruction <br>(Comply with all current safety precautions)</th></tr>'
    foreach ($power in @('Power Off', 'Power On')) {
        $subset = @($tasks | Where-Object { $_.PowerState -eq $power })
        [void]$sb.AppendLine($header)
        if ($subset.Count -eq 0) {
            [void]$sb.AppendLine(('<tr align="center"><th colspan="7">No {0} tasks required at this time.</th></tr>' -f $power.ToLowerInvariant()))
        } else {
            foreach ($t in $subset) {
                [void]$sb.AppendLine(('<tr bgcolor="#E6E6E6" valign="top"><td width="5%" align="right">{0}</td><td width="10%" align="left">{1}</td><td width="5%" align="right">{2}</td><td width="5%" align="left">{3}</td><td width="5%" align="left">{4}</td><td width="5%" align="right">{5}</td><td width="65%" align="left">{6}</td></tr>' -f $t.ItemNo, $t.Component, $t.EstTimeMin, $t.MinSkillLevel, $t.BypassCode, $t.DueDate, ($t.InstructionText -replace "`n", '<br>')))
            }
        }
        [void]$sb.AppendLine('</table><br>')
    }
    [void]$sb.AppendLine(('<table cellspacing="2" cellpadding="3" border="0" align="center" width="600"><tr valign="middle"><td><b>Est. Time Req`d<br>for All Open Tasks:</b>&nbsp;{0} (hours) &nbsp;<br><b>Est. Time Req`d<br>for Tasks Due Today:</b> &nbsp;{1} (hours) &nbsp;</td><td><b>Actual Time Spent: ________</b>(hours)</td></tr></table>' -f $meta.EstOpenHours, $meta.EstDueTodayHours))
    [void]$sb.AppendLine('</body></html>')
    return $sb.ToString()
}
function Import-PmChecklistFromEmars {
    param($machine, [string]$TrackNo = '', [string]$WorksheetChecklistNo = '')
    $acr = "$($machine.acronym)".Trim().ToUpperInvariant()
    $ptr = "$($machine.ptr)".Trim()
    $cls = "$($machine.classCode)".Trim()
    $mno = "$($machine.no)".Trim()
    $siteName = "$($machine.siteName)".Trim()
    if (-not $acr -or -not $ptr) { throw 'Machine row is missing acronym or machine id.' }
    $siteId = Get-EmarsSetting 'EmarsSite'
    $open = $null
    if ($TrackNo -match '^\d+$') {
        try {
            $wsRows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getAChecklist' -Query ("p_machineid={0}&p_machinetype={1}&p_classcode={2}&p_site={3}&p_trackno={4}" -f $ptr, $acr, $cls, $siteId, $TrackNo) -Label ("getAChecklist(" + $TrackNo + ')')
            if ($wsRows.Count -gt 0) { $open = [pscustomobject]@{ TrackNo = $TrackNo; CreatedDate = ''; Rows = $wsRows } }
        } catch { Write-Log ("Worksheet checklist {0} failed: {1}" -f $TrackNo, $_.Exception.Message) }
    }
    if (-not $open) {
        $openList = Get-EmarsOpenChecklist $ptr $acr $cls
        if ($openList) { $open = [pscustomobject]@{ TrackNo = $openList.TrackNo; CreatedDate = $openList.CreatedDate; Rows = $null } }
    }
    if (-not $open) {
        if ("$WorksheetChecklistNo".Trim() -eq '000') { throw ("No checklist for {0} {1} yet (worksheet shows Checklist No. 000). Open eCBM, click [Checklist] for this machine once, then fetch again." -f $acr, $mno) }
        throw ("No open checklist for {0} {1} in eMARS. Open eCBM, click [Checklist] for this machine (one click), then fetch again." -f $acr, $mno)
    }
    $rows = $open.Rows
    if (-not $rows) {
        $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getAChecklist' -Query ("p_machineid={0}&p_machinetype={1}&p_classcode={2}&p_site={3}&p_trackno={4}" -f $ptr, $acr, $cls, $siteId, $open.TrackNo) -Label ("getAChecklist(" + $open.TrackNo + ')')
    }
    if ($rows.Count -eq 0) { throw ("Checklist {0} for {1} {2} contains no task rows." -f $open.TrackNo, $acr, $mno) }
    $parsed = ConvertFrom-EmarsChecklistXml -rows $rows -Ctx @{ TrackNo = $open.TrackNo; CreatedDate = $open.CreatedDate; Acronym = $acr; ClassCode = $cls; MachinePtr = $ptr; MachineNo = $mno; SiteName = $siteName }
    $meta = $parsed.Meta
    $dir = Get-PmDir
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $base = ('{0}_{1}_{2}_{3}' -f ($acr -replace '[^\w]', ''), ($mno -replace '[^\w]', ''), ($meta.ChecklistNo -replace '[^\w]', ''), $meta.ChecklistDate)
    $jsonPath = Join-Path $dir ($base + '.json')
    Write-JsonFile $jsonPath ([ordered]@{ Meta = $meta; Tasks = @($parsed.Tasks) })
    Write-TextFileUtf8 (Join-Path $dir ($base + '.html')) (ConvertTo-EmarsChecklistHtml $meta $parsed.Tasks)
    # refresh cache
    $script:state.Remove('pmMachines')
    $machine2 = Import-PmChecklistFromFile $jsonPath
    Write-Log ("Fetched PM from eMARS: {0} checklist {1} ({2} tasks)" -f $machine2.machineId, $meta.ChecklistNo, @($parsed.Tasks).Count)
    return $machine2
}

# --- work order search (em_getWOData applet) ---
function Parse-WoSearchResponse {
    param([string]$Content, [string]$FilterMode = 'Due', [string]$WindowFrom = '', [string]$WindowTo = '', [int]$MaxRows = 3000)
    $out = New-Object System.Collections.Generic.List[object]
    if (-not $Content.Trim()) { return $out.ToArray() }
    $rowParams = New-Object "System.Collections.Generic.Dictionary[int,string]"
    $headers = @()
    $rx = Get-Regex '<param\b[^>]*?(?:name\s*=\s*"([^"]+)"[^>]*?value\s*=\s*"([^"]*)"|value\s*=\s*"([^"]*)"[^>]*?name\s*=\s*"([^"]+)")'
    foreach ($m in $rx.Matches($Content)) {
        if ($m.Groups[1].Value) { $pname = $m.Groups[1].Value; $pval = $m.Groups[2].Value }
        else { $pname = $m.Groups[4].Value; $pval = $m.Groups[3].Value }
        if ($pname -match '^row(\d+)text$') { $rowParams[[int]$Matches[1]] = $pval }
        elseif ($pname -ieq 'colheadertext') { $headers = @($pval.Split(',')) }
    }
    if ($rowParams.Count -eq 0) { return $out.ToArray() }
    $headerCount = $headers.Count
    $separator = ','
    foreach ($k in @($rowParams.Keys | Sort-Object | Select-Object -First 10)) {
        $raw = [string]$rowParams[$k]
        foreach ($sep in @(',', '|', ';', '~', "`t")) {
            if (@($raw.Split($sep)).Count -ge $headerCount) { $separator = $sep; break }
        }
    }
    $idx = New-Object "System.Collections.Generic.Dictionary[string,int]"
    for ($i = 0; $i -lt $headers.Count; $i++) { $idx[$headers[$i].Trim()] = $i }
    $col = { param($names) foreach ($n in $names) { if ($idx.ContainsKey($n)) { return $idx[$n] } } return -1 }
    $colReg = & $col @('Reg No'); $colWoNo = & $col @('WO No'); $colAcro = & $col @('Acronym')
    $colEquip = & $col @('Equip No'); $colStts = & $col @('Stts'); $colCrew = & $col @('Crew')
    $colIssued = & $col @('Dt Issued'); $colDue = & $col @('Dt Due'); $colDesc = & $col @('WO Description')
    $filterCol = if ($FilterMode -eq 'Due') { $colDue } else { $colIssued }
    $winFrom = [datetime]::MinValue; $winTo = [datetime]::MaxValue
    if ($WindowFrom) { [void][datetime]::TryParse($WindowFrom, [ref]$winFrom) }
    if ($WindowTo) { [void][datetime]::TryParse($WindowTo, [ref]$winTo) }
    foreach ($rowIdx in @($rowParams.Keys | Sort-Object)) {
        $cells = @("$($rowParams[$rowIdx])".Split($separator))
        if ($cells.Count -lt 3) { continue }
        if ($WindowFrom -and $filterCol -ge 0 -and $filterCol -lt $cells.Count) {
            $dt = [datetime]::MinValue
            if (-not $cells[$filterCol] -or -not [datetime]::TryParse($cells[$filterCol], [ref]$dt)) { continue }
            if ($dt -lt $winFrom -or $dt -gt $winTo) { continue }
        }
        $woPtr = ''
        if ($cells.Count -ge 15 -and $cells[14].Trim() -match '^[A-Za-z0-9+/=]{10,}$') { $woPtr = $cells[14].Trim() }
        if (-not $woPtr) {
            for ($i = $cells.Count - 1; $i -ge 11; $i--) {
                if ($cells[$i].Trim() -match '^[A-Za-z0-9+/=]{15,}$') { $woPtr = $cells[$i].Trim(); break }
            }
        }
        $get = { param($c) if ($c -ge 0 -and $c -lt $cells.Count) { $cells[$c].Trim() } else { '' } }
        $out.Add([pscustomobject]@{
            woPtr = $woPtr; registerNo = (& $get $colReg); workOrderNo = (& $get $colWoNo)
            acronym = (& $get $colAcro); equipment = (& $get $colEquip); status = (& $get $colStts)
            crew = (& $get $colCrew); dateIssued = (& $get $colIssued); dueDate = (& $get $colDue)
            description = (& $get $colDesc)
        })
        if ($MaxRows -gt 0 -and $out.Count -ge $MaxRows) { break }
    }
    return $out.ToArray()
}
function Get-EmarsWorkOrders {
    param([string]$Status = 'E', [string]$Register = '', [string]$WoNo = '', [string]$FilterMode = 'Due', [string]$From = '', [string]$To = '')
    $site = Get-EmarsSetting 'EmarsSite'
    if (-not $site) { throw 'eMARS Site ID is not configured. Set it under Settings → Work Tracking.' }
    $url = (Get-EmarsBase) + ('/em_work_pkg.em_getWOData?pSite={0}&pWOStatus={1}&pRegNo={2}&pWONo={3}' -f $site, $Status, $Register, $WoNo)
    $content = Invoke-PmHttpGet -Url $url -TimeoutSec 120
    return (Parse-WoSearchResponse -Content $content -FilterMode $FilterMode -WindowFrom $From -WindowTo $To)
}
$script:woFieldOrder = @('wo_no', 'reg_no', 'subsite_id', 'standing_flag', 'wo_status', 'acronym', 'equip_no', 'class_code', 'wo_desc', 'work_code', 'priority_code', 'crew_id', 'dept_code', 'project_id', 'whep_fac_id', 'date_issued', 'date_due', 'date_closed', 'est_hours', 'hours_to_date', 'wo_comment', 'past_due_reason_code', 'modification_no', 'react_id', 'cm_active', 'create_user', 'create_date', 'mod_user', 'mod_date', 'wo_ptr')
function Get-EmarsWoDetailFields([string]$woPtr, [string]$woNo) {
    if (-not $woPtr) { return $null }
    $site = Get-EmarsSetting 'EmarsSite'
    $rows = Invoke-EmarsXmlGet -Proc 'em_work_pkg.em_getWO' -Query ("p_rowid={0}&pSiteID={1}" -f $woPtr, $site) -Label ('Work order ' + $woNo)
    if ($rows.Count -eq 0) { throw 'No record returned for this work order.' }
    $fields = New-Object "System.Collections.Generic.Dictionary[string,string]"
    foreach ($child in @($rows[0].ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })) {
        $fields[$child.Name.ToLowerInvariant()] = $child.InnerText.Trim()
    }
    return $fields
}

# --- sites + parts volumes (option-list pages) ---
function Parse-OptionsHtml {
    param([string]$Html, [string]$ExtraAttr = '')
    $doc = New-HtmlDocument $Html
    $options = $doc.getElementsByTagName('option')
    $out = New-Object System.Collections.Generic.List[object]
    $seen = New-Object "System.Collections.Generic.Dictionary[string,bool]"
    for ($i = 0; $i -lt $options.length; $i++) {
        $opt = $options.item($i)
        $value = ([string]$opt.getAttribute('value')).Trim()
        $text = ([string]$opt.innerText).Trim()
        if (-not $value -or -not $text) { continue }
        $extra = ''
        if ($ExtraAttr) { $extra = ([string]$opt.getAttribute($ExtraAttr)).Trim() }
        if ($ExtraAttr -and (-not $extra -or $value -ieq 'all' -or $extra -ieq 'all')) { continue }
        $key = $value + '|' + $extra
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $out.Add([pscustomobject]@{ SiteId = $value; FullName = $text; MsBookNo = $value; Volume = $extra })
    }
    return $out.ToArray()
}
function Fetch-Sites {
    $url = ("$($script:config.WorkTracking.EmarsOrigin)".TrimEnd('/') + '/pemarsnp/nm_national_stock.stockroom_criteria')
    $html = Invoke-PmHttpGet -Url $url -TimeoutSec 45
    $rows = @(Parse-OptionsHtml $html)
    if ($rows.Count -eq 0) { throw 'No sites found in the criteria page.' }
    Write-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'sites.csv') ($rows | Select-Object @{n = 'Site ID'; e = { $_.SiteId } }, @{n = 'Full Name'; e = { $_.FullName } })
    return $rows.Count
}
function Fetch-PartsVolumes {
    $url = 'https://www1.mtsc.usps.gov/apps/mtsc/index.php'
    $html = Invoke-PmHttpGet -Url $url -TimeoutSec 45
    $rows = @(Parse-OptionsHtml -Html $html -ExtraAttr 'volno')
    if ($rows.Count -eq 0) { throw 'No parts-volumes found on the MTSC parts search page.' }
    Write-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'Parsed-Parts-Volumes.csv') ($rows | Select-Object @{n = 'MS Book No'; e = { $_.MsBookNo } }, @{n = 'Volume'; e = { $_.Volume } }, @{n = 'Full Name'; e = { $_.FullName } })
    return $rows.Count
}

# --- MTSC parts book tree + figures ---
function Get-PartsBookTreeFromWeb([string]$MsBookNo, [string]$Volume) {
    $phbk = 'https://www1.mtsc.usps.gov/apps/phbk'
    $sections = @()
    try {
        $page = Invoke-PmHttpGet -Url ("$phbk/index.php?msbookno={0}&volno={1}" -f $MsBookNo, $Volume) -TimeoutSec 40
        $sections = @(Parse-TreeHtml $page | Where-Object { $_.Number -ge 2 })
    } catch { Write-Log ("phbk index failed: " + $_.Exception.Message) }
    if ($sections.Count -eq 0) {
        $content = Invoke-PmHttpPost -Url "$phbk/content/build_Tree_sections.php" -Form @{ booknum = $MsBookNo; vol = $Volume } -TimeoutSec 40
        $sections = @(Parse-TreeHtml $content | Where-Object { $_.Number -ge 2 })
    }
    if ($sections.Count -eq 0) { throw ("No sections found for MS-{0} Vol {1}." -f $MsBookNo, $Volume) }
    $figureCount = 0
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($sec in $sections) {
        $figures = @()
        try {
            $content = Invoke-PmHttpPost -Url "$phbk/ajax/section_figures.php" -Form @{ booknum = $MsBookNo; vol = $Volume; section = $sec.Number } -TimeoutSec 40
            $figures = @(Parse-TreeHtml $content | Where-Object { $_.Kind -eq 'figure' })
        } catch { Write-Log ("Figures for section {0} failed: {1}" -f $sec.Number, $_.Exception.Message) }
        $figureCount += $figures.Count
        $out.Add([pscustomobject]@{ Number = $sec.Number; Name = $sec.Name; Figures = @($figures) })
    }
    if ($figureCount -eq 0) { throw ("No figures found for MS-{0} Vol {1}." -f $MsBookNo, $Volume) }
    Write-Log ("phbk tree: {0} sections, {1} figures" -f $sections.Count, $figureCount)
    return $out.ToArray()
}
function Parse-TreeHtml([string]$Html) {
    $out = New-Object System.Collections.Generic.List[object]
    $doc = New-HtmlDocument $Html
    $lis = $doc.getElementsByTagName('li')
    for ($i = 0; $i -lt $lis.length; $i++) {
        $li = $lis.item($i)
        $sno = ([string]$li.getAttribute('sno')).Trim()
        $figno = ([string]$li.getAttribute('figno')).Trim()
        $spans = $li.getElementsByTagName('span')
        $name = ''
        if ($spans.length -gt 0) { $name = ([string]$spans.item(0).innerText).Trim() }
        if (-not $name) { continue }
        if ($sno) {
            $out.Add([pscustomobject]@{ Kind = 'section'; Number = [int]$sno; Name = ($name -replace '^Section \d+\s+', '') })
        } elseif ($figno) {
            $out.Add([pscustomobject]@{ Kind = 'figure'; Number = 0; Figno = $figno; Name = ($name -replace '^[\w]+-\d+\s+', ''); SectionNo = [int]($figno.Split('-')[0]) })
        }
    }
    return $out.ToArray()
}
function Get-FigureUrl([string]$MsBookNo, [string]$Volume, [string]$SectionNo, [string]$Figno) {
    return ('https://www1.mtsc.usps.gov/apps/phbk/content/printfigandtable.php?msbookno={0}&volno={1}&secno={2}&figno={3}&viewerflag=d&layout=L11' -f $MsBookNo, $Volume, $SectionNo, $Figno)
}
function Parse-FigureHtml([string]$Html) {
    $doc = New-HtmlDocument $Html
    $tables = $doc.getElementsByTagName('table')
    $target = $null
    for ($i = 0; $i -lt $tables.length; $i++) {
        $t = $tables.item($i)
        $html2 = [string]$t.outerHTML
        if ($html2 -match '<table[^>]*border\s*=\s*"?1"?[^>]*cols\s*=\s*"?5"?[^>]*bordercolor\s*=\s*"?#?808080"?[^>]*>' -or $html2 -match '<table[^>]*bordercolor\s*=\s*"?#?808080"?[^>]*cols\s*=\s*"?5"?[^>]*>' -or $html2 -match '<table[^>]*cols\s*=\s*"?5"?[^>]*>') { $target = $t; break }
    }
    if (-not $target) { throw 'Data table not found in figure HTML.' }
    $rows = $target.getElementsByTagName('tr')
    if ($rows.length -le 2) { throw 'Data table has no data rows.' }
    $out = New-Object System.Collections.Generic.List[object]
    for ($r = 2; $r -lt $rows.length; $r++) {
        $cells = @(Get-DomCells ($rows.item($r)))
        if ($cells.Count -lt 6) { continue }
        if (($cells[0] + $cells[1] + $cells[2] + $cells[3] + $cells[4] + $cells[5]) -eq '') { continue }
        $out.Add([pscustomobject]@{ No = $cells[0]; PartDescription = $cells[1]; Ref = $cells[2]; StockNo = $cells[3]; PartNo = $cells[4]; Cage = $cells[5] })
    }
    return $out.ToArray()
}

# --- parts room (stockroom_by_site MAIN rows) ---
function Parse-PartsRoomHtml([string]$Html) {
    if (-not $Html.Trim()) { throw 'HTML content is empty or null.' }
    $doc = New-HtmlDocument $Html
    $out = New-Object System.Collections.Generic.List[object]
    $trs = $doc.getElementsByTagName('tr')
    for ($i = 0; $i -lt $trs.length; $i++) {
        $tr = $trs.item($i)
        $cls = ([string]$tr.className).ToUpperInvariant()
        if ($cls -ne 'MAIN' -and $cls -ne 'HILITE') { continue }
        $cells = @(Get-DomCells $tr)
        if ($cells.Count -lt 6) { continue }
        $oem1 = ''; $oem2 = ''; $oem3 = ''
        $oemText = ([string]$tr.cells.item(4).innerText) -replace '\s+', ' '
        foreach ($part in $oemText.Split('OEM:')) {
            if ($part -match '^1\s+(.+)') { $oem1 = $Matches[1].Trim() }
            elseif ($part -match '^2\s+(.+)') { $oem2 = $Matches[1].Trim() }
            elseif ($part -match '^3\s+(.+)') { $oem3 = $Matches[1].Trim() }
        }
        if (-not $cells[0] -and -not $cells[1]) { continue }
        $out.Add([pscustomobject]@{
            PartNSN = $cells[0]; Description = $cells[1]
            Qty = [int](($cells[2] -replace '[^\d]', '').PadLeft(1, '0'))
            Usage13 = [int]($cells[3] -replace '[^\d]', '')
            Location = $cells[5]; Oem1 = $oem1; Oem2 = $oem2; Oem3 = $oem3
        })
    }
    if ($out.Count -eq 0) { throw 'No data rows found in HTML content.' }
    return $out.ToArray()
}
function Merge-PartsRoom {
    param($existing, $incoming, [string[]]$BookCols)
    $dict = New-Object "System.Collections.Generic.Dictionary[string,object]"
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in @($existing)) { $list.Add($r); if ($r.'Part (NSN)') { $dict["$($r.'Part (NSN)')"] = $r } }
    $incomingSet = New-Object "System.Collections.Generic.Dictionary[string,bool]"
    foreach ($r in @($incoming)) { if ($r.PartNSN) { $incomingSet["$($r.PartNSN)"] = $true } }
    $stats = [pscustomobject]@{ Updated = 0; Added = 0; Removed = 0 }
    foreach ($r in @($incoming)) {
        if (-not $r.PartNSN) { continue }
        if ($dict.ContainsKey($r.PartNSN)) {
            $ex = $dict[$r.PartNSN]
            $changed = $false
            if ("$($ex.QTY)" -ne "$($r.Qty)") { $ex.QTY = $r.Qty; $changed = $true }
            if ("$($ex.Location)" -ne "$($r.Location)") { $ex.Location = $r.Location; $changed = $true }
            $ex.'13 Period Usage' = $r.Usage13
            $ex.Description = $r.Description
            if ($changed) { $stats.Updated++ }
            if (-not $ex.'OEM 1' -and $r.Oem1) { $ex.'OEM 1' = $r.Oem1 }
            if (-not $ex.'OEM 2' -and $r.Oem2) { $ex.'OEM 2' = $r.Oem2 }
            if (-not $ex.'OEM 3' -and $r.Oem3) { $ex.'OEM 3' = $r.Oem3 }
        } else {
            $new = [pscustomobject]@{
                'Part (NSN)' = $r.PartNSN; Description = $r.Description; QTY = $r.Qty
                '13 Period Usage' = $r.Usage13; Location = $r.Location
                'OEM 1' = $r.Oem1; 'OEM 2' = $r.Oem2; 'OEM 3' = $r.Oem3
            }
            foreach ($c in $BookCols) { $new | Add-Member -NotePropertyName $c -NotePropertyValue '' }
            $list.Add($new); $dict[$r.PartNSN] = $new; $stats.Added++
        }
    }
    foreach ($ex in $list) {
        if ($ex.'Part (NSN)' -and -not $incomingSet.ContainsKey("$($ex.'Part (NSN)')") -and "$($ex.QTY)" -ne '0') {
            $ex.QTY = 0; $ex.Location = 'Not in current inventory'; $stats.Removed++
        }
    }
    return [pscustomobject]@{ Rows = @($list.ToArray()); Stats = $stats }
}
function Get-PartsRoomCsvPath([string]$siteName) {
    $dir = $script:config.PartsRoomDirectory
    $files = @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File -ErrorAction SilentlyContinue)
    if ($files.Count -eq 1) { return $files[0].FullName }
    return (Join-Path $dir ($siteName + '.csv'))
}
function Update-PartsRoomFromUrl {
    param([string]$SiteId, [string]$SiteName, [string]$TargetCsvPath)
    $url = ("$($script:config.WorkTracking.EmarsOrigin)".TrimEnd('/') + '/pemarsnp/nm_national_stock.stockroom_by_site?p_site_id={0}&p_search_type=DESC&p_search_string=&p_boh_radio=-1' -f $SiteId)
    $html = Invoke-PmHttpGet -Url $url -TimeoutSec 90
    $incoming = @(Parse-PartsRoomHtml $html)
    $existing = @(Read-CsvRows $TargetCsvPath)
    $bookCols = @()
    if ($existing.Count -gt 0) {
        foreach ($p in Get-PropertyNames $existing[0]) {
            if ($p -notin @('Part (NSN)', 'Description', 'QTY', '13 Period Usage', 'Location', 'OEM 1', 'OEM 2', 'OEM 3', 'Changed Part (NSN)')) { $bookCols += $p }
        }
    }
    $merged = Merge-PartsRoom -existing $existing -incoming $incoming -BookCols $bookCols
    Write-CsvRows $TargetCsvPath $merged.Rows
    $script:state.Remove('searchIndex')
    Write-Log ("Parts room {0}: {1} updated, {2} new, {3} removed" -f $SiteName, $merged.Stats.Updated, $merged.Stats.Added, $merged.Stats.Removed)
    return $merged.Stats
}
function Update-SameDayPartsRooms {
    $dir = Join-Path $script:config.PartsRoomDirectory 'Same Day Parts Room'
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $summary = New-Object System.Collections.Generic.List[string]
    foreach ($site in @($script:config.SameDayPartsRooms)) {
        $csvPath = Join-Path $dir ($site.FullName + '.csv')
        try {
            $stats = Update-PartsRoomFromUrl -SiteId $site.SiteID -SiteName $site.FullName -TargetCsvPath $csvPath
            $summary.Add(("Same Day - {0}: {1} updated, {2} new, {3} removed" -f $site.FullName, $stats.Updated, $stats.Added, $stats.Removed))
        } catch { $summary.Add(("Same Day - {0}: FAILED ({1})" -f $site.FullName, $_.Exception.Message)) }
    }
    return ($summary -join "`n")
}
function Update-AllFiles {
    $summary = New-Object System.Collections.Generic.List[string]
    $summary.Add((Update-SameDayPartsRooms))
    # local parts room (single CSV in the parts room folder)
    $files = @(Get-ChildItem -LiteralPath $script:config.PartsRoomDirectory -Filter '*.csv' -File -ErrorAction SilentlyContinue)
    if ($files.Count -eq 1) {
        $name = $files[0].BaseName
        $site = @(Read-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'sites.csv') | Where-Object { "$($_.'Full Name')" -eq $name }) | Select-Object -First 1
        if ($site) {
            try {
                $stats = Update-PartsRoomFromUrl -SiteId $site.'Site ID' -SiteName $name -TargetCsvPath $files[0].FullName
                $summary.Add(("Local Parts Room - {0}: {1} updated, {2} new, {3} removed" -f $name, $stats.Updated, $stats.Added, $stats.Removed))
            } catch { $summary.Add(("Local Parts Room - {0}: FAILED ({1})" -f $name, $_.Exception.Message)) }
        } else { $summary.Add(("Local Parts Room - {0}: site not found in Sites.csv" -f $name)) }
    } else { $summary.Add('Local Parts Room: skipped (need exactly one CSV in Parts Room)') }
    $res = Update-BooksFromPartsRoom
    $summary.Add(("Parts Books: {0} part(s) updated" -f $res.TotalParts))
    return ($summary -join "`n")
}

# ==============================================================================
# Books - section merge + excel build
# ==============================================================================
function Get-BookSectionsPath($book) {
    if (-not $book -or -not $book.VolumesToUrlCsvPath) { return '' }
    return ([System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName("$($book.VolumesToUrlCsvPath)"), 'CombinedSections'))
}
function Update-BooksFromPartsRoom {
    # matches every CombinedSections/Section N.csv against the parts room CSV
    # and stamps QTY/Location (+ book refs back into the parts room)
    $localCsv = Get-PartsRoomCsvPath 'PartsRoom'
    $local = @(Read-CsvRows $localCsv)
    $nsnDict = New-Object "System.Collections.Generic.Dictionary[string,object]"; $oemDict = New-Object "System.Collections.Generic.Dictionary[string,object]"
    foreach ($p in $local) {
        if ($p.'Part (NSN)') { $nsnDict["$($p.'Part (NSN)')"] = $p }
        foreach ($oem in @($p.'OEM 1', $p.'OEM 2', $p.'OEM 3')) {
            $no = ("$oem" -replace '[.\-/\s]', '').ToUpperInvariant()
            if ($no -and -not $oemDict.ContainsKey($no)) { $oemDict[$no] = $p }
        }
    }
    $totalParts = 0; $sections = New-Object System.Collections.Generic.List[string]
    foreach ($bookName in Get-PropertyNames $script:config.Books) {
        $book = $script:config.Books.$bookName
        $dir = Get-BookSectionsPath $book
        if (-not (Test-Path $dir)) { continue }
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File)) {
            $rows = Read-CsvRows $f.FullName
            $changed = 0
            foreach ($row in $rows) {
                $stock = "$($row.'STOCK NO.')".Trim(); $part = "$($row.'PART NO.')".Trim()
                $match = $null
                if ($stock -and $stock -ne 'NSL' -and $nsnDict.ContainsKey($stock)) { $match = $nsnDict[$stock] }
                elseif ($part) { $no = ($part -replace '[.\-/\s]', '').ToUpperInvariant(); if ($oemDict.ContainsKey($no)) { $match = $oemDict[$no] } }
                if ($match) {
                    if ("$($row.QTY)" -ne "$($match.QTY)" -or "$($row.Location)" -ne "$($match.Location)") {
                        $row.QTY = $match.QTY; $row.Location = $match.Location; $changed++
                    }
                    $fig = "$($row.'REF.')" -replace '\.csv$', ''
                    if ($fig) {
                        $refs = "$($match.$bookName)".Trim()
                        if ($refs -and $refs -notmatch [regex]::Escape($fig)) { $match.$bookName = $refs + ' | ' + $fig }
                        elseif (-not $refs) { $match.$bookName = $fig }
                    }
                } elseif ("$($row.QTY)" -ne '0' -or "$($row.Location)" -ne 'Not in current inventory') {
                    $row.QTY = 0; $row.Location = 'Not in current inventory'; $changed++
                }
            }
            if ($changed) {
                Write-CsvRows $f.FullName $rows
                $sections.Add(($bookName + ' / ' + $f.BaseName))
                $totalParts += $changed
            }
        }
    }
    if ($totalParts -gt 0) { Write-CsvRows $localCsv $local; $script:state.Remove('searchIndex') }
    return [pscustomobject]@{ TotalParts = $totalParts; Sections = @($sections.ToArray()) }
}
function Build-BookFromTree {
    param([string]$BookName, [string]$MsBookNo, [string]$Volume, $tree)
    $bookDir = Join-Path $script:config.PartsBooksDirectory $BookName
    $csvDir = Join-Path $bookDir 'HTML and CSV Files'
    $combDir = Join-Path $bookDir 'CombinedSections'
    foreach ($d in @($bookDir, $csvDir, $combDir)) { if (-not (Test-Path $d)) { [void](New-Item -ItemType Directory -Path $d -Force) } }
    $volRows = New-Object System.Collections.Generic.List[object]
    $sectionNames = New-Object System.Collections.Generic.List[string]
    foreach ($sec in @($tree)) {
        $sectionNames.Add('Section {0} {1}' -f $sec.Number, $sec.Name)
        foreach ($fig in @($sec.Figures)) {
            $volRows.Add([pscustomobject]@{ 'Figure No.' = $fig.Figno; Name = $fig.Name; 'Section No.' = $sec.Number; 'MS Book No' = $MsBookNo; Volume = $Volume; URL = (Get-FigureUrl $MsBookNo $Volume $sec.Number $fig.Figno) })
        }
    }
    Write-CsvRows (Join-Path $bookDir 'Volumes-to-URL.csv') $volRows
    Write-TextFileUtf8 (Join-Path $bookDir 'SectionNames.txt') (($sectionNames.ToArray()) -join "`r`n")
    # download + convert every figure, group into section CSVs
    $local = @(Read-CsvRows (Get-PartsRoomCsvPath 'PartsRoom'))
    $nsnDict = New-Object "System.Collections.Generic.Dictionary[string,object]"; $oemDict = New-Object "System.Collections.Generic.Dictionary[string,object]"
    foreach ($p in $local) {
        if ($p.'Part (NSN)') { $nsnDict["$($p.'Part (NSN)')"] = $p }
        foreach ($oem in @($p.'OEM 1', $p.'OEM 2', $p.'OEM 3')) {
            $no = ("$oem" -replace '[.\-/\s]', '').ToUpperInvariant()
            if ($no -and -not $oemDict.ContainsKey($no)) { $oemDict[$no] = $p }
        }
    }
    $totalFigs = 0; $totalRows = 0
    foreach ($sec in @($tree)) {
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($fig in @($sec.Figures)) {
            $totalFigs++
            try {
                $html = Invoke-PmHttpGet -Url (Get-FigureUrl $MsBookNo $Volume $sec.Number $fig.Figno) -TimeoutSec 60
                Write-TextFileUtf8 (Join-Path $csvDir ('Figure {0}.html' -f $fig.Figno)) $html
                $figRows = @(Parse-FigureHtml $html)
                $figCsv = $figRows | Select-Object @{n = 'NO.'; e = { $_.No } }, @{n = 'PART DESCRIPTION'; e = { $_.PartDescription } }, @{n = 'REF.'; e = { ('Figure {0}.csv' -f $fig.Figno) } }, @{n = 'STOCK NO.'; e = { $_.StockNo } }, @{n = 'PART NO.'; e = { $_.PartNo } }, @{n = 'CAGE'; e = { $_.Cage } }
                Write-CsvRows (Join-Path $csvDir ('Figure {0}.csv' -f $fig.Figno)) @($figCsv)
                foreach ($r in @($figCsv)) {
                    $stock = "$($r.'STOCK NO.')".Trim(); $part = "$($r.'PART NO.')".Trim()
                    $match = $null
                    if ($stock -and $stock -ne 'NSL' -and $nsnDict.ContainsKey($stock)) { $match = $nsnDict[$stock] }
                    elseif ($part) { $no = ($part -replace '[.\-/\s]', '').ToUpperInvariant(); if ($oemDict.ContainsKey($no)) { $match = $oemDict[$no] } }
                    $qty = 0; $loc = 'Not Stocked Locally'
                    if ($match) {
                        $qty = $match.QTY; $loc = $match.Location
                        $refs = "$($match.$BookName)".Trim()
                        $figRef = 'Figure {0}' -f $fig.Figno
                        if ($refs -and $refs -notmatch [regex]::Escape($figRef)) { $match.$BookName = $refs + ' | ' + $figRef }
                        elseif (-not $refs) { $match.$BookName = $figRef }
                    }
                    $rows.Add([pscustomobject]@{ 'NO.' = $r.'NO.'; 'STOCK NO.' = $r.'STOCK NO.'; 'PART DESCRIPTION' = $r.'PART DESCRIPTION'; 'PART NO.' = $r.'PART NO.'; 'REF.' = $r.'REF.'; QTY = $qty; Location = $loc; CAGE = $r.CAGE })
                    $totalRows++
                }
                Write-Log ("Figure {0}: {1} rows" -f $fig.Figno, @($figCsv).Count)
            } catch { Write-Log ("Figure {0} failed: {1}" -f $fig.Figno, $_.Exception.Message) }
        }
        Write-CsvRows (Join-Path $combDir ('Section {0}.csv' -f $sec.Number)) @($rows.ToArray())
    }
    Write-CsvRows (Get-PartsRoomCsvPath 'PartsRoom') $local
    # register in config
    if (-not (Get-PropertyNames $script:config.Books -contains $BookName)) {
        $script:config.Books | Add-Member -NotePropertyName $BookName -NotePropertyValue ([ordered]@{ VolumesToUrlCsvPath = (Join-Path $bookDir 'Volumes-to-URL.csv'); SectionNamesCsvPath = (Join-Path $bookDir 'SectionNames.txt') })
    }
    Save-Config
    $script:state.Remove('searchIndex')
    Write-Log ("Book {0}: {1} figures, {2} rows" -f $BookName, $totalFigs, $totalRows)
    return [pscustomobject]@{ Figures = $totalFigs; Rows = $totalRows; BookDir = $bookDir }
}
function New-BookExcel {
    # builds the section workbook with figure hyperlinks (same output as the original)
    param([string]$BookName)
    $book = $script:config.Books.$BookName
    $combDir = Get-BookSectionsPath $book
    $xlsxPath = Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) ($BookName + '.xlsx')
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    try {
        $wb = $excel.Workbooks.Add()
        $first = $true
        foreach ($f in @(Get-ChildItem -LiteralPath $combDir -Filter '*.csv' -File | Sort-Object { [int]([regex]::Match($_.Name, '(\d+)').Groups[1].Value) })) {
            $ws = if ($first) { $wb.Worksheets.Item(1) } else { $wb.Worksheets.Add() }
            $first = $false
            $ws.Name = ($f.BaseName.Substring(0, [Math]::Min(31, $f.BaseName.Length)))
            $rows = Read-CsvRows $f.FullName
            $table = @()
            $table += ,@('NO.', 'STOCK NO.', 'PART DESCRIPTION', 'PART NO.', 'REF.', 'QTY', 'LOCATION', 'CAGE')
            foreach ($r in $rows) { $table += ,@("$($r.'NO.')", "$($r.'STOCK NO.')", "$($r.'PART DESCRIPTION')", "$($r.'PART NO.')", "$($r.'REF.')", "$($r.QTY)", "$($r.Location)", "$($r.CAGE)") }
            $rng = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($table.Count, 8))
            $rng.Value2 = $table
            $hdr = $ws.Range('A1:H1'); $hdr.Font.Bold = $true; $hdr.Interior.Color = 12369084
            $ws.Columns.Item('A').ColumnWidth = 8; $ws.Columns.Item('B').ColumnWidth = 18
            $ws.Columns.Item('C').ColumnWidth = 46; $ws.Columns.Item('D').ColumnWidth = 22
            $ws.Columns.Item('E').ColumnWidth = 16; $ws.Columns.Item('F').ColumnWidth = 7
            $ws.Columns.Item('G').ColumnWidth = 22; $ws.Columns.Item('H').ColumnWidth = 10
            # hyperlinks on REF. cells -> Figure files
            for ($i = 2; $i -le $table.Count; $i++) {
                $ref = "$($ws.Cells.Item($i, 5).Value2)"
                if ($ref -match '^Figure\s+(.+)$') {
                    $figFile = Join-Path (Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) 'HTML and CSV Files') ($ref + '.html')
                    if (Test-Path $figFile) { [void]$ws.Hyperlinks.Add($ws.Cells.Item($i, 5), $figFile) }
                }
            }
            $ws.Rows.Item(1).Font.Color = 16777215
        }
        $wb.SaveAs($xlsxPath, 51)
        $wb.Close($false)
        Write-Log ("Built book workbook: {0}" -f $xlsxPath)
    } finally {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    return $xlsxPath
}
function Repair-BookFigureHyperlinks([string]$BookName) {
    $book = $script:config.Books.$BookName
    $xlsxPath = Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) ($BookName + '.xlsx')
    if (-not (Test-Path $xlsxPath)) { return }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    try {
        $wb = $excel.Workbooks.Open($xlsxPath)
        foreach ($ws in $wb.Worksheets) {
            $last = $ws.UsedRange.Rows.Count
            for ($i = 2; $i -le $last; $i++) {
                $ref = "$($ws.Cells.Item($i, 5).Value2)"
                if ($ref -match '^Figure\s+(.+)$') {
                    $figFile = Join-Path (Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) 'HTML and CSV Files') ($ref + '.html')
                    if (Test-Path $figFile) {
                        $existing = $ws.Cells.Item($i, 5).Hyperlinks.Count
                        if ($existing -gt 0) { $ws.Cells.Item($i, 5).Hyperlinks.Item(1).Address = $figFile }
                        else { [void]$ws.Hyperlinks.Add($ws.Cells.Item($i, 5), $figFile) }
                    }
                }
            }
        }
        $wb.Save(); $wb.Close($false)
    } finally {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    Write-Log ("Repaired figure hyperlinks for {0}" -f $BookName)
}

# ==============================================================================
# eDAC worksheet parsing (DOM)
# ==============================================================================
function Find-EdacDates([string]$Html) {
    $dates = New-Object System.Collections.Generic.List[string]
    $rx = Get-Regex 'Scheduled Date:\s*</TH>\s*<TD[^>]*>\s*(\d{2}-[A-Z]{3}-\d{2})'
    foreach ($m in $rx.Matches($Html)) {
        $v = $m.Groups[1].Value.Trim().ToUpperInvariant()
        if ($v -and -not $dates.Contains($v)) { $dates.Add($v) }
    }
    return $dates.ToArray()
}
function Parse-EdacHtml([string]$Html, [string]$TargetDate) {
    $doc = New-HtmlDocument $Html
    $trs = $doc.getElementsByTagName('tr')
    $out = New-Object System.Collections.Generic.List[object]
    $inTarget = $false
    $lastWasDataRow = $false
    for ($i = 0; $i -lt $trs.length; $i++) {
        $tr = $trs.item($i)
        $text = ((($tr.innerText) -replace '\s+', ' ')).Trim()
        if (-not $text) { $lastWasDataRow = $false; continue }
        if ($text -match 'Scheduled Date\s*:') {
            $inTarget = $text.Contains($TargetDate)
            $lastWasDataRow = $false
            continue
        }
        if (-not $inTarget) { continue }
        if ($text -match 'PM Description\s*:\s*(.+)$') {
            if ($lastWasDataRow -and $out.Count -gt 0) { $out[$out.Count - 1].PmDescription = $Matches[1].Trim() }
            $lastWasDataRow = $false
            continue
        }
        $cells = @(Get-DomCells $tr)
        if ($cells.Count -lt 10) { $lastWasDataRow = $false; continue }
        if ($cells[0] -notin @('W', 'A', 'B')) { $lastWasDataRow = $false; continue }
        $acr = $cells[3]; $cls = ''
        if ($cells[3] -match '^([^-]+)-?(.*)$') { $acr = $Matches[1].Trim(); $cls = $Matches[2].Trim() }
        $est = 0.0
        if ($cells[10] -match '[\d.]+') { $est = [double]$Matches[0] }
        $desc = $cells[9]
        $cn = ''
        if ($desc -match 'Checklist No\.:\s*(\d+)') { $cn = $Matches[1] }
        $out.Add([pscustomobject]@{
            RowType = $cells[0]; WorkOrderNo = $cells[1]; WorkCode = $cells[2]
            Acronym = $acr; ClassCode = $cls; Equipment = $cells[4]; Route = $cells[5]
            Frequency = $cells[6]; Priority = $cells[7]; DueDate = $cells[8]
            Description = $desc; ChecklistNo = $cn; EstimatedHrs = $est; PmDescription = ''
        })
        $lastWasDataRow = $true
    }
    return $out.ToArray()
}
function New-WorksheetFromHtml([string]$Html, [string]$Source) {
    $dates = @(Find-EdacDates $Html)
    if ($dates.Count -eq 0) { throw "No 'Scheduled Date' sections found in the HTML." }
    $saved = New-Object System.Collections.Generic.List[object]
    foreach ($target in $dates) {
        $d = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($target, 'dd-MMM-yy', $null, 'None', [ref]$d)) { continue }
        $rows = @(Parse-EdacHtml $Html $target)
        $dateKey = $d.ToString('yyyy-MM-dd')
        $ws = [pscustomobject]@{ Date = $dateKey; FetchedAt = (Get-Date).ToString('o'); Source = $Source; Rows = $rows }
        Sync-WorksheetActualTimes $ws $dateKey
        [void](Update-StandingCacheFromWorksheet $ws $dateKey)
        Sync-WorksheetJobHours $ws $dateKey
        Add-WorksheetPlaceholders $ws $dateKey
        Save-Worksheet $dateKey $ws
        [void](Import-WorksheetJobsToJobLog $ws $dateKey)
        $saved.Add([pscustomobject]@{ Date = $dateKey; Rows = $rows.Count })
        Write-Log ("eDAC {0} -> {1} row(s)" -f $target, $rows.Count)
    }
    return $saved.ToArray()
}

# ==============================================================================
# PM checklist HTML parsing (paste import)
# ==============================================================================
function Parse-PmChecklistHtml([string]$Html) {
    if (-not $Html.Trim()) { throw 'No HTML provided.' }
    $doc = New-HtmlDocument $Html
    $trs = $doc.getElementsByTagName('tr')
    $meta = [ordered]@{ ChecklistNo = ''; Skills = ''; GeneratedOn = ''; WorkCode = ''; Acronym = ''; ClassCode = ''; IdNumber = ''; Type = ''; EquipmentNo = ''; SiteName = ''; ChecklistDate = ''; EstOpenHours = 0; EstDueTodayHours = 0 }
    for ($i = 0; $i -lt $trs.length; $i++) {
        $text = (((($trs.item($i)).innerText) -replace '\s+', ' ')).Trim()
        if ($text.Contains('Equipment Acronym') -and $i + 1 -lt $trs.length) {
            $cells = @(Get-DomCells ($trs.item($i + 1)) 'th')
            if ($cells.Count -lt 5) { $cells = @(Get-DomCells ($trs.item($i + 1))) }
            if ($cells.Count -ge 5) { $meta.WorkCode = $cells[0]; $meta.Acronym = $cells[1]; $meta.ClassCode = $cells[2]; $meta.IdNumber = $cells[3]; $meta.Type = $cells[4] }
        }
        if ($text.Contains('Site Name') -and $i + 1 -lt $trs.length) {
            $cells = @(Get-DomCells ($trs.item($i + 1)) 'th')
            if ($cells.Count -lt 3) { $cells = @(Get-DomCells ($trs.item($i + 1))) }
            if ($cells.Count -ge 3) { $meta.EquipmentNo = $cells[0]; $meta.SiteName = $cells[1]; $meta.ChecklistDate = $cells[2] }
        }
        if (-not $meta.ChecklistNo -and $text -match 'Checklist No\.\s*:\s*(\d+)') { $meta.ChecklistNo = $Matches[1] }
        if (-not $meta.Skills -and $text -match 'Skill\(s\)\s*:\s*([^,]+)') { $meta.Skills = $Matches[1].Trim() }
        if (-not $meta.GeneratedOn -and $text -match 'Time\s*:\s*([^)]+?)\s*\)') { $meta.GeneratedOn = $Matches[1].Trim() }
        if ($text -match 'for All Open Tasks:\s*([\d.]+)') { $meta.EstOpenHours = [double]$Matches[1] }
        if ($text -match 'for Tasks Due Today:\s*([\d.]+)') { $meta.EstDueTodayHours = [double]$Matches[1] }
    }
    # task tables
    $tables = $doc.getElementsByTagName('table')
    $tasks = New-Object System.Collections.Generic.List[object]
    $tableIdx = 0
    for ($ti = 0; $ti -lt $tables.length; $ti++) {
        $trows = $tables.item($ti).getElementsByTagName('tr')
        if ($trows.length -lt 2) { continue }
        $hdr = (((($trows.item(0)).innerText) -replace '\s+', ' '))
        if (-not ($hdr.Contains('Item No') -and $hdr.Contains('Task Statement'))) { continue }
        $power = if ($tableIdx -eq 0) { 'Power Off' } else { 'Power On' }
        $tableIdx++
        for ($r = 1; $r -lt $trows.length; $r++) {
            $cells = @(Get-DomCells ($trows.item($r)))
            if ($cells.Count -lt 7) { continue }
            if (-not $cells[0]) { continue }
            $est = 0
            if ($cells[2] -match '[\d.]+') { $est = [int][double]$Matches[0] }
            $tasks.Add([pscustomobject]@{
                PowerState = $power; ItemNo = $cells[0]; Component = $cells[1]
                EstTimeMin = $est; MinSkillLevel = $cells[3]; BypassCode = $cells[4]
                DueDate = $cells[5]; InstructionText = ((($cells[6]) -replace '\s+', ' ')).Trim()
            })
        }
    }
    if ($tasks.Count -eq 0) { throw 'No task rows found in the HTML.' }
    return [pscustomobject]@{ Meta = [pscustomobject]$meta; Tasks = @($tasks.ToArray()) }
}
function Import-PmChecklistFromHtml([string]$Html) {
    $parsed = Parse-PmChecklistHtml $Html
    $meta = $parsed.Meta
    $dir = Get-PmDir
    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $base = ('{0}_{1}_{2}_{3}' -f ($meta.Acronym -replace '[^\w]', ''), ($meta.EquipmentNo -replace '[^\w]', ''), ($meta.ChecklistNo -replace '[^\w]', ''), (Convert-ToDateStamp $meta.ChecklistDate))
    $jsonPath = Join-Path $dir ($base + '.json')
    Write-JsonFile $jsonPath ([ordered]@{ Meta = $meta; Tasks = @($parsed.Tasks) })
    Write-TextFileUtf8 (Join-Path $dir ($base + '.html')) $Html
    $script:state.Remove('pmMachines')
    $machine = Import-PmChecklistFromFile $jsonPath
    Write-Log ("Imported PM: {0} checklist {1} ({2} tasks)" -f $machine.machineId, $meta.ChecklistNo, @($parsed.Tasks).Count)
    return $machine
}

# ==============================================================================
# Search engine (cached + indexed - same matching rules, much faster)
# ==============================================================================
function Get-PartsRoomRows {
    if (-not $script:state.ContainsKey('partsRoomRows')) {
        $script:state.partsRoomRows = @(Read-CsvRows (Get-PartsRoomCsvPath 'PartsRoom'))
    }
    return $script:state.partsRoomRows
}
function Get-SameDayRows {
    if (-not $script:state.ContainsKey('sameDayRows')) {
        $out = New-Object System.Collections.Generic.List[object]
        $dir = Join-Path $script:config.PartsRoomDirectory 'Same Day Parts Room'
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File -ErrorAction SilentlyContinue)) {
            foreach ($r in (Read-CsvRows $f.FullName)) {
                $out.Add([pscustomobject]@{ Site = $f.BaseName; Row = $r })
            }
        }
        $script:state.sameDayRows = @($out.ToArray())
    }
    return $script:state.sameDayRows
}
function Get-BookRows {
    if (-not $script:state.ContainsKey('bookRows')) {
        $out = New-Object System.Collections.Generic.List[object]
        foreach ($bookName in Get-PropertyNames $script:config.Books) {
            $book = $script:config.Books.$bookName
            $dir = Get-BookSectionsPath $book
            if (-not (Test-Path $dir)) { continue }
            foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File)) {
                foreach ($r in (Read-CsvRows $f.FullName)) {
                    $out.Add([pscustomobject]@{ Book = $bookName; Section = $f.BaseName; Row = $r })
                }
            }
        }
        $script:state.bookRows = @($out.ToArray())
    }
    return $script:state.bookRows
}
function Build-SearchIndex {
    $refs = New-Object System.Collections.Generic.List[object]
    $nsnMap = New-Object "System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]"
    $oemMap = New-Object "System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]"
    $tokenMap = New-Object "System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]"
    $addNsn = { param($key, $idx) if ($key -and -not $nsnMap.ContainsKey($key)) { $nsnMap[$key] = New-Object System.Collections.Generic.List[object] }; if ($key) { $nsnMap[$key].Add($idx) } }
    $addOem = { param($key, $idx) if ($key -and -not $oemMap.ContainsKey($key)) { $oemMap[$key] = New-Object System.Collections.Generic.List[object] }; if ($key) { $oemMap[$key].Add($idx) } }
    $addTokens = { param($text, $idx) foreach ($t in @(("$text" -replace '[^A-Za-z0-9]', ' ').ToLowerInvariant().Split(' ') | Where-Object { $_ })) { if (-not $tokenMap.ContainsKey($t)) { $tokenMap[$t] = New-Object System.Collections.Generic.List[object] }; $tokenMap[$t].Add($idx) } }
    foreach ($r in Get-PartsRoomRows) {
        $idx = $refs.Count
        $refs.Add([pscustomobject]@{ T = 'a'; Row = $r })
        & $addNsn ("$($r.'Part (NSN)')" -replace '[^0-9]', '') $idx
        foreach ($oem in @($r.'OEM 1', $r.'OEM 2', $r.'OEM 3')) { & $addOem (("$oem" -replace '[.\-/\s]', '').ToUpperInvariant()) $idx }
        & $addTokens $r.Description $idx
    }
    foreach ($sd in Get-SameDayRows) {
        $idx = $refs.Count
        $refs.Add([pscustomobject]@{ T = 's'; Row = $sd.Row; Site = $sd.Site })
        & $addNsn ("$($sd.Row.'Part (NSN)')" -replace '[^0-9]', '') $idx
        foreach ($oem in @($sd.Row.'OEM 1', $sd.Row.'OEM 2', $sd.Row.'OEM 3')) { & $addOem (("$oem" -replace '[.\-/\s]', '').ToUpperInvariant()) $idx }
        & $addTokens $sd.Row.Description $idx
    }
    foreach ($b in Get-BookRows) {
        $idx = $refs.Count
        $refs.Add([pscustomobject]@{ T = 'x'; Row = $b.Row; Book = $b.Book; Section = $b.Section })
        & $addNsn ("$($b.Row.'STOCK NO.')" -replace '[^0-9]', '') $idx
        & $addOem (("$($b.Row.'PART NO.')" -replace '[.\-/\s]', '').ToUpperInvariant()) $idx
        & $addTokens $b.Row.'PART DESCRIPTION' $idx
    }
    $script:state.searchIndex = [pscustomobject]@{ Refs = @($refs.ToArray()); NsnMap = $nsnMap; OemMap = $oemMap; TokenMap = $tokenMap }
}
function Get-SearchIndex {
    if (-not $script:state.ContainsKey('searchIndex')) { Build-SearchIndex }
    return $script:state.searchIndex
}
function Search-Parts {
    param([string]$Nsn = '', [string]$Oem = '', [string]$Description = '', [string]$Book = '', [string]$Section = '', [switch]$StockedOnly)
    $out = [pscustomobject]@{ Availability = @(); SameDay = @(); CrossRef = @() }
    $nsnCleaned = ($Nsn -replace '[^0-9*]', '')
    $oemCleaned = ($Oem -replace '[^A-Za-z0-9*]', '').ToUpperInvariant()
    $tokens = @(($Description -replace '[^A-Za-z0-9]', ' ').ToLowerInvariant().Split(' ') | Where-Object { $_ })
    $dead = (($Nsn -and -not $nsnCleaned) -or ($Oem -and -not $oemCleaned))
    if ($dead) { return $out }
    $index = Get-SearchIndex
    # candidate merge (script-scoped - PS scriptblocks are not closures)
    $script:searchCand = $null
    function Merge-SearchHits($hits) {
        if ($null -eq $script:searchCand) {
            $script:searchCand = New-Object "System.Collections.Generic.Dictionary[int,bool]"
            foreach ($x in $hits) { $script:searchCand[$x] = $true }
        } else {
            $next = New-Object "System.Collections.Generic.Dictionary[int,bool]"
            foreach ($x in $hits) { if ($script:searchCand.ContainsKey($x)) { $next[$x] = $true } }
            $script:searchCand = $next
        }
    }
    if ($nsnCleaned) {
        $re = ('^' + [regex]::Escape($nsnCleaned).Replace('\*', '.*') + '$')
        $hits = New-Object System.Collections.Generic.List[object]
        if ($nsnCleaned -notmatch '\*' -and $index.NsnMap.ContainsKey($nsnCleaned)) { Merge-SearchHits $index.NsnMap[$nsnCleaned] }
        else { foreach ($k in $index.NsnMap.Keys) { if ($k -match $re) { foreach ($x in $index.NsnMap[$k]) { $hits.Add($x) } } }; Merge-SearchHits $hits }
    }
    if ($oemCleaned) {
        $re = ('^' + [regex]::Escape($oemCleaned).Replace('\*', '.*') + '$')
        $hits = New-Object System.Collections.Generic.List[object]
        if ($oemCleaned -notmatch '\*' -and $index.OemMap.ContainsKey($oemCleaned)) { Merge-SearchHits $index.OemMap[$oemCleaned] }
        else { foreach ($k in $index.OemMap.Keys) { if ($k -match $re) { foreach ($x in $index.OemMap[$k]) { $hits.Add($x) } } }; Merge-SearchHits $hits }
    }
    if ($tokens.Count -gt 0) {
        foreach ($t in $tokens) {
            $hits = New-Object System.Collections.Generic.List[object]
            if ($index.TokenMap.ContainsKey($t)) { foreach ($x in $index.TokenMap[$t]) { $hits.Add($x) } }
            # substring semantics: any corpus token CONTAINING t also matches
            foreach ($k in $index.TokenMap.Keys) {
                if ($k -ne $t -and $k.Length -ge $t.Length -and $k.Contains($t)) {
                    foreach ($x in $index.TokenMap[$k]) { $hits.Add($x) }
                }
            }
            Merge-SearchHits $hits
        }
    }
    $candidates = $script:searchCand
    $wantAll = ($null -eq $candidates)
    $avail = New-Object System.Collections.Generic.List[object]
    $same = New-Object System.Collections.Generic.List[object]
    $xref = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $index.Refs.Count; $i++) {
        if (-not $wantAll -and -not $candidates.ContainsKey($i)) { continue }
        $ref = $index.Refs[$i]
        if ($ref.T -eq 'a') {
            if ($StockedOnly -and [int]$ref.Row.QTY -le 0) { continue }
            $avail.Add([pscustomobject]@{ PartNumber = $ref.Row.'Part (NSN)'; Description = $ref.Row.Description; Quantity = [int]$ref.Row.QTY; Location = $ref.Row.Location; OemNumber = $ref.Row.'OEM 1'; Source = 'Local Parts Room' })
        } elseif ($ref.T -eq 's') {
            if ($StockedOnly -and [int]$ref.Row.QTY -le 0) { continue }
            $same.Add([pscustomobject]@{ PartNumber = $ref.Row.'Part (NSN)'; Description = $ref.Row.Description; Quantity = [int]$ref.Row.QTY; Location = $ref.Row.Location; OemNumber = $ref.Row.'OEM 1'; Source = ($ref.Site + ' (Same Day)') })
        } else {
            if ($Book -and $ref.Book -ne $Book) { continue }
            if ($Section -and $ref.Section -ne $Section) { continue }
            $xref.Add([pscustomobject]@{ Handbook = $ref.Book; SectionName = $ref.Section; No = $ref.Row.'NO.'; PartDescription = $ref.Row.'PART DESCRIPTION'; Ref = ("$($ref.Row.'REF.')" -replace '\.csv$', ''); StockNo = $ref.Row.'STOCK NO.'; PartNo = $ref.Row.'PART NO.'; Cage = $ref.Row.CAGE; Location = $ref.Row.Location; Qty = $ref.Row.QTY })
        }
    }
    $out.Availability = @($avail.ToArray())
    $out.SameDay = @($same.ToArray())
    $out.CrossRef = @($xref.ToArray())
    return $out
}
function Get-SearchableBooks {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($bookName in Get-PropertyNames $script:config.Books) {
        $book = $script:config.Books.$bookName
        $dir = Get-BookSectionsPath $book
        if (Test-Path $dir) { $out.Add($bookName) }
    }
    return $out.ToArray()
}
function Get-SectionsForBook([string]$bookName) {
    $book = $script:config.Books.$bookName
    if (-not $book) { return @() }
    $dir = Get-BookSectionsPath $book
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File -ErrorAction SilentlyContinue)) { $out.Add($f.BaseName) }
    return $out.ToArray()
}

# ==============================================================================
# Historian report (same output as the original)
# ==============================================================================
function Format-HistorianTableRow {
    param([string[]]$Cells, [int[]]$Widths, [string[]]$Aligns)
    $parts = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $Cells.Count; $i++) {
        $c = [string]$Cells[$i]
        if ($c.Length -gt $Widths[$i]) { $c = $c.Substring(0, [Math]::Max(0, $Widths[$i] - 3)) + '...' }
        if ($Aligns[$i] -eq 'R') { $parts.Add($c.PadLeft($Widths[$i])) } else { $parts.Add($c.PadRight($Widths[$i])) }
    }
    return ('  ' + ($parts -join '  '))
}
function Get-HistorianReportText {
    param([datetime]$From, [datetime]$To, [hashtable]$Sections, $Events)
    $W = 100
    $sb = New-Object System.Text.StringBuilder
    $add = { param($s) [void]$sb.AppendLine([string]$s) }
    $eq = '=' * $W
    & $add $eq
    $title = 'WORK TRACKING REPORT'
    $padL = [Math]::Floor(($W - $title.Length) / 2)
    & $add ((' ' * $padL) + $title + (' ' * ($W - $title.Length - $padL)))
    & $add $eq
    $tech = "$($script:config.WorkTracking.TechnicianName)".Trim(); if (-not $tech) { $tech = '(not set)' }
    & $add ('  Range:      {0}  to  {1}' -f $From.ToString('yyyy-MM-dd'), $To.ToString('yyyy-MM-dd'))
    & $add ('  Technician: {0}' -f $tech)
    & $add ('  Generated:  {0}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))
    & $add ('  Events:     {0}' -f @($Events).Count)
    & $add $eq
    & $add ''
    if ($Sections.Jobs) {
        $jobEvents = @($Events | Where-Object { "$($_.kind)" -in @('reactive', 'workorder') })
        $reactive = @($jobEvents | Where-Object { "$($_.kind)" -eq 'reactive' })
        $wos = @($jobEvents | Where-Object { "$($_.kind)" -eq 'workorder' })
        & $add '[1] JOBS'
        & $add $eq
        & $add ''
        $widths = @(10, 12, 5, 5, 5, 8, 3, 38)
        $aligns = @('L', 'L', 'L', 'L', 'R', 'L', 'R', 'L')
        $head = @('Date', 'Machine', 'Start', 'End', 'Hrs', 'WO#', 'Prt', 'Description')
        foreach ($pair in @(@{ Label = 'REACTIVE CALLS'; Items = $reactive }, @{ Label = 'WORK ORDERS'; Items = $wos })) {
            if ($pair.Items.Count -eq 0) { continue }
            & $add ('  {0} ({1})' -f $pair.Label, $pair.Items.Count)
            & $add ''
            & $add (Format-HistorianTableRow -Cells $head -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))
            $sub = 0.0
            foreach ($e in $pair.Items) {
                $job = $e.payload.job
                $h = Get-JobHours $job; if ($h -eq $null) { $h = 0 }
                $sub += $h
                $d = ''; try { $d = [datetime]::Parse($e.eventTime).ToString('yyyy-MM-dd') } catch {}
                $prt = @($job.parts).Count
                & $add (Format-HistorianTableRow -Cells @($d, $e.machineId, $job.startTime, $job.endTime, (Format-Hours $h), $job.workOrderNo, [string]$prt, $job.description) -Widths $widths -Aligns $aligns)
            }
            & $add ''
            & $add ('  Subtotal:  {0} items  ·  {1} h' -f $pair.Items.Count, (Format-Hours ([Math]::Round($sub, 2))))
            & $add ''
        }
        $tot = 0.0; foreach ($e in $jobEvents) { $h = Get-JobHours $e.payload.job; if ($h -ne $null) { $tot += $h } }
        & $add ('  JOBS TOTAL:  {0} items  ·  {1} h' -f $jobEvents.Count, (Format-Hours ([Math]::Round($tot, 2))))
        & $add ''
    }
    if ($Sections.Pm) {
        $pmEvents = @($Events | Where-Object { "$($_.kind)" -eq 'pm.checklist' })
        & $add '[2] PM CHECKLISTS'
        & $add $eq
        & $add ''
        if ($pmEvents.Count -eq 0) { & $add '  (none)'; & $add '' }
        else {
            $widths = @(10, 12, 11, 7, 7)
            $aligns = @('L', 'L', 'L', 'R', 'R')
            & $add (Format-HistorianTableRow -Cells @('Date', 'Machine', 'Checklist', 'Tasks', 'Hours') -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))
            $sub = 0.0
            foreach ($e in $pmEvents) {
                $p = $e.payload
                $tasks = @($p.selectedTasks)
                $hrs = [double]$p.totalHours
                $sub += $hrs
                $d = ''; if ($p.checklistDate) { $d = Convert-ToDateStamp $p.checklistDate }
                & $add (Format-HistorianTableRow -Cells @($d, $e.machineId, $p.checklistNo, [string]$tasks.Count, (Format-Hours $hrs)) -Widths $widths -Aligns $aligns)
                & $add ''
                foreach ($t in $tasks) {
                    $ovr = if ($t.Override) { '*' } else { ' ' }
                    & $add (Format-HistorianTableRow -Cells @(('   ' + $ovr + $t.ItemNo), $t.Component, $(if ($t.DueDate) { $t.DueDate } else { '--' }), $t.MinSkillLevel, (Format-Hours ([Math]::Round([double]$t.ActualMin / 60.0, 2))) ) -Widths @(8, 26, 12, 10, 6) -Aligns @('L', 'L', 'L', 'R', 'R'))
                }
                & $add ''
            }
            & $add ('  Subtotal:  {0} checklists  ·  {1} h' -f $pmEvents.Count, (Format-Hours ([Math]::Round($sub, 2))))
            & $add ''
        }
    }
    if ($Sections.Worksheet) {
        $wsEvents = @($Events | Where-Object { "$($_.kind)" -eq 'worksheet' })
        & $add '[3] WEEKLY WORKSHEETS'
        & $add $eq
        & $add ''
        if ($wsEvents.Count -eq 0) { & $add '  (none)'; & $add '' }
        else {
            $widths = @(10, 6, 8, 8, 8, 6)
            $aligns = @('L', 'R', 'R', 'R', 'R', 'R')
            & $add (Format-HistorianTableRow -Cells @('Date', 'Rows', 'Est', 'Act', 'Diff', 'Audit') -Widths $widths -Aligns $aligns)
            & $add ('  ' + (($widths | ForEach-Object { '-' * $_ }) -join '  '))
            $sumE = 0.0; $sumA = 0.0
            foreach ($e in $wsEvents) {
                $p = $e.payload
                $diff = [double]$p.actHours - [double]$p.estHours
                $sumE += [double]$p.estHours; $sumA += [double]$p.actHours
                & $add (Format-HistorianTableRow -Cells @($p.date, [string]$p.rowCount, (Format-Hours $p.estHours), (Format-Hours $p.actHours), ((if ($diff -ge 0) { '+' } else { '' }) + (Format-Hours $diff)), [string]$p.auditCount) -Widths $widths -Aligns $aligns)
            }
            & $add ''
            & $add ('  Subtotal:  {0} days  ·  est {1} h  ·  act {2} h' -f $wsEvents.Count, (Format-Hours ([Math]::Round($sumE, 2))), (Format-Hours ([Math]::Round($sumA, 2))))
            & $add ''
        }
    }
    & $add $eq
    $end = 'END OF REPORT'
    $padL2 = [Math]::Floor(($W - $end.Length) / 2)
    & $add ((' ' * $padL2) + $end + (' ' * ($W - $end.Length - $padL2)))
    & $add $eq
    return $sb.ToString()
}

# ==============================================================================
# UI helpers
# ==============================================================================
$script:themes = [ordered]@{
    Default = @{ Bg = '#eceff1'; Surface = '#f5f7fa'; Ink = '#2c3e50'; Muted = '#5a6473'; Accent = '#3498db'; Success = '#27ae60'; Danger = '#e74c3c'; Warn = '#f39c12'; Secondary = '#bdc3c7'; Track = '#e2e8f0'; Header = '#2c3e50'; HeaderInk = '#ffffff' }
    Dark = @{ Bg = '#1e1e1e'; Surface = '#252528'; Ink = '#e1e4e8'; Muted = '#969ca3'; Accent = '#3498db'; Success = '#27ae60'; Danger = '#e74c3c'; Warn = '#f39c12'; Secondary = '#424244'; Track = '#3c3c3e'; Header = '#161618'; HeaderInk = '#e1e4e8' }
    Postal = @{ Bg = '#e8ecf2'; Surface = '#f0f3f7'; Ink = '#1b2b40'; Muted = '#606e80'; Accent = '#004b87'; Success = '#27ae60'; Danger = '#da291c'; Warn = '#b36b00'; Secondary = '#a3b2c4'; Track = '#d6dee8'; Header = '#004b87'; HeaderInk = '#ffffff' }
}
function ConvertFrom-HexColor([string]$hex) { return [System.Drawing.ColorTranslator]::FromHtml($hex) }
function Get-Theme { return $script:themes[$script:config.UiTheme] }
function Set-UiTheme([string]$name) {
    if (-not $script:themes.Contains($name)) { return }
    $script:config.UiTheme = $name
    Save-Config
    Apply-UiTheme
}
function Apply-UiTheme {
    $t = Get-Theme
    if ($script:mainForm) {
        $script:mainForm.BackColor = (ConvertFrom-HexColor $t.Bg)
        $script:mainForm.ForeColor = (ConvertFrom-HexColor $t.Ink)
    }
    if ($script:themeControls) {
        foreach ($c in $script:themeControls) {
            try {
                $c.BackColor = (ConvertFrom-HexColor $t.Surface)
                $c.ForeColor = (ConvertFrom-HexColor $t.Ink)
            } catch {}
        }
    }
    if ($script:mainTabControl) { $script:mainTabControl.BackColor = (ConvertFrom-HexColor $t.Surface) }
    if ($script:mainForm) { $script:mainForm.Refresh() }
}
function New-Button {
    param([string]$Text, [scriptblock]$Action, [string]$Style = 'Secondary')
    $t = Get-Theme
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = $Text
    $btn.Size = New-Object System.Drawing.Size(150, 32)
    $btn.FlatStyle = 'Flat'
    $btn.FlatAppearance.BorderSize = 0
    $btn.Cursor = 'Hand'
    $btn.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    switch ($Style) {
        'Primary' { $btn.BackColor = (ConvertFrom-HexColor $t.Accent); $btn.ForeColor = [System.Drawing.Color]::White }
        'Success' { $btn.BackColor = (ConvertFrom-HexColor $t.Success); $btn.ForeColor = [System.Drawing.Color]::White }
        'Danger'  { $btn.BackColor = (ConvertFrom-HexColor $t.Danger); $btn.ForeColor = [System.Drawing.Color]::White }
        'Warn'    { $btn.BackColor = (ConvertFrom-HexColor $t.Warn); $btn.ForeColor = [System.Drawing.Color]::White }
        'Ghost'   { $btn.BackColor = (ConvertFrom-HexColor $t.Secondary); $btn.ForeColor = (ConvertFrom-HexColor $t.Ink) }
        default   { $btn.BackColor = (ConvertFrom-HexColor $t.Secondary); $btn.ForeColor = (ConvertFrom-HexColor $t.Ink) }
    }
    $btn.Add_Click($Action)
    return $btn
}
function New-ProgressForm {
    param([string]$Title = 'Working...')
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(520, 210)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(10, 10)
    $lbl.Size = New-Object System.Drawing.Size(490, 30)
    $lbl.Text = 'Starting...'
    $form.Controls.Add($lbl)
    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(10, 48)
    $bar.Size = New-Object System.Drawing.Size(490, 22)
    $form.Controls.Add($bar)
    $detail = New-Object System.Windows.Forms.Label
    $detail.Location = New-Object System.Drawing.Point(10, 80)
    $detail.Size = New-Object System.Drawing.Size(490, 80)
    $form.Controls.Add($detail)
    $form.Show()
    $form.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
    return [pscustomobject]@{ Form = $form; Label = $lbl; Bar = $bar; Detail = $detail
        Set = { param($msg, $pct, $d) $this.Form.Text = $msg; $this.Label.Text = $msg; if ($null -ne $pct) { $this.Bar.Value = [Math]::Max(0, [Math]::Min(100, [int]$pct)) }; if ($null -ne $d) { $this.Detail.Text = $d }; [System.Windows.Forms.Application]::DoEvents() }
        Close = { $this.Form.Close(); $this.Form.Dispose() } }
}
function New-ListView {
    param([int]$X, [int]$Y, [int]$W, [int]$H, [string[]]$Columns, [hashtable]$Widths = @{}, [int]$FontSize = 9)
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Location = New-Object System.Drawing.Point($X, $Y)
    $lv.Size = New-Object System.Drawing.Size($W, $H)
    $lv.View = 'Details'
    $lv.FullRowSelect = $true
    $lv.GridLines = $true
    $lv.MultiSelect = $false
    $lv.HideSelection = $false
    $lv.Font = New-Object System.Drawing.Font('Segoe UI', $FontSize)
    $i = 0
    foreach ($c in $Columns) {
        $w = if ($Widths.ContainsKey($i)) { $Widths[$i] } else { 120 }
        [void]$lv.Columns.Add($c, $w)
        $i++
    }
    return $lv
}
function Add-ListViewRow($lv, [string[]]$cells, $tag) {
    $item = New-Object System.Windows.Forms.ListViewItem($cells[0])
    for ($i = 1; $i -lt $cells.Count; $i++) { [void]$item.SubItems.Add([string]$cells[$i]) }
    if ($null -ne $tag) { $item.Tag = $tag }
    [void]$lv.Items.Add($item)
    return $item
}
function Clear-ListView($lv) { $lv.Items.Clear() }
function Get-SelectedListViewTag($lv) {
    if ($lv.SelectedItems.Count -eq 0) { return $null }
    return $lv.SelectedItems[0].Tag
}

# one tick loop updates every registered timer display
$script:tickHandlers = New-Object System.Collections.Generic.List[object]
function Register-TickHandler([scriptblock]$sb) { $script:tickHandlers.Add($sb) }
$script:tickTimer = New-Object System.Windows.Forms.Timer
$script:tickTimer.Interval = 1000
$script:tickTimer.Add_Tick({
    foreach ($h in @($script:tickHandlers.ToArray())) {
        try { & $h } catch {}
    }
})
$script:tickTimer.Start()

# central refresh: every tab registers a refresh callback
$script:refreshCallbacks = @{}
function Register-RefreshCallback([string]$tabName, [scriptblock]$cb) { $script:refreshCallbacks[$tabName] = $cb }
function Invoke-RefreshUi {
    $key = ''
    if ($script:mainTabControl -and $script:mainTabControl.SelectedTab) { $key = $script:mainTabControl.SelectedTab.Name }
    if ($script:refreshCallbacks.ContainsKey($key)) {
        try { & $script:refreshCallbacks[$key] } catch { Write-Log ("Refresh error: " + $_.Exception.Message) }
    }
    if ($script:dashboardRefresh) { try { & $script:dashboardRefresh } catch {} }
}

# ==============================================================================
# Dialogs
# ==============================================================================
function Show-InputBox {
    param([string]$Prompt, [string]$Title, [string]$Default = '')
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title; $form.Size = New-Object System.Drawing.Size(440, 150)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(10, 10); $lbl.Size = New-Object System.Drawing.Size(400, 40); $lbl.Text = $Prompt
    $form.Controls.Add($lbl)
    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Location = New-Object System.Drawing.Point(10, 55); $txt.Size = New-Object System.Drawing.Size(400, 24); $txt.Text = $Default
    $form.Controls.Add($txt)
    $ok = New-Button 'OK' { $form.Tag = $txt.Text; $form.Close() } 'Primary'
    $ok.Location = New-Object System.Drawing.Point(230, 85)
    $cancel = New-Button 'Cancel' { $form.Tag = $null; $form.Close() } ''
    $cancel.Location = New-Object System.Drawing.Point(390, 85)
    $form.Controls.Add($ok); $form.Controls.Add($cancel)
    $form.AcceptButton = $ok; $form.CancelButton = $cancel
    [void]$form.ShowDialog()
    return $form.Tag
}
function Show-PasteDialog {
    param([string]$Title, [string]$Hint)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title; $form.Size = New-Object System.Drawing.Size(900, 640)
    $form.StartPosition = 'CenterScreen'
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(10, 8); $lbl.Size = New-Object System.Drawing.Size(860, 40); $lbl.Text = $Hint
    $form.Controls.Add($lbl)
    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Multiline = $true; $txt.ScrollBars = 'Both'; $txt.WordWrap = $false
    $txt.Location = New-Object System.Drawing.Point(10, 52); $txt.Size = New-Object System.Drawing.Size(860, 500)
    $txt.Font = New-Object System.Drawing.Font('Consolas', 9)
    $form.Controls.Add($txt)
    $ok = New-Button 'Accept' { $form.Tag = $txt.Text; $form.Close() } 'Success'
    $ok.Location = New-Object System.Drawing.Point(660, 560)
    $cancel = New-Button 'Cancel' { $form.Tag = $null; $form.Close() } ''
    $cancel.Location = New-Object System.Drawing.Point(820, 560)
    $form.Controls.Add($ok); $form.Controls.Add($cancel)
    [void]$form.ShowDialog()
    return $form.Tag
}
function Show-ProgressBox {
    param([string]$Title, [int]$Maximum)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title; $form.Size = New-Object System.Drawing.Size(520, 150)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(10, 10); $lbl.Size = New-Object System.Drawing.Size(490, 40); $lbl.Text = 'Starting...'
    $form.Controls.Add($lbl)
    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(10, 55); $bar.Size = New-Object System.Drawing.Size(490, 24)
    $bar.Maximum = [Math]::Max(1, $Maximum)
    $form.Controls.Add($bar)
    $form.Show(); $form.Refresh(); [System.Windows.Forms.Application]::DoEvents()
    return [pscustomobject]@{ Form = $form; Label = $lbl; Bar = $bar
        Set = { param($msg, $val) $this.Label.Text = $msg; if ($null -ne $val) { $this.Bar.Value = [Math]::Max(0, [Math]::Min($this.Bar.Maximum, $val)) }; [System.Windows.Forms.Application]::DoEvents() }
        Close = { $this.Form.Close(); $this.Form.Dispose() } }
}

function Show-JobEditor {
    param($job, [string]$Kind)
    if (-not $job) { $job = New-JobObject $Kind }
    $form = New-Object System.Windows.Forms.Form
    $form.Text = if ($job.kind -eq 'workorder') { 'Work Order' } else { 'Reactive Call' }
    $form.Size = New-Object System.Drawing.Size(780, 560)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $y = 10
    $lblMachine = New-Object System.Windows.Forms.Label
    $lblMachine.Text = 'Machine ID:'; $lblMachine.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblMachine.Size = New-Object System.Drawing.Size(110, 20)
    $form.Controls.Add($lblMachine)
    $txtMachine = New-Object System.Windows.Forms.TextBox
    $txtMachine.Location = New-Object System.Drawing.Point(128, $y); $txtMachine.Size = New-Object System.Drawing.Size(170, 24); $txtMachine.Text = "$($job.machineId)"
    $form.Controls.Add($txtMachine)
    $lblParsed = New-Object System.Windows.Forms.Label
    $lblParsed.Location = New-Object System.Drawing.Point(310, ($y + 4)); $lblParsed.Size = New-Object System.Drawing.Size(430, 20); $lblParsed.Text = ''
    $form.Controls.Add($lblParsed)
    $txtMachine.Add_TextChanged({
        $m = Format-MachineId $txtMachine.Text
        if ($m) { $lblParsed.Text = '-> ' + $m.Canonical; $lblParsed.ForeColor = [System.Drawing.Color]::FromArgb(39, 174, 96) }
        else { $lblParsed.Text = '' }
    })
    $y += 36
    foreach ($pair in @(@('Start:', 'txtStart'), @('End:', 'txtEnd'))) {
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $pair[0]; $lbl.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lbl.Size = New-Object System.Drawing.Size(110, 20)
        $form.Controls.Add($lbl)
        $dtp = New-Object System.Windows.Forms.DateTimePicker
        $dtp.Format = 'Custom'; $dtp.CustomFormat = 'HH:mm'; $dtp.ShowUpDown = $true
        $dtp.Location = New-Object System.Drawing.Point(128, $y); $dtp.Size = New-Object System.Drawing.Size(100, 24)
        $form.Controls.Add($dtp)
        Set-Variable -Name $pair[1] -Value $dtp -Scope 1
        $y += 34
    }
    try { $txtStart.Value = [datetime]::ParseExact("$($job.startTime)", 'HH:mm', $null) } catch {}
    try { $txtEnd.Value = [datetime]::ParseExact("$($job.endTime)", 'HH:mm', $null) } catch {}
    $lblWo = New-Object System.Windows.Forms.Label
    $lblWo.Text = 'Work Order #:'; $lblWo.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblWo.Size = New-Object System.Drawing.Size(110, 20)
    $form.Controls.Add($lblWo)
    $txtWo = New-Object System.Windows.Forms.TextBox
    $txtWo.Location = New-Object System.Drawing.Point(128, $y); $txtWo.Size = New-Object System.Drawing.Size(170, 24); $txtWo.Text = "$($job.workOrderNo)"
    $form.Controls.Add($txtWo)
    $y += 34
    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = 'Description:'; $lblDesc.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblDesc.Size = New-Object System.Drawing.Size(110, 20)
    $form.Controls.Add($lblDesc)
    $txtDesc = New-Object System.Windows.Forms.TextBox
    $txtDesc.Location = New-Object System.Drawing.Point(128, $y); $txtDesc.Size = New-Object System.Drawing.Size(500, 24); $txtDesc.Text = "$($job.description)"
    $form.Controls.Add($txtDesc)
    $y += 34
    $partsList = New-Object System.Collections.Generic.List[object]
    foreach ($p in @($job.parts)) { $partsList.Add($p) }
    $lvParts = New-ListView -X 12 -Y $y -W 620 -H 150 -Columns @('Part Number', 'Description', 'Qty', 'OEM', 'Source') -Widths @{ 0 = 130; 1 = 230; 2 = 45; 3 = 110; 4 = 100 }
    $form.Controls.Add($lvParts)
    $renderParts = {
        $lvParts.Items.Clear()
        foreach ($p in $partsList) { [void](Add-ListViewRow $lvParts @("$($p.PartNumber)", "$($p.Description)", "$($p.Quantity)", "$($p.OEMNumber)", "$($p.Source)") $p) }
    }
    & $renderParts
    $btnAddPart = New-Button 'Add Part...' {
        $picked = Show-PartPicker
        if ($picked) { foreach ($p in $picked) { $partsList.Add($p) }; & $renderParts }
    } 'Primary'
    $btnAddPart.Location = New-Object System.Drawing.Point(640, $y); $btnAddPart.Size = New-Object System.Drawing.Size(120, 30)
    $form.Controls.Add($btnAddPart)
    $btnRmPart = New-Button 'Remove' {
        $tag = Get-SelectedListViewTag $lvParts
        if ($tag) { [void]$partsList.Remove($tag); & $renderParts }
    } 'Danger'
    $btnRmPart.Location = New-Object System.Drawing.Point(640, ($y + 40)); $btnRmPart.Size = New-Object System.Drawing.Size(120, 30)
    $form.Controls.Add($btnRmPart)
    $y += 180
    $lblErr = New-Object System.Windows.Forms.Label
    $lblErr.Location = New-Object System.Drawing.Point(12, $y); $lblErr.Size = New-Object System.Drawing.Size(600, 40)
    $lblErr.ForeColor = [System.Drawing.Color]::FromArgb(231, 76, 60)
    $form.Controls.Add($lblErr)
    $y += 48
    $btnDelete = New-Button 'Delete' {
        if ([System.Windows.Forms.MessageBox]::Show('Delete this job?', 'Confirm', 'YesNo', 'Question') -eq 'Yes') { $form.Tag = [pscustomobject]@{ Action = 'delete'; Job = $job }; $form.Close() }
    } 'Danger'
    $btnDelete.Location = New-Object System.Drawing.Point(12, $y)
    $form.Controls.Add($btnDelete)
    $btnTimer = New-Button $(if ((Get-JobTimerState $job) -in @('running', 'paused')) { 'Stop Timer' } else { 'Start Timer' }) {
        if ((Get-JobTimerState $job) -in @('running', 'paused')) {
            $job.timerState = 'idle'; $job.timerStartedAt = $null; $job.timerPausedAt = $null
            $job.timerComputedHours = $null; $job.timerPausedTotalSeconds = 0; $job.startTime = ''; $job.endTime = ''
        } else {
            Start-JobTimer $job
            $txtStart.Value = [datetime]::ParseExact($job.startTime, 'HH:mm', $null)
        }
    } 'Warn'
    $btnTimer.Location = New-Object System.Drawing.Point(180, $y)
    $form.Controls.Add($btnTimer)
    $btnCancel = New-Button 'Cancel' { $form.Tag = $null; $form.Close() } ''
    $btnCancel.Location = New-Object System.Drawing.Point(520, $y)
    $form.Controls.Add($btnCancel)
    $btnSave = New-Button 'Save' {
        $candidate = $job.PSObject.Copy()
        $m = Format-MachineId $txtMachine.Text
        if (-not $m) { $lblErr.Text = '! Machine ID must look like DBCS 49.'; return }
        $candidate.machineId = $m.Canonical
        $candidate.startTime = $txtStart.Value.ToString('HH:mm')
        $candidate.endTime = $txtEnd.Value.ToString('HH:mm')
        $candidate.workOrderNo = $txtWo.Text.Trim()
        $candidate.description = $txtDesc.Text.Trim()
        $candidate.parts = @($partsList.ToArray())
        $errs = @(Test-JobFields $candidate)
        if ($errs.Count) { $lblErr.Text = '! ' + $errs[0]; return }
        if ($m.IsNamed) { Register-MachineIfNew $m.Acronym $m.Mno }
        $form.Tag = [pscustomobject]@{ Action = 'save'; Job = $candidate }
        $form.Close()
    } 'Success'
    $btnSave.Location = New-Object System.Drawing.Point(650, $y)
    $form.Controls.Add($btnSave)
    $form.AcceptButton = $btnSave
    [void]$form.ShowDialog()
    return $form.Tag
}

function Show-PartPicker {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Add Parts'; $form.Size = New-Object System.Drawing.Size(980, 640)
    $form.StartPosition = 'CenterScreen'
    $y = 8
    $lblNsn = New-Object System.Windows.Forms.Label
    $lblNsn.Text = 'Part/NSN:'; $lblNsn.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblNsn.Size = New-Object System.Drawing.Size(80, 20)
    $form.Controls.Add($lblNsn)
    $txtNsn = New-Object System.Windows.Forms.TextBox
    $txtNsn.Location = New-Object System.Drawing.Point(95, $y); $txtNsn.Size = New-Object System.Drawing.Size(150, 24)
    $form.Controls.Add($txtNsn)
    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = 'Description:'; $lblDesc.Location = New-Object System.Drawing.Point(255, ($y + 4)); $lblDesc.Size = New-Object System.Drawing.Size(80, 20)
    $form.Controls.Add($lblDesc)
    $txtDesc = New-Object System.Windows.Forms.TextBox
    $txtDesc.Location = New-Object System.Drawing.Point(340, $y); $txtDesc.Size = New-Object System.Drawing.Size(220, 24)
    $form.Controls.Add($txtDesc)
    $books = @(Get-SearchableBooks)
    $cmbBook = New-Object System.Windows.Forms.ComboBox
    $cmbBook.Location = New-Object System.Drawing.Point(12, ($y + 34)); $cmbBook.Size = New-Object System.Drawing.Size(280, 24); $cmbBook.DropDownStyle = 'DropDownList'
    foreach ($b in $books) { [void]$cmbBook.Items.Add($b) }
    if ($books.Count) { $cmbBook.SelectedIndex = 0 }
    $form.Controls.Add($cmbBook)
    $cmbSection = New-Object System.Windows.Forms.ComboBox
    $cmbSection.Location = New-Object System.Drawing.Point(300, ($y + 34)); $cmbSection.Size = New-Object System.Drawing.Size(260, 24); $cmbSection.DropDownStyle = 'DropDownList'
    $form.Controls.Add($cmbSection)
    $cmbBook.Add_SelectedIndexChanged({
        $cmbSection.Items.Clear()
        foreach ($s in @(Get-SectionsForBook $cmbBook.Text)) { [void]$cmbSection.Items.Add($s) }
        if ($cmbSection.Items.Count) { $cmbSection.SelectedIndex = 0 }
    })
    if ($books.Count) {
        foreach ($s in @(Get-SectionsForBook $books[0])) { [void]$cmbSection.Items.Add($s) }
        if ($cmbSection.Items.Count) { $cmbSection.SelectedIndex = 0 }
    }
    $btnSearch = New-Button 'Search' {
        $results = Search-Parts -Nsn $txtNsn.Text -Description $txtDesc.Text -Book $cmbBook.Text -Section $cmbSection.Text -StockedOnly
        $all = @($results.Availability) + @($results.SameDay) + @($results.CrossRef | ForEach-Object { [pscustomobject]@{ PartNumber = $_.StockNo; Description = $_.PartDescription; Quantity = $_.Qty; Location = $_.Location; OemNumber = $_.PartNo; Source = ($_.Handbook + ' / ' + $_.SectionName) } })
        $script:ppResults = $all
        $lvRes.Items.Clear()
        foreach ($r in $all) { [void](Add-ListViewRow $lvRes @("$($r.PartNumber)", "$($r.Description)", "$($r.Quantity)", "$($r.Location)", "$($r.OemNumber)", "$($r.Source)") $r) }
    } 'Primary'
    $btnSearch.Location = New-Object System.Drawing.Point(570, ($y + 30)); $btnSearch.Size = New-Object System.Drawing.Size(120, 32)
    $form.Controls.Add($btnSearch)
    $y += 76
    $lvRes = New-ListView -X 12 -Y $y -W 940 -H 210 -Columns @('Part Number', 'Description', 'Qty', 'Location', 'OEM', 'Source') -Widths @{ 0 = 130; 1 = 250; 2 = 45; 3 = 110; 4 = 120; 5 = 260 }
    $form.Controls.Add($lvRes)
    $y += 220
    $btnAdd = New-Button 'Add Selected' {
        $tag = Get-SelectedListViewTag $lvRes
        if (-not $tag) { return }
        $maxQ = [Math]::Max(1, [int]$tag.Quantity)
        $q = Show-InputBox ('Quantity for {0} (max {1}):' -f $tag.PartNumber, $maxQ) 'Quantity' '1'
        if ($null -eq $q) { return }
        $qty = 0; if (-not [int]::TryParse($q, [ref]$qty) -or $qty -lt 1 -or $qty -gt $maxQ) { [System.Windows.Forms.MessageBox]::Show(('Quantity must be 1-{0}.' -f $maxQ), 'Quantity', 'OK', 'Warning'); return }
        $script:ppChosen.Add([pscustomobject]@{ PartNumber = "$($tag.PartNumber)"; Description = "$($tag.Description)"; Quantity = $qty; OEMNumber = "$($tag.OemNumber)"; Source = "$($tag.Source)" })
        $lvChosen.Items.Clear()
        foreach ($r in $script:ppChosen) { [void](Add-ListViewRow $lvChosen @("$($r.PartNumber)", "$($r.Description)", "$($r.Quantity)", "$($r.Source)") $r) }
    } 'Success'
    $btnAdd.Location = New-Object System.Drawing.Point(12, $y); $btnAdd.Size = New-Object System.Drawing.Size(130, 32)
    $form.Controls.Add($btnAdd)
    $y += 42
    $lvChosen = New-ListView -X 12 -Y $y -W 700 -H 140 -Columns @('Part Number', 'Description', 'Qty', 'Source') -Widths @{ 0 = 130; 1 = 260; 2 = 45; 3 = 260 }
    $form.Controls.Add($lvChosen)
    $btnRm = New-Button 'Remove' {
        $tag = Get-SelectedListViewTag $lvChosen
        if ($tag) { [void]$script:ppChosen.Remove($tag); $lvChosen.Items.Clear(); foreach ($r in $script:ppChosen) { [void](Add-ListViewRow $lvChosen @("$($r.PartNumber)", "$($r.Description)", "$($r.Quantity)", "$($r.Source)") $r) } }
    } 'Danger'
    $btnRm.Location = New-Object System.Drawing.Point(720, $y); $btnRm.Size = New-Object System.Drawing.Size(110, 32)
    $form.Controls.Add($btnRm)
    $btnCancel = New-Button 'Cancel' { $form.Tag = $null; $form.Close() } ''
    $btnCancel.Location = New-Object System.Drawing.Point(720, ($y + 44)); $btnCancel.Size = New-Object System.Drawing.Size(110, 32)
    $form.Controls.Add($btnCancel)
    $btnOk = New-Button 'OK' { $form.Tag = @($script:ppChosen.ToArray()); $form.Close() } 'Success'
    $btnOk.Location = New-Object System.Drawing.Point(720, ($y + 88)); $btnOk.Size = New-Object System.Drawing.Size(110, 32)
    $form.Controls.Add($btnOk)
    $script:ppChosen = New-Object System.Collections.Generic.List[object]
    $script:ppResults = @()
    [void]$form.ShowDialog()
    return $form.Tag
}

function Show-BreakEditor {
    param($brk)
    if (-not $brk) { $brk = [pscustomobject]@{ id = (New-Id); date = (Get-TodayKey); startTime = (Get-Date).ToString('HH:mm'); durationMin = 15; type = 'Paid Break'; notes = '' } }
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Break'; $form.Size = New-Object System.Drawing.Size(460, 260)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $types = @('Startup', 'Paid Break 1', 'Lunch', 'Wash-up (lunch)', 'Paid Break 2', 'Wash-up (end)', 'Paperwork', 'Paid Break', 'Wash-up', 'Other')
    $cmbType = New-Object System.Windows.Forms.ComboBox
    $cmbType.Location = New-Object System.Drawing.Point(110, 12); $cmbType.Size = New-Object System.Drawing.Size(200, 24); $cmbType.DropDownStyle = 'DropDownList'
    foreach ($t in $types) { [void]$cmbType.Items.Add($t) }
    $cmbType.SelectedIndex = [Math]::Max(0, [array]::IndexOf($types, "$($brk.type)"))
    $form.Controls.Add($cmbType)
    $lblT = New-Object System.Windows.Forms.Label
    $lblT.Text = 'Type:'; $lblT.Location = New-Object System.Drawing.Point(12, 16); $lblT.Size = New-Object System.Drawing.Size(90, 20)
    $form.Controls.Add($lblT)
    $dtp = New-Object System.Windows.Forms.DateTimePicker
    $dtp.Format = 'Custom'; $dtp.CustomFormat = 'HH:mm'; $dtp.ShowUpDown = $true
    $dtp.Location = New-Object System.Drawing.Point(110, 46); $dtp.Size = New-Object System.Drawing.Size(100, 24)
    $form.Controls.Add($dtp)
    $lblS = New-Object System.Windows.Forms.Label
    $lblS.Text = 'Start:'; $lblS.Location = New-Object System.Drawing.Point(12, 50); $lblS.Size = New-Object System.Drawing.Size(90, 20)
    $form.Controls.Add($lblS)
    $numDur = New-Object System.Windows.Forms.NumericUpDown
    $numDur.Location = New-Object System.Drawing.Point(110, 80); $numDur.Size = New-Object System.Drawing.Size(100, 24)
    $numDur.Minimum = 1; $numDur.Maximum = 480; $numDur.Value = [Math]::Max(1, [int]$brk.durationMin)
    $form.Controls.Add($numDur)
    $lblD = New-Object System.Windows.Forms.Label
    $lblD.Text = 'Minutes:'; $lblD.Location = New-Object System.Drawing.Point(12, 84); $lblD.Size = New-Object System.Drawing.Size(90, 20)
    $form.Controls.Add($lblD)
    $txtNotes = New-Object System.Windows.Forms.TextBox
    $txtNotes.Location = New-Object System.Drawing.Point(110, 114); $txtNotes.Size = New-Object System.Drawing.Size(300, 24); $txtNotes.Text = "$($brk.notes)"
    $form.Controls.Add($txtNotes)
    $lblN = New-Object System.Windows.Forms.Label
    $lblN.Text = 'Notes:'; $lblN.Location = New-Object System.Drawing.Point(12, 118); $lblN.Size = New-Object System.Drawing.Size(90, 20)
    $form.Controls.Add($lblN)
    $btnSave = New-Button 'Save' {
        $brk.type = $cmbType.Text; $brk.startTime = $dtp.Value.ToString('HH:mm')
        $brk.durationMin = [int]$numDur.Value; $brk.notes = $txtNotes.Text.Trim()
        $form.Tag = $brk; $form.Close()
    } 'Success'
    $btnSave.Location = New-Object System.Drawing.Point(110, 160)
    $form.Controls.Add($btnSave)
    $btnCancel = New-Button 'Cancel' { $form.Tag = $null; $form.Close() } ''
    $btnCancel.Location = New-Object System.Drawing.Point(280, 160)
    $form.Controls.Add($btnCancel)
    [void]$form.ShowDialog()
    return $form.Tag
}

function Show-JobTimerForm($job) {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = ('Timer - {0}' -f $job.machineId); $form.Size = New-Object System.Drawing.Size(560, 300)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Location = New-Object System.Drawing.Point(10, 10); $lblElapsed.Size = New-Object System.Drawing.Size(520, 70)
    $lblElapsed.Font = New-Object System.Drawing.Font('Consolas', 28, [System.Drawing.FontStyle]::Bold)
    $lblElapsed.Text = '0:00'; $lblElapsed.TextAlign = 'MiddleCenter'
    $form.Controls.Add($lblElapsed)
    $lblState = New-Object System.Windows.Forms.Label
    $lblState.Location = New-Object System.Drawing.Point(10, 90); $lblState.Size = New-Object System.Drawing.Size(520, 24)
    $lblState.TextAlign = 'MiddleCenter'
    $form.Controls.Add($lblState)
    $refresh = {
        $state = Get-JobTimerState $job
        $sec = Get-JobTimerElapsedSeconds $job
        $h = [Math]::Floor($sec / 3600); $m = [Math]::Floor(($sec % 3600) / 60); $s = $sec % 60
        $lblElapsed.Text = if ($h -gt 0) { ('{0}:{1:D2}:{2:D2}' -f $h, $m, $s) } else { ('{0}:{1:D2}' -f $m, $s) }
        if ($state -eq 'running') { $lblState.Text = 'Running'; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(52, 152, 219); $btnPr.Text = 'Pause'; $btnPr.Enabled = $true; $btnFinish.Enabled = $true; $btnReset.Enabled = $false; $btnCancelT.Enabled = $true }
        elseif ($state -eq 'paused') { $lblState.Text = 'Paused'; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(243, 156, 18); $btnPr.Text = 'Resume'; $btnPr.Enabled = $true; $btnFinish.Enabled = $true; $btnReset.Enabled = $false; $btnCancelT.Enabled = $true }
        elseif ($state -eq 'finished') { $lblState.Text = 'Finished'; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(39, 174, 96); $btnPr.Enabled = $false; $btnFinish.Enabled = $false; $btnReset.Enabled = $true; $btnCancelT.Enabled = $false }
        else { $lblState.Text = 'Idle'; $lblState.ForeColor = [System.Drawing.Color]::FromArgb(150, 150, 150); $btnPr.Enabled = $false; $btnFinish.Enabled = $false; $btnReset.Enabled = $false; $btnCancelT.Enabled = $false }
    }
    $btnPr = New-Button 'Pause' {
        if ((Get-JobTimerState $job) -eq 'running') { Pause-JobTimer $job } else { Resume-JobTimer $job }
        & $refresh
    } 'Warn'
    $btnPr.Location = New-Object System.Drawing.Point(40, 130); $btnPr.Size = New-Object System.Drawing.Size(110, 36)
    $form.Controls.Add($btnPr)
    $btnFinish = New-Button 'Finish & Log' {
        $sec = Get-JobTimerElapsedSeconds $job
        if ([System.Windows.Forms.MessageBox]::Show(('Finish this timer? Worked time recorded ({0}).' -f $sec), 'Finish', 'YesNo', 'Question') -eq 'Yes') {
            Finish-JobTimer $job
            & $refresh
            Invoke-RefreshUi
        }
    } 'Success'
    $btnFinish.Location = New-Object System.Drawing.Point(165, 130); $btnFinish.Size = New-Object System.Drawing.Size(110, 36)
    $form.Controls.Add($btnFinish)
    $btnReset = New-Button 'Reset' {
        if ([System.Windows.Forms.MessageBox]::Show('Reset this timer?', 'Reset', 'YesNo', 'Warning') -eq 'Yes') { Reset-JobTimer $job; & $refresh; Invoke-RefreshUi }
    } 'Danger'
    $btnReset.Location = New-Object System.Drawing.Point(290, 130); $btnReset.Size = New-Object System.Drawing.Size(110, 36)
    $form.Controls.Add($btnReset)
    $btnCancelT = New-Button 'Cancel Timer' {
        if ([System.Windows.Forms.MessageBox]::Show('Cancel this timer? Elapsed time will NOT be recorded.', 'Cancel', 'YesNo', 'Warning') -eq 'Yes') { Reset-JobTimer $job; & $refresh; Invoke-RefreshUi }
    } 'Danger'
    $btnCancelT.Location = New-Object System.Drawing.Point(415, 130); $btnCancelT.Size = New-Object System.Drawing.Size(110, 36)
    $form.Controls.Add($btnCancelT)
    $btnClose = New-Button 'Close (timer keeps running)' { $form.Close() } ''
    $btnClose.Location = New-Object System.Drawing.Point(150, 190); $btnClose.Size = New-Object System.Drawing.Size(240, 36)
    $form.Controls.Add($btnClose)
    Register-TickHandler { if ($form.Visible) { & $refresh } }
    & $refresh
    [void]$form.ShowDialog()
}

function Show-BreakTimerForm($brk, [int]$defaultMin) {
    $startedAt = Get-Date
    $form = New-Object System.Windows.Forms.Form
    $form.Text = ('Break Timer - {0}' -f $brk.type); $form.Size = New-Object System.Drawing.Size(520, 280)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Location = New-Object System.Drawing.Point(10, 10); $lblCount.Size = New-Object System.Drawing.Size(480, 80)
    $lblCount.Font = New-Object System.Drawing.Font('Consolas', 30, [System.Drawing.FontStyle]::Bold)
    $lblCount.Text = ('{0}:00' -f $defaultMin); $lblCount.TextAlign = 'MiddleCenter'
    $form.Controls.Add($lblCount)
    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Location = New-Object System.Drawing.Point(10, 100); $lblElapsed.Size = New-Object System.Drawing.Size(480, 24)
    $lblElapsed.TextAlign = 'MiddleCenter'
    $form.Controls.Add($lblElapsed)
    $refresh = {
        $elapsed = ((Get-Date) - $startedAt).TotalSeconds
        $remaining = ($defaultMin * 60) - $elapsed
        $e = [int]$elapsed
        $lblElapsed.Text = ('Elapsed: {0}:{1:D2}' -f [Math]::Floor($e / 60), ($e % 60))
        if ($remaining -gt 0) {
            $lblCount.ForeColor = [System.Drawing.Color]::FromArgb(52, 152, 219)
            $lblCount.Text = ('{0}:{1:D2}' -f [Math]::Floor($remaining / 60), ([Math]::Floor($remaining) % 60))
        } else {
            $lblCount.ForeColor = [System.Drawing.Color]::FromArgb(231, 76, 60)
            $lblCount.Text = ('-{0}:{1:D2}' -f [Math]::Floor((- $remaining) / 60), ([Math]::Floor(-$remaining) % 60))
        }
    }
    $btnFinish = New-Button 'Finish & Log' {
        $mins = [Math]::Max(1, [Math]::Round(((Get-Date) - $startedAt).TotalMinutes))
        $brk.durationMin = $mins; $brk.startTime = $startedAt.ToString('HH:mm')
        Save-Breaks
        $form.Close()
        Invoke-RefreshUi
    } 'Success'
    $btnFinish.Location = New-Object System.Drawing.Point(60, 150); $btnFinish.Size = New-Object System.Drawing.Size(140, 36)
    $form.Controls.Add($btnFinish)
    $btnDiscard = New-Button 'Discard' {
        $brk.startTime = ''; $brk.durationMin = 0
        Save-Breaks
        $form.Close()
        Invoke-RefreshUi
    } 'Danger'
    $btnDiscard.Location = New-Object System.Drawing.Point(290, 150); $btnDiscard.Size = New-Object System.Drawing.Size(140, 36)
    $form.Controls.Add($btnDiscard)
    Register-TickHandler { if ($form.Visible) { & $refresh } }
    & $refresh
    [void]$form.ShowDialog()
}

function Show-PmTaskTimerForm($machine, $task) {
    $entry = Get-PmEntry $machine $task.ItemNo
    if ($entry.TimerState -eq 'idle') {
        $entry.TimerState = 'running'
        $entry.TimerStartedAt = (Get-Date).ToString('o')
        $entry.TimerPausedAt = $null
        $entry.TimerPausedTotalSecs = 0
        $entry.TimerEndedAt = $null
        Save-PmMachine $machine
    }
    $form = New-Object System.Windows.Forms.Form
    $form.Text = ('PM Task Timer - {0}' -f $task.ItemNo); $form.Size = New-Object System.Drawing.Size(560, 300)
    $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false
    $lblElapsed = New-Object System.Windows.Forms.Label
    $lblElapsed.Location = New-Object System.Drawing.Point(10, 10); $lblElapsed.Size = New-Object System.Drawing.Size(520, 70)
    $lblElapsed.Font = New-Object System.Drawing.Font('Consolas', 28, [System.Drawing.FontStyle]::Bold)
    $lblElapsed.Text = '0:00'; $lblElapsed.TextAlign = 'MiddleCenter'
    $form.Controls.Add($lblElapsed)
    $getSec = {
        $e = Get-PmEntry $machine $task.ItemNo
        $state = $e.TimerState
        if ($state -notin @('running', 'paused', 'finished')) { return 0 }
        $started = [datetime]$e.TimerStartedAt
        $paused = [int]$e.TimerPausedTotalSecs
        if ($state -eq 'running') { return [Math]::Max(0, [int](((Get-Date) - $started).TotalSeconds - $paused)) }
        if ($state -eq 'paused') { return [Math]::Max(0, [int](([datetime]$e.TimerPausedAt - $started).TotalSeconds - $paused)) }
        return [Math]::Max(0, [int](([datetime]$e.TimerEndedAt - $started).TotalSeconds - $paused))
    }
    $refresh = {
        $sec = & $getSec
        $h = [Math]::Floor($sec / 3600); $m = [Math]::Floor(($sec % 3600) / 60); $s = $sec % 60
        $lblElapsed.Text = if ($h -gt 0) { ('{0}:{1:D2}:{2:D2}' -f $h, $m, $s) } else { ('{0}:{1:D2}' -f $m, $s) }
    }
    $btnPr = New-Button 'Pause' {
        $e = Get-PmEntry $machine $task.ItemNo
        if ($e.TimerState -eq 'running') { $e.TimerState = 'paused'; $e.TimerPausedAt = (Get-Date).ToString('o') }
        else { $e.TimerPausedTotalSecs = [int]$e.TimerPausedTotalSecs + [int](((Get-Date) - [datetime]$e.TimerPausedAt).TotalSeconds); $e.TimerPausedAt = $null; $e.TimerState = 'running' }
        Save-PmMachine $machine
        & $refresh
    } 'Warn'
    $btnPr.Location = New-Object System.Drawing.Point(60, 110); $btnPr.Size = New-Object System.Drawing.Size(130, 36)
    $form.Controls.Add($btnPr)
    $btnFinish = New-Button 'Finish & Log' {
        $sec = & $getSec
        if ([System.Windows.Forms.MessageBox]::Show('Finish this timer? The minutes will overwrite the task time.', 'Finish', 'YesNo', 'Question') -eq 'Yes') {
            $e = Get-PmEntry $machine $task.ItemNo
            $e.CustomTimeMin = [Math]::Max(1, [Math]::Round($sec / 60))
            $e.TimerState = 'finished'; $e.TimerEndedAt = (Get-Date).ToString('o'); $e.TimerPausedAt = $null
            Save-PmMachine $machine
            & $refresh
            Invoke-RefreshUi
        }
    } 'Success'
    $btnFinish.Location = New-Object System.Drawing.Point(210, 110); $btnFinish.Size = New-Object System.Drawing.Size(130, 36)
    $form.Controls.Add($btnFinish)
    $btnReset = New-Button 'Reset' {
        if ([System.Windows.Forms.MessageBox]::Show('Reset this timer?', 'Reset', 'YesNo', 'Warning') -eq 'Yes') {
            $e = Get-PmEntry $machine $task.ItemNo
            $e.TimerState = 'idle'; $e.TimerStartedAt = $null; $e.TimerPausedAt = $null; $e.TimerEndedAt = $null; $e.TimerPausedTotalSecs = 0
            Save-PmMachine $machine
            & $refresh
            Invoke-RefreshUi
        }
    } 'Danger'
    $btnReset.Location = New-Object System.Drawing.Point(360, 110); $btnReset.Size = New-Object System.Drawing.Size(130, 36)
    $form.Controls.Add($btnReset)
    $btnClose = New-Button 'Close (timer keeps running)' { $form.Close() } ''
    $btnClose.Location = New-Object System.Drawing.Point(150, 170); $btnClose.Size = New-Object System.Drawing.Size(250, 36)
    $form.Controls.Add($btnClose)
    Register-TickHandler { if ($form.Visible) { & $refresh } }
    & $refresh
    [void]$form.ShowDialog()
}

function Show-WoLookupDialog {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Look Up Work Orders (eMARS)'; $form.Size = New-Object System.Drawing.Size(1020, 680)
    $form.StartPosition = 'CenterScreen'
    $y = 10
    $from = (Get-Date).AddDays(-7).ToString('yyyy-MM-dd')
    $to = (Get-Date).ToString('yyyy-MM-dd')
    $dtpFrom = New-Object System.Windows.Forms.DateTimePicker
    $dtpFrom.Location = New-Object System.Drawing.Point(60, $y); $dtpFrom.Size = New-Object System.Drawing.Size(120, 24)
    $form.Controls.Add($dtpFrom)
    $lblF = New-Object System.Windows.Forms.Label
    $lblF.Text = 'From:'; $lblF.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblF.Size = New-Object System.Drawing.Size(45, 20)
    $form.Controls.Add($lblF)
    $dtpTo = New-Object System.Windows.Forms.DateTimePicker
    $dtpTo.Location = New-Object System.Drawing.Point(235, $y); $dtpTo.Size = New-Object System.Drawing.Size(120, 24)
    $form.Controls.Add($dtpTo)
    $lblT = New-Object System.Windows.Forms.Label
    $lblT.Text = 'To:'; $lblT.Location = New-Object System.Drawing.Point(190, ($y + 4)); $lblT.Size = New-Object System.Drawing.Size(40, 20)
    $form.Controls.Add($lblT)
    $cmbStatus = New-Object System.Windows.Forms.ComboBox
    $cmbStatus.Location = New-Object System.Drawing.Point(420, $y); $cmbStatus.Size = New-Object System.Drawing.Size(80, 24); $cmbStatus.DropDownStyle = 'DropDownList'
    foreach ($s in @('E', 'C', 'O', 'W', 'L')) { [void]$cmbStatus.Items.Add($s) }
    $cmbStatus.SelectedIndex = 0
    $form.Controls.Add($cmbStatus)
    $lblSt = New-Object System.Windows.Forms.Label
    $lblSt.Text = 'Status:'; $lblSt.Location = New-Object System.Drawing.Point(370, ($y + 4)); $lblSt.Size = New-Object System.Drawing.Size(45, 20)
    $form.Controls.Add($lblSt)
    $txtMachine = New-Object System.Windows.Forms.TextBox
    $txtMachine.Location = New-Object System.Drawing.Point(580, $y); $txtMachine.Size = New-Object System.Drawing.Size(150, 24); $txtMachine.Text = ''
    $form.Controls.Add($txtMachine)
    $lblM = New-Object System.Windows.Forms.Label
    $lblM.Text = 'Machine:'; $lblM.Location = New-Object System.Drawing.Point(515, ($y + 4)); $lblM.Size = New-Object System.Drawing.Size(60, 20)
    $form.Controls.Add($lblM)
    $btnSearch = New-Button 'Search' {
        try {
            $script:woRows = @(Get-EmarsWorkOrders -Status $cmbStatus.Text -From $dtpFrom.Value.ToString('yyyy-MM-dd') -To $dtpTo.Value.ToString('yyyy-MM-dd'))
        } catch {
            [System.Windows.Forms.MessageBox]::Show(('Search failed: {0}' -f $_.Exception.Message), 'Work Orders', 'OK', 'Error')
            return
        }
        $mf = $txtMachine.Text.Trim().ToUpperInvariant()
        $shown = @($script:woRows | Where-Object { if ($mf) { ("$($_.acronym) $($_.equipment)").ToUpperInvariant().Contains($mf) } else { $true } })
        $lv.Items.Clear()
        foreach ($r in $shown) { [void](Add-ListViewRow $lv @("$($r.workOrderNo)", "$($r.registerNo)", "$($r.acronym)", "$($r.equipment)", "$($r.status)", "$($r.crew)", "$($r.dateIssued)", "$($r.dueDate)", "$($r.description)") $r) }
        $lblCount.Text = ('{0} work order(s). Select one, then View Details or Add to Job Log.' -f $shown.Count)
    } 'Primary'
    $btnSearch.Location = New-Object System.Drawing.Point(750, ($y - 2)); $btnSearch.Size = New-Object System.Drawing.Size(120, 32)
    $form.Controls.Add($btnSearch)
    $y += 40
    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Location = New-Object System.Drawing.Point(12, $y); $lblCount.Size = New-Object System.Drawing.Size(900, 22)
    $form.Controls.Add($lblCount)
    $y += 26
    $lv = New-ListView -X 12 -Y $y -W 980 -H 430 -Columns @('WO No', 'Reg', 'Acronym', 'Equip', 'Stts', 'Crew', 'Dt Issued', 'Dt Due', 'Description') -Widths @{ 0 = 90; 1 = 70; 2 = 70; 3 = 55; 4 = 45; 5 = 50; 6 = 85; 7 = 85; 8 = 400 }
    $form.Controls.Add($lv)
    $y += 445
    $btnDetail = New-Button 'View Details' {
        $row = Get-SelectedListViewTag $lv
        if (-not $row) { return }
        if (-not $row.woPtr) { [System.Windows.Forms.MessageBox]::Show('This row has no database pointer - details unavailable.', 'Work Orders', 'OK', 'Warning'); return }
        try {
            $fields = Get-EmarsWoDetailFields $row.woPtr $row.workOrderNo
            $sb = New-Object System.Text.StringBuilder
            foreach ($n in $script:woFieldOrder) { if ($fields.ContainsKey($n)) { [void]$sb.AppendLine(('{0}: {1}' -f $n, $fields[$n])) } }
            foreach ($n in @($fields.Keys | Sort-Object)) { if ($script:woFieldOrder -notcontains $n) { [void]$sb.AppendLine(('{0}: {1}' -f $n, $fields[$n])) } }
            [System.Windows.Forms.MessageBox]::Show($sb.ToString(), ('Work Order ' + $row.workOrderNo), 'OK', 'Information')
        } catch { [System.Windows.Forms.MessageBox]::Show(('Detail fetch failed: {0}' -f $_.Exception.Message), 'Work Orders', 'OK', 'Error') }
    } 'Primary'
    $btnDetail.Location = New-Object System.Drawing.Point(12, $y); $btnDetail.Size = New-Object System.Drawing.Size(130, 32)
    $form.Controls.Add($btnDetail)
    $btnAdd = New-Button 'Add to Job Log' {
        $row = Get-SelectedListViewTag $lv
        if (-not $row) { return }
        $machineId = ("$($row.acronym) $($row.equipment)").Trim()
        $job = New-JobObject 'workorder'
        $job.machineId = $machineId
        $job.workOrderNo = "$($row.workOrderNo)"
        $job.description = "$($row.description)"
        $result = Show-JobEditor $job 'workorder'
        if ($result -and $result.Action -eq 'save') {
            $jobs = [System.Collections.ArrayList]@(Get-Jobs)
            [void]$jobs.Add($result.Job)
            $script:state.jobs = @($jobs)
            Save-Jobs
            $ws = Get-Worksheet (Get-TodayKey)
            if ($ws) { Sync-WorksheetJobHours $ws (Get-TodayKey); Save-Worksheet (Get-TodayKey) $ws }
            $form.Close()
            Invoke-RefreshUi
        }
    } 'Success'
    $btnAdd.Location = New-Object System.Drawing.Point(155, $y); $btnAdd.Size = New-Object System.Drawing.Size(140, 32)
    $form.Controls.Add($btnAdd)
    $btnClose = New-Button 'Close' { $form.Close() } ''
    $btnClose.Location = New-Object System.Drawing.Point(860, $y); $btnClose.Size = New-Object System.Drawing.Size(100, 32)
    $form.Controls.Add($btnClose)
    $script:woRows = @()
    [void]$form.ShowDialog()
}

function Show-PmFetchDialog {
    $dateKey = $script:config.Ui.PmDate
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Fetch PM Checklists from eMARS'; $form.Size = New-Object System.Drawing.Size(880, 560)
    $form.StartPosition = 'CenterScreen'
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(12, 10); $lbl.Size = New-Object System.Drawing.Size(840, 40)
    $lbl.Text = ('PM rows of the Weekly Worksheet for {0}, matched against eMARS. Click Load.' -f $dateKey)
    $form.Controls.Add($lbl)
    $lv = New-ListView -X 12 -Y 56 -W 840 -H 350 -Columns @('Equip', 'Acronym', 'Class', 'Reg-WO No', 'Machine ID', 'Site') -Widths @{ 0 = 55; 1 = 70; 2 = 55; 3 = 110; 4 = 90; 5 = 200 }
    $form.Controls.Add($lv)
    $entries = New-Object System.Collections.Generic.List[object]
    $btnLoad = New-Button 'Load Worksheet PMs' {
        $entries.Clear()
        $ws = Get-Worksheet $dateKey
        if (-not $ws) { $lbl.Text = ('No worksheet for {0}. Fetch the worksheet first.' -f $dateKey); $lv.Items.Clear(); return }
        $pmRows = @($ws.Rows | Where-Object { "$($_.RowType)" -in @('A', 'B') -and "$($_.Equipment)".Trim() -match '^\d+$' })
        $machineCache = New-Object "System.Collections.Generic.Dictionary[string,object]"
        foreach ($row in $pmRows) {
            $acr = "$($row.Acronym)".Trim().ToUpperInvariant()
            $eq = 0; [void][int]::TryParse("$($row.Equipment)", [ref]$eq)
            if (-not $acr -or $eq -le 0) { continue }
            if (-not $machineCache.ContainsKey($acr)) {
                try { $machineCache[$acr] = @(Get-EmarsMachineList $acr) } catch { Write-Log ("Machine list for {0} failed: {1}" -f $acr, $_.Exception.Message); $machineCache[$acr] = @() }
            }
            $machine = @($machineCache[$acr] | Where-Object { [int]$_.no -eq $eq }) | Select-Object -First 1
            if (-not $machine) { continue }
            $entries.Add([pscustomobject]@{ Row = $row; Machine = $machine })
        }
        $lv.Items.Clear()
        foreach ($e in $entries) { [void](Add-ListViewRow $lv @("$($e.Row.Equipment)", "$($e.Row.Acronym)", "$($e.Machine.classCode)", "$($e.Row.WorkOrderNo)", "$($e.Machine.ptr)", "$($e.Machine.siteName)") $e) }
        $lbl.Text = ('{0} machine(s) listed. Select one and Fetch Selected, or Fetch All.' -f $entries.Count)
    } 'Primary'
    $btnLoad.Location = New-Object System.Drawing.Point(12, 414); $btnLoad.Size = New-Object System.Drawing.Size(180, 32)
    $form.Controls.Add($btnLoad)
    $btnOne = New-Button 'Fetch Selected' {
        $entry = Get-SelectedListViewTag $lv
        if (-not $entry) { return }
        try {
            $machine = Import-PmChecklistFromEmars $entry.Machine "$($entry.Row.WorkOrderNo)" "$($entry.Row.ChecklistNo)"
            $script:config.Ui.PmDate = $machine.dateStamp
            $form.Close()
            Invoke-RefreshUi
        } catch { [System.Windows.Forms.MessageBox]::Show(('Fetch failed: {0}' -f $_.Exception.Message), 'PM fetch', 'OK', 'Error') }
    } 'Success'
    $btnOne.Location = New-Object System.Drawing.Point(210, 414); $btnOne.Size = New-Object System.Drawing.Size(130, 32)
    $form.Controls.Add($btnOne)
    $btnAll = New-Button 'Fetch All Listed' {
        if ($entries.Count -eq 0) { return }
        $pg = Show-ProgressBox -Title 'Fetching PM checklists' -Maximum $entries.Count
        $i = 0
        $ok = 0
        foreach ($entry in $entries) {
            $i++
            $pg.Set(('Fetching {0} {1} ...' -f $entry.Machine.acronym, $entry.Machine.no), $i)
            try { [void](Import-PmChecklistFromEmars $entry.Machine "$($entry.Row.WorkOrderNo)" "$($entry.Row.ChecklistNo)"); $ok++ }
            catch { Write-Log ('PM fetch {0} {1} skipped: {2}' -f $entry.Machine.acronym, $entry.Machine.no, $_.Exception.Message) }
        }
        $pg.Close()
        [System.Windows.Forms.MessageBox]::Show(('Fetched {0} of {1} machine(s).' -f $ok, $entries.Count), 'PM fetch', 'OK', 'Information')
        $form.Close()
        Invoke-RefreshUi
    } 'Success'
    $btnAll.Location = New-Object System.Drawing.Point(350, 414); $btnAll.Size = New-Object System.Drawing.Size(130, 32)
    $form.Controls.Add($btnAll)
    $btnClose = New-Button 'Close' { $form.Close() } ''
    $btnClose.Location = New-Object System.Drawing.Point(760, 414); $btnClose.Size = New-Object System.Drawing.Size(100, 32)
    $form.Controls.Add($btnClose)
    [void]$form.ShowDialog()
}

function Show-PartsBookCreatorDialog {
    $catalog = @(Read-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'Parsed-Parts-Volumes.csv'))
    if ($catalog.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Parsed-Parts-Volumes.csv is empty. Regenerate it under Settings first.', 'Parts Books', 'OK', 'Warning'); return }
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Create Parts Books'; $form.Size = New-Object System.Drawing.Size(860, 600)
    $form.StartPosition = 'CenterScreen'
    $lv = New-ListView -X 12 -Y 12 -W 820 -H 430 -Columns @('Full Name', 'MS Book No', 'Volume', 'Status') -Widths @{ 0 = 520; 1 = 80; 2 = 60; 3 = 150 }
    $form.Controls.Add($lv)
    $all = New-Object System.Collections.Generic.List[object]
    foreach ($r in $catalog) {
        $installed = Get-PropertyNames $script:config.Books -contains "$($r.'Full Name')"
        $all.Add([pscustomobject]@{ Row = $r; Installed = $installed })
        [void](Add-ListViewRow $lv @("$($r.'Full Name')", "$($r.'MS Book No')", "$($r.Volume)", $(if ($installed) { 'already installed' } else { '' })) @{ Row = $r; Installed = $installed })
    }
    $btnGo = New-Button 'Process Selected' {
        $row = Get-SelectedListViewTag $lv
        if (-not $row) { return }
        if ($row.Installed) { [System.Windows.Forms.MessageBox]::Show('That book is already installed.', 'Parts Books', 'OK', 'Warning'); return }
        $form.Close()
        $name = "$($row.Row.'Full Name')"
        $pg = Show-ProgressBox -Title ('Creating ' + $name) -Maximum 100
        try {
            $tree = @(Get-PartsBookTreeFromWeb "$($row.Row.'MS Book No')" "$($row.Row.Volume)")
            $figTotal = 0; foreach ($s in $tree) { $figTotal += @($s.Figures).Count }
            $pg.Set('Tree fetched (' + $figTotal + ' figures). Downloading + merging...', 20)
            $res = Build-BookFromTree -BookName $name -MsBookNo "$($row.Row.'MS Book No')" -Volume "$($row.Row.Volume)" -tree $tree
            $pg.Set('Building workbook...', 90)
            $xlsx = New-BookExcel $name
            $pg.Close()
            [System.Windows.Forms.MessageBox]::Show(('Created {0}: {1} figures, {2} rows.' -f $name, $res.Figures, $res.Rows), 'Parts Books', 'OK', 'Information')
            Invoke-RefreshUi
        } catch {
            $pg.Close()
            [System.Windows.Forms.MessageBox]::Show(('Create failed: {0}' -f $_.Exception.Message), 'Parts Books', 'OK', 'Error')
        }
    } 'Success'
    $btnGo.Location = New-Object System.Drawing.Point(12, 455); $btnGo.Size = New-Object System.Drawing.Size(160, 36)
    $form.Controls.Add($btnGo)
    $btnClose = New-Button 'Close' { $form.Close() } ''
    $btnClose.Location = New-Object System.Drawing.Point(700, 455); $btnClose.Size = New-Object System.Drawing.Size(120, 36)
    $form.Controls.Add($btnClose)
    [void]$form.ShowDialog()
}

function Show-FigureConvertDialog {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Select figure HTML files'
    $dlg.Filter = 'HTML Files (*.html;*.htm)|*.html;*.htm'
    $dlg.Multiselect = $true
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $results = New-Object System.Collections.Generic.List[object]
    foreach ($f in $dlg.FileNames) {
        try {
            $rows = @(Parse-FigureHtml (Read-TextFileUtf8 $f))
            $results.Add([pscustomobject]@{ Name = [System.IO.Path]::GetFileNameWithoutExtension($f); Rows = $rows })
        } catch { Write-Log ('Figure convert {0} failed: {1}' -f $f, $_.Exception.Message) }
    }
    if ($results.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No figures converted.', 'Convert', 'OK', 'Warning'); return }
    $dir = Show-FolderPicker
    if (-not $dir) { return }
    $n = 0
    foreach ($r in $results) {
        $csv = @($r.Rows | Select-Object @{n = 'NO.'; e = { $_.No } }, @{n = 'STOCK NO.'; e = { $_.StockNo } }, @{n = 'PART DESCRIPTION'; e = { $_.PartDescription } }, @{n = 'PART NO.'; e = { $_.PartNo } }, @{n = 'REF.'; e = { $_.Ref } }, @{n = 'CAGE'; e = { $_.Cage } })
        Write-CsvRows (Join-Path $dir ($r.Name + '.csv')) $csv
        $n++
    }
    [System.Windows.Forms.MessageBox]::Show(('Converted {0} figure(s) to CSV in {1}.' -f $n, $dir), 'Convert', 'OK', 'Information')
}
function Show-FolderPicker {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Select a folder'
    if ($dlg.ShowDialog() -eq 'OK') { return $dlg.SelectedPath }
    return ''
}

# ==============================================================================
# Dashboard tab
# ==============================================================================
function Setup-DashboardTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.AutoScroll = $true; $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $tab.Controls.Add($root)
    $lblStats = New-Object System.Windows.Forms.Label
    $lblStats.Location = New-Object System.Drawing.Point(12, 8); $lblStats.Size = New-Object System.Drawing.Size(1000, 110)
    $lblStats.Font = New-Object System.Drawing.Font('Consolas', 10)
    $root.Controls.Add($lblStats)
    $btnRow = New-Object System.Windows.Forms.FlowLayoutPanel
    $btnRow.Location = New-Object System.Drawing.Point(12, 130); $btnRow.Size = New-Object System.Drawing.Size(1100, 120)
    $btnRow.FlowDirection = 'LeftToRight'; $btnRow.WrapContents = $true
    $root.Controls.Add($btnRow)
    $actions = @(
        @{ Text = 'New Reactive Call'; Style = 'Primary'; Cb = { New-ReactiveJob } }
        @{ Text = 'New Work Order'; Style = 'Primary'; Cb = { New-WorkOrderJob } }
        @{ Text = 'Look Up Work Orders'; Style = 'Primary'; Cb = { Show-WoLookupDialog } }
        @{ Text = 'Fetch PM (eMARS)'; Style = 'Success'; Cb = { Show-PmFetchDialog } }
        @{ Text = 'Fetch eDAC'; Style = 'Success'; Cb = { Fetch-Edac } }
        @{ Text = 'Update Files'; Style = 'Success'; Cb = { Update-AllFilesUi } }
        @{ Text = 'Search'; Style = 'Ghost'; Cb = { $script:mainTabControl.SelectedTab = $script:tabSearch } }
        @{ Text = 'Settings'; Style = 'Ghost'; Cb = { $script:mainTabControl.SelectedTab = $script:tabSettings } }
    )
    foreach ($a in $actions) {
        $b = New-Button $a.Text $a.Cb $a.Style
        $b.Size = New-Object System.Drawing.Size(230, 40)
        $btnRow.Controls.Add($b)
    }
    $lblBudget = New-Object System.Windows.Forms.Label
    $lblBudget.Location = New-Object System.Drawing.Point(12, 262); $lblBudget.Size = New-Object System.Drawing.Size(1100, 460)
    $lblBudget.Font = New-Object System.Drawing.Font('Consolas', 10)
    $root.Controls.Add($lblBudget)
    $script:dashboardRefresh = {
        $today = Get-TodayKey
        $jobs = @(Get-Jobs)
        $jobToday = 0
        foreach ($j in $jobs) { $jd = ''; try { $jd = [datetime]::Parse($j.createdAt).ToString('yyyy-MM-dd') } catch {}; if ($jd -eq $today) { $jobToday++ } }
        $pmDone = 0; $pmTotal = 0
        foreach ($m in Get-PmMachines) { if ((Get-DateKey $m.checklistDate) -eq $today) { $pmTotal += @($m.Tasks).Count; foreach ($t in Get-PmSelectedTasks $m) { $pmDone++ } } }
        $missed = @(Get-MissedBreaks $today).Count
        $budget = Get-WorkBudgetText
        $rows = @(Get-PartsRoomRows)
        $lblStats.Text = ("TODAY — {0}    Technician: {1}`r`n`r`nJobs: {2}    PM tasks done: {3}/{4}    Missed breaks: {5}    Parts room: {6} parts" -f $today, "$($script:config.WorkTracking.TechnicianName)", $jobToday, $pmDone, $pmTotal, $missed, $rows.Count)
        $lblBudget.Text = ("{0}`r`n`r`n{1}" -f $budget.Text, (Get-JobTotalsText))
    }
    Register-RefreshCallback $tab.Name { & $script:dashboardRefresh }
}
function New-ReactiveJob {
    $result = Show-JobEditor $null 'reactive'
    if ($result -and $result.Action -eq 'save') { $jobs = [System.Collections.ArrayList]@(Get-Jobs); [void]$jobs.Add($result.Job); $script:state.jobs = @($jobs); Save-Jobs; Invoke-RefreshUi }
}
function New-WorkOrderJob {
    $result = Show-JobEditor $null 'workorder'
    if ($result -and $result.Action -eq 'save') { $jobs = [System.Collections.ArrayList]@(Get-Jobs); [void]$jobs.Add($result.Job); $script:state.jobs = @($jobs); Save-Jobs; Invoke-RefreshUi }
}
function Fetch-Edac {
    $url = "$($script:config.WorkTracking.eDacUrl)".Trim()
    if (-not $url) { [System.Windows.Forms.MessageBox]::Show('No eDAC URL configured. Set it under Settings, or use Paste HTML.', 'eDAC', 'OK', 'Warning'); return }
    $pg = Show-ProgressBox -Title 'Fetching eDAC' -Maximum 100
    try {
        $html = Invoke-PmHttpGet -Url $url -TimeoutSec 60
        $pg.Set('Parsing...', 80)
        $saved = @(New-WorksheetFromHtml $html 'url')
        $pg.Close()
        [System.Windows.Forms.MessageBox]::Show(('Imported {0} date(s).' -f $saved.Count), 'eDAC', 'OK', 'Information')
        Invoke-RefreshUi
    } catch {
        $pg.Close()
        [System.Windows.Forms.MessageBox]::Show(('Fetch failed: {0}' -f $_.Exception.Message), 'eDAC', 'OK', 'Error')
    }
}
function Update-AllFilesUi {
    $pg = Show-ProgressBox -Title 'Update Files' -Maximum 100
    $pg.Set('Updating same-day + parts room + books...', 50)
    try { $summary = Update-AllFiles } catch { $summary = ('Update error: ' + $_.Exception.Message) }
    $pg.Close()
    [System.Windows.Forms.MessageBox]::Show($summary, 'Update Files', 'OK', 'Information')
    Invoke-RefreshUi
}

# ==============================================================================
# Search tab
# ==============================================================================
function Setup-SearchTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $tab.Controls.Add($root)
    $y = 8
    $lblNsn = New-Object System.Windows.Forms.Label
    $lblNsn.Text = 'NSN:'; $lblNsn.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblNsn.Size = New-Object System.Drawing.Size(40, 20)
    $root.Controls.Add($lblNsn)
    $txtNsn = New-Object System.Windows.Forms.TextBox
    $txtNsn.Location = New-Object System.Drawing.Point(55, $y); $txtNsn.Size = New-Object System.Drawing.Size(150, 24)
    $root.Controls.Add($txtNsn)
    $lblOem = New-Object System.Windows.Forms.Label
    $lblOem.Text = 'OEM:'; $lblOem.Location = New-Object System.Drawing.Point(215, ($y + 4)); $lblOem.Size = New-Object System.Drawing.Size(40, 20)
    $root.Controls.Add($lblOem)
    $txtOem = New-Object System.Windows.Forms.TextBox
    $txtOem.Location = New-Object System.Drawing.Point(258, $y); $txtOem.Size = New-Object System.Drawing.Size(150, 24)
    $root.Controls.Add($txtOem)
    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = 'Description:'; $lblDesc.Location = New-Object System.Drawing.Point(418, ($y + 4)); $lblDesc.Size = New-Object System.Drawing.Size(80, 20)
    $root.Controls.Add($lblDesc)
    $txtDesc = New-Object System.Windows.Forms.TextBox
    $txtDesc.Location = New-Object System.Drawing.Point(500, $y); $txtDesc.Size = New-Object System.Drawing.Size(260, 24)
    $root.Controls.Add($txtDesc)
    $btnSearch = New-Button 'Search' { Invoke-Search } 'Primary'
    $btnSearch.Location = New-Object System.Drawing.Point(775, ($y - 3)); $btnSearch.Size = New-Object System.Drawing.Size(110, 34)
    $root.Controls.Add($btnSearch)
    $btnClear = New-Button 'Clear' { $txtNsn.Text = ''; $txtOem.Text = ''; $txtDesc.Text = ''; $txtNsn.Focus() } ''
    $btnClear.Location = New-Object System.Drawing.Point(895, ($y - 3)); $btnClear.Size = New-Object System.Drawing.Size(80, 34)
    $root.Controls.Add($btnClear)
    $y += 42
    $cmbBook = New-Object System.Windows.Forms.ComboBox
    $cmbBook.Location = New-Object System.Drawing.Point(55, $y); $cmbBook.Size = New-Object System.Drawing.Size(330, 24); $cmbBook.DropDownStyle = 'DropDownList'
    [void]$cmbBook.Items.Add('(All Books)')
    foreach ($b in @(Get-SearchableBooks)) { [void]$cmbBook.Items.Add($b) }
    $cmbBook.SelectedIndex = 0
    $root.Controls.Add($cmbBook)
    $lblBook = New-Object System.Windows.Forms.Label
    $lblBook.Text = 'Book:'; $lblBook.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblBook.Size = New-Object System.Drawing.Size(40, 20)
    $root.Controls.Add($lblBook)
    $cmbSection = New-Object System.Windows.Forms.ComboBox
    $cmbSection.Location = New-Object System.Drawing.Point(455, $y); $cmbSection.Size = New-Object System.Drawing.Size(305, 24); $cmbSection.DropDownStyle = 'DropDownList'
    [void]$cmbSection.Items.Add('(All Sections)')
    $cmbSection.SelectedIndex = 0
    $root.Controls.Add($cmbSection)
    $lblSec = New-Object System.Windows.Forms.Label
    $lblSec.Text = 'Section:'; $lblSec.Location = New-Object System.Drawing.Point(400, ($y + 4)); $lblSec.Size = New-Object System.Drawing.Size(50, 20)
    $root.Controls.Add($lblSec)
    $cmbBook.Add_SelectedIndexChanged({
        $cmbSection.Items.Clear()
        [void]$cmbSection.Items.Add('(All Sections)')
        if ($cmbBook.SelectedIndex -gt 0) { foreach ($s in @(Get-SectionsForBook $cmbBook.Text)) { [void]$cmbSection.Items.Add($s) } }
        $cmbSection.SelectedIndex = 0
    })
    $y += 34
    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Location = New-Object System.Drawing.Point(12, $y); $lblCount.Size = New-Object System.Drawing.Size(700, 22)
    $root.Controls.Add($lblCount)
    $y += 26
    $lblAv = New-Object System.Windows.Forms.Label
    $lblAv.Text = 'Availability'; $lblAv.Location = New-Object System.Drawing.Point(12, $y); $lblAv.Size = New-Object System.Drawing.Size(200, 20); $lblAv.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $root.Controls.Add($lblAv)
    $y += 24
    $lvAvail = New-ListView -X 12 -Y $y -W 1160 -H 150 -Columns @('Part (NSN)', 'Description', 'QTY', 'Location', 'OEM 1') -Widths @{ 0 = 140; 1 = 500; 2 = 55; 3 = 170; 4 = 140 }
    $root.Controls.Add($lvAvail)
    $y += 158
    $lblSd = New-Object System.Windows.Forms.Label
    $lblSd.Text = 'Same Day Parts Availability'; $lblSd.Location = New-Object System.Drawing.Point(12, $y); $lblSd.Size = New-Object System.Drawing.Size(260, 20); $lblSd.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $root.Controls.Add($lblSd)
    $y += 24
    $lvSame = New-ListView -X 12 -Y $y -W 1160 -H 150 -Columns @('Part (NSN)', 'Description', 'QTY', 'Location', 'OEM 1', 'Site Name') -Widths @{ 0 = 140; 1 = 460; 2 = 55; 3 = 150; 4 = 130; 5 = 220 }
    $root.Controls.Add($lvSame)
    $y += 158
    $lblXr = New-Object System.Windows.Forms.Label
    $lblXr.Text = 'Cross Reference'; $lblXr.Location = New-Object System.Drawing.Point(12, $y); $lblXr.Size = New-Object System.Drawing.Size(260, 20); $lblXr.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $root.Controls.Add($lblXr)
    $y += 24
    $lvXref = New-ListView -X 12 -Y $y -W 1160 -H 220 -Columns @('Handbook', 'Section', 'NO.', 'Part Description', 'REF.', 'Stock No.', 'Part No.', 'CAGE', 'Location', 'QTY') -Widths @{ 0 = 210; 1 = 130; 2 = 45; 3 = 320; 4 = 90; 5 = 130; 6 = 120; 7 = 60; 8 = 150; 9 = 45 }
    $root.Controls.Add($lvXref)
    $y += 230
    $btnTake = New-Button 'Take Part(s) Out' {
        $picked = New-Object System.Collections.Generic.List[string]
        foreach ($lv in @($lvAvail, $lvSame)) {
            foreach ($item in $lv.SelectedItems) {
                $picked.Add(('{0}  ({1})' -f $item.SubItems[0].Text, $item.SubItems[1].Text))
            }
        }
        if ($picked.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Select parts in the Availability or Same Day grids first.', 'Take Parts Out', 'OK', 'Information'); return }
        [System.Windows.Forms.MessageBox]::Show(('Selected parts to take out:`r`n`r`n{0}' -f ($picked -join "`r`n")), 'Take Parts Out', 'OK', 'Information')
    } 'Success'
    $btnTake.Location = New-Object System.Drawing.Point(12, $y); $btnTake.Size = New-Object System.Drawing.Size(160, 36)
    $root.Controls.Add($btnTake)
    $btnLog = New-Button 'Log Parts on Job' {
        $picked = New-Object System.Collections.Generic.List[object]
        foreach ($lv in @($lvAvail, $lvSame)) {
            foreach ($item in $lv.SelectedItems) {
                $maxQ = 0; [void][int]::TryParse($item.SubItems[2].Text, [ref]$maxQ)
                if ($maxQ -lt 1) { $maxQ = 1 }
                $q = Show-InputBox ('Quantity for {0} (max {1}):' -f $item.SubItems[0].Text, $maxQ) 'Quantity' '1'
                if ($null -eq $q) { continue }
                $qty = 0
                if (-not [int]::TryParse($q, [ref]$qty) -or $qty -lt 1 -or $qty -gt $maxQ) { continue }
                $picked.Add([pscustomobject]@{ PartNumber = $item.SubItems[0].Text; Description = $item.SubItems[1].Text; Quantity = $qty; OEMNumber = $item.SubItems[4].Text; Source = $(if ($lv -eq $lvSame) { $item.SubItems[5].Text + ' (Same Day)' } else { 'Local Parts Room' }) })
            }
        }
        if ($picked.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Select parts first.', 'Log Parts', 'OK', 'Information'); return }
        $job = New-JobObject 'reactive'
        $job.parts = @($picked.ToArray())
        if ($picked.Count -eq 1) { $job.description = ('Installed part {0}' -f $picked[0].PartNumber) }
        else { $job.description = ('Installed {0} parts' -f $picked.Count) }
        $result = Show-JobEditor $job 'reactive'
        if ($result -and $result.Action -eq 'save') { $jobs = [System.Collections.ArrayList]@(Get-Jobs); [void]$jobs.Add($result.Job); $script:state.jobs = @($jobs); Save-Jobs; Invoke-RefreshUi }
    } 'Primary'
    $btnLog.Location = New-Object System.Drawing.Point(185, $y); $btnLog.Size = New-Object System.Drawing.Size(170, 36)
    $root.Controls.Add($btnLog)
    $btnOpen = New-Button 'Open Figures' {
        $groups = New-Object "System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[string]]"
        foreach ($item in $lvXref.SelectedItems) {
            $book = $item.SubItems[0].Text
            $ref = $item.SubItems[4].Text
            $no = $item.SubItems[2].Text
            if (-not $groups.ContainsKey("$book|$ref")) { $groups["$book|$ref"] = New-Object System.Collections.Generic.List[string] }
            if ($no) { $groups["$book|$ref"].Add($no) }
        }
        if ($groups.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Select cross-reference rows first.', 'Figures', 'OK', 'Information'); return }
        $opened = 0
        foreach ($key in $groups.Keys) {
            $parts = $key.Split('|')
            $book = $script:config.Books.($parts[0])
            if (-not $book) { continue }
            $figFile = Join-Path (Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) 'HTML and CSV Files') ($parts[1] + '.html')
            if (-not (Test-Path $figFile)) { continue }
            # inject highlight script for the selected NO.s then open
            $html = Read-TextFileUtf8 $figFile
            $nos = ($groups[$key].ToArray() | ForEach-Object { '"' + $_ + '"' }) -join ','
            $inject = "<style>tr.pm-highlight-row,tr.pm-highlight-row td{background-color:#ffff99 !important;}</style><script>var t=[" + $nos + "];var rows=document.querySelectorAll('tr');for(var i=0;i<rows.length;i++){var c=rows[i].cells[0];if(!c)continue;var v=(c.innerText||'').trim();for(var j=0;j<t.length;j++){if(v===t[j])rows[i].className=(rows[i].className||'')+' pm-highlight-row';}}</script>"
            if ($html -match '(?i)</body>') { $html = $html -replace '(?i)</body>', ($inject + '</body>') } else { $html = $html + $inject }
            $tmp = Join-Path $env:TEMP ('pm_fig_{0}.html' -f [guid]::NewGuid().ToString('N'))
            Write-TextFileUtf8 $tmp $html
            Start-Process $tmp
            $opened++
        }
        if ($opened -eq 0) { [System.Windows.Forms.MessageBox]::Show('Figure files not found for the selected rows.', 'Figures', 'OK', 'Warning') }
    } 'Primary'
    $btnOpen.Location = New-Object System.Drawing.Point(368, $y); $btnOpen.Size = New-Object System.Drawing.Size(150, 36)
    $root.Controls.Add($btnOpen)
    $script:searchState = [pscustomobject]@{ Results = $null }
    $script:searchRefresh = { Invoke-Search }
    function Invoke-Search {
        $book = ''; $section = ''
        if ($cmbBook.SelectedIndex -gt 0) { $book = $cmbBook.Text }
        if ($cmbSection.SelectedIndex -gt 0) { $section = $cmbSection.Text }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $results = Search-Parts -Nsn $txtNsn.Text -Oem $txtOem.Text -Description $txtDesc.Text -Book $book -Section $section
        $sw.Stop()
        $lvAvail.Items.Clear(); $lvSame.Items.Clear(); $lvXref.Items.Clear()
        foreach ($r in $results.Availability) { [void](Add-ListViewRow $lvAvail @("$($r.PartNumber)", "$($r.Description)", "$($r.Quantity)", "$($r.Location)", "$($r.OemNumber)") $r) }
        foreach ($r in $results.SameDay) { [void](Add-ListViewRow $lvSame @("$($r.PartNumber)", "$($r.Description)", "$($r.Quantity)", "$($r.Location)", "$($r.OemNumber)", "$($r.Source)") $r) }
        foreach ($r in $results.CrossRef) { [void](Add-ListViewRow $lvXref @("$($r.Handbook)", "$($r.SectionName)", "$($r.No)", "$($r.PartDescription)", "$($r.Ref)", "$($r.StockNo)", "$($r.PartNo)", "$($r.Cage)", "$($r.Location)", "$($r.Qty)") $r) }
        $lblCount.Text = ('{0} avail · {1} same-day · {2} cross-ref   ({3} ms)' -f @($results.Availability).Count, @($results.SameDay).Count, @($results.CrossRef).Count, $sw.ElapsedMilliseconds)
    }
    $txtNsn.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { Invoke-Search } })
    $txtOem.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { Invoke-Search } })
    $txtDesc.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { Invoke-Search } })
    Register-RefreshCallback $tab.Name { }
}

# ==============================================================================
# Work Tracking tab
# ==============================================================================
function Setup-WorkTrackingTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $script:wtSubTab = New-Object System.Windows.Forms.TabControl
    $script:wtSubTab.Dock = 'Fill'
    $tab.Controls.Add($script:wtSubTab)
    $pJob = New-Object System.Windows.Forms.TabPage('Job Log')
    $pJob.Tag = 'joblog'
    $pPm = New-Object System.Windows.Forms.TabPage('PM Checklist')
    $pPm.Tag = 'pm'
    $pWs = New-Object System.Windows.Forms.TabPage('Weekly Worksheet')
    $pWs.Tag = 'ws'
    $pHist = New-Object System.Windows.Forms.TabPage('Historian')
    $pHist.Tag = 'hist'
    foreach ($p in @($pJob, $pPm, $pWs, $pHist)) { [void]$script:wtSubTab.TabPages.Add($p) }
    Setup-JobLogSubTab $pJob
    Setup-PmSubTab $pPm
    Setup-WorksheetSubTab $pWs
    Setup-HistorianSubTab $pHist
    foreach ($p in $script:wtSubTab.TabPages) { if ($p.Tag -eq $script:config.Ui.LastSubTab) { $script:wtSubTab.SelectedTab = $p } }
    $script:wtSubTab.Add_SelectedIndexChanged({ Save-UiState })
}

function Setup-JobLogSubTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(10)
    $tab.Controls.Add($root)
    $y = 6
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Location = New-Object System.Drawing.Point(6, $y); $toolbar.Size = New-Object System.Drawing.Size(1200, 42)
    $toolbar.FlowDirection = 'LeftToRight'; $toolbar.WrapContents = $false
    $root.Controls.Add($toolbar)
    foreach ($b in @(
        @{ Text = '+ New Reactive Call'; Style = 'Primary'; Cb = { New-ReactiveJob } },
        @{ Text = '+ New Work Order'; Style = 'Primary'; Cb = { New-WorkOrderJob } },
        @{ Text = 'Refresh'; Style = 'Ghost'; Cb = { Invoke-RefreshUi } },
        @{ Text = 'Send all ready'; Style = 'Success'; Cb = {
            $res = Send-AllReadyJobs
            [System.Windows.Forms.MessageBox]::Show(('Sent: {0}  Skipped: {1}{2}' -f $res.Sent, $res.Skipped, $(if ($res.Skipped) { "`r`n`r`n" + ($res.Reasons -join "`r`n") } else { '' })), 'Send all ready', 'OK', 'Information')
            Invoke-RefreshUi
        } }
    )) {
        $btn = New-Button $b.Text $b.Cb $b.Style
        $btn.Size = New-Object System.Drawing.Size($(if ($b.Text.Length -gt 14) { 190 } else { 150 }), 34)
        $toolbar.Controls.Add($btn)
    }
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = '  Date:'; $lblDate.AutoSize = $true; $lblDate.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $toolbar.Controls.Add($lblDate)
    $script:jobLogDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:jobLogDatePicker.Size = New-Object System.Drawing.Size(130, 24)
    $script:jobLogDatePicker.Format = 'Custom'; $script:jobLogDatePicker.CustomFormat = 'yyyy-MM-dd'
    try { $script:jobLogDatePicker.Value = [datetime]::ParseExact($script:config.Ui.JobLogDate, 'yyyy-MM-dd', $null) } catch {}
    $toolbar.Controls.Add($script:jobLogDatePicker)
    $btnToday = New-Button 'Today' { $script:jobLogDatePicker.Value = Get-Date } 'Ghost'
    $btnToday.Size = New-Object System.Drawing.Size(90, 34)
    $toolbar.Controls.Add($btnToday)
    $y += 48
    $script:jobListView = New-ListView -X 6 -Y $y -W 1200 -H 320 -Columns @('Kind', 'Machine', 'Date', 'Start', 'End', 'Hrs', 'WO#', 'Parts', 'Description', 'Status', 'Timer') -Widths @{ 0 = 100; 1 = 90; 2 = 90; 3 = 55; 4 = 55; 5 = 55; 6 = 90; 7 = 50; 8 = 330; 9 = 70; 10 = 90 }
    $script:jobListView.MultiSelect = $false
    $root.Controls.Add($script:jobListView)
    $y += 330
    $lblBudget = New-Object System.Windows.Forms.Label
    $lblBudget.Location = New-Object System.Drawing.Point(6, $y); $lblBudget.Size = New-Object System.Drawing.Size(410, 250)
    $lblBudget.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $root.Controls.Add($lblBudget)
    $lblTotals = New-Object System.Windows.Forms.Label
    $lblTotals.Location = New-Object System.Drawing.Point(424, $y); $lblTotals.Size = New-Object System.Drawing.Size(390, 250)
    $lblTotals.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $root.Controls.Add($lblTotals)
    $script:breaksListView = New-ListView -X 822 -Y $y -W 384 -H 216 -Columns @('', 'Type', 'Start', 'Min', 'Notes') -Widths @{ 0 = 34; 1 = 110; 2 = 50; 3 = 44; 4 = 140 }
    $root.Controls.Add($script:breaksListView)
    $btnSeed = New-Button 'Seed Today' { Initialize-TodaysBreaks; Invoke-RefreshUi } 'Ghost'
    $btnSeed.Location = New-Object System.Drawing.Point(822, ($y + 222)); $btnSeed.Size = New-Object System.Drawing.Size(90, 28)
    $root.Controls.Add($btnSeed)
    $btnStartBreak = New-Button 'Start' {
        $tag = Get-SelectedListViewTag $script:breaksListView
        if (-not $tag) { return }
        if ($tag.startTime) { [System.Windows.Forms.MessageBox]::Show('That break already started.', 'Break', 'OK', 'Information'); return }
        $mins = 0
        foreach ($s in Get-ConfiguredBreakSchedule) { if ($s.Type -eq $tag.type) { $mins = [int]$s.Minutes } }
        if ($mins -eq 0) { $mins = 15 }
        $tag.startTime = (Get-Date).ToString('HH:mm')
        Save-Breaks
        Show-BreakTimerForm $tag $mins
        Invoke-RefreshUi
    } 'Success'
    $btnStartBreak.Location = New-Object System.Drawing.Point(920, ($y + 222)); $btnStartBreak.Size = New-Object System.Drawing.Size(70, 28)
    $root.Controls.Add($btnStartBreak)
    $btnFinishBreak = New-Button 'Finish' {
        $tag = Get-SelectedListViewTag $script:breaksListView
        if (-not $tag -or -not $tag.startTime) { [System.Windows.Forms.MessageBox]::Show('That break has not started.', 'Break', 'OK', 'Information'); return }
        $mins = [Math]::Max(1, [Math]::Round(((Get-Date) - [datetime]::ParseExact($tag.startTime, 'HH:mm', $null)).TotalMinutes))
        $tag.durationMin = $mins
        Save-Breaks
        Invoke-RefreshUi
    } 'Warn'
    $btnFinishBreak.Location = New-Object System.Drawing.Point(996, ($y + 222)); $btnFinishBreak.Size = New-Object System.Drawing.Size(70, 28)
    $root.Controls.Add($btnFinishBreak)
    $btnAddBreak = New-Button 'Add' {
        $b = Show-BreakEditor $null
        if ($b) { $list = [System.Collections.ArrayList]@(Get-Breaks); [void]$list.Add($b); $script:state.breaks = @($list); Save-Breaks; Invoke-RefreshUi }
    } 'Ghost'
    $btnAddBreak.Location = New-Object System.Drawing.Point(1072, ($y + 222)); $btnAddBreak.Size = New-Object System.Drawing.Size(60, 28)
    $root.Controls.Add($btnAddBreak)
    $btnRmBreak = New-Button 'Remove' {
        $tag = Get-SelectedListViewTag $script:breaksListView
        if (-not $tag) { return }
        if ([System.Windows.Forms.MessageBox]::Show('Remove this break?', 'Break', 'YesNo', 'Question') -ne 'Yes') { return }
        $keep = @(Get-Breaks | Where-Object { $_.id -ne $tag.id })
        Push-Undo ('Removed break ' + $tag.type) { $list = [System.Collections.ArrayList]@(Get-Breaks); [void]$list.Add($tag); $script:state.breaks = @($list); Save-Breaks }
        $script:state.breaks = $keep
        Save-Breaks
        Invoke-RefreshUi
    } 'Danger'
    $btnRmBreak.Location = New-Object System.Drawing.Point(1138, ($y + 222)); $btnRmBreak.Size = New-Object System.Drawing.Size(60, 28)
    $root.Controls.Add($btnRmBreak)
    $btnMissed = New-Button 'Missed?' {
        $missed = @(Get-MissedBreaks (Get-TodayKey))
        [System.Windows.Forms.MessageBox]::Show(('{0} break(s) not started today.' -f $missed.Count), 'Missed Breaks', 'OK', 'Information')
    } 'Ghost'
    $btnMissed.Location = New-Object System.Drawing.Point(822, ($y + 256)); $btnMissed.Size = New-Object System.Drawing.Size(90, 28)
    $root.Controls.Add($btnMissed)
    $script:jobLogDatePicker.Add_ValueChanged({ Save-UiState; Invoke-RefreshUi })
    $script:jobListView.Add_DoubleClick({
        $job = Get-SelectedListViewTag $script:jobListView
        if (-not $job) { return }
        $result = Show-JobEditor $job $job.kind
        if ($result -and $result.Action -eq 'delete') {
            $keep = @(Get-Jobs | Where-Object { $_.id -ne $job.id })
            Push-Undo ('Deleted job ' + $job.machineId) { $list = [System.Collections.ArrayList]@(Get-Jobs); [void]$list.Add($job); $script:state.jobs = @($list); Save-Jobs }
            $script:state.jobs = $keep
            Save-Jobs
            Invoke-RefreshUi
        } elseif ($result -and $result.Action -eq 'save') {
            $list = New-Object System.Collections.Generic.List[object]
            foreach ($j in @(Get-Jobs)) { if ($j.id -eq $job.id) { $list.Add($result.Job) } else { $list.Add($j) } }
            $script:state.jobs = @($list.ToArray())
            Save-Jobs
            Invoke-RefreshUi
        }
    })
    Register-RefreshCallback $tab.Name {
        Initialize-TodaysBreaks
        $dateKey = $script:jobLogDatePicker.Value.ToString('yyyy-MM-dd')
        $jobs = @(Get-Jobs)
        $shown = New-Object System.Collections.Generic.List[object]
        foreach ($j in $jobs) {
            $jd = ''; try { $jd = [datetime]::Parse($j.createdAt).ToString('yyyy-MM-dd') } catch {}
            $timerActive = (Get-JobTimerState $j) -in @('running', 'paused')
            if ($jd -eq $dateKey -or -not $j.sentToHistorian -or $timerActive) { $shown.Add($j) }
        }
        $script:jobListView.Items.Clear()
        foreach ($j in $shown) {
            $h = Get-JobHours $j
            $tSec = Get-JobTimerElapsedSeconds $j
            $tState = Get-JobTimerState $j
            $timerText = 'START'
            if ($tState -eq 'running') { $timerText = ('> {0}' -f (Format-Timer $tSec)) }
            elseif ($tState -eq 'paused') { $timerText = ('II {0}' -f (Format-Timer $tSec)) }
            elseif ($tState -eq 'finished') { $timerText = ('OK {0}' -f (Format-Timer $tSec)) }
            [void](Add-ListViewRow $script:jobListView @($(if ($j.kind -eq 'workorder') { 'WORK ORDER' } else { 'REACTIVE' }), "$($j.machineId)", $jd, "$($j.startTime)", "$($j.endTime)", $(if ($null -ne $h) { (Format-Hours $h) } else { '' }), "$($j.workOrderNo)", [string]@($j.parts).Count, "$($j.description)", $(if ($j.sentToHistorian) { 'SENT' } else { 'DRAFT' }), $timerText) $j)
        }
        $budget = Get-WorkBudgetText
        $lblBudget.Text = $budget.Text
        if ($budget.Grievance) { $lblBudget.ForeColor = [System.Drawing.Color]::FromArgb(231, 76, 60) } else { $lblBudget.ForeColor = [System.Drawing.Color]::FromArgb(44, 62, 80) }
        $lblTotals.Text = Get-JobTotalsText
        $script:breaksListView.Items.Clear()
        foreach ($b in Get-TodaysBreaks) {
            $state = if ([int]$b.durationMin -gt 0) { [char]0x2713 } elseif ($b.startTime) { [char]0x25CF } else { '>' }
            [void](Add-ListViewRow $script:breaksListView @([string]$state, "$($b.type)", "$($b.startTime)", [string][int]$b.durationMin, "$($b.notes)") $b)
        }
    }
}
function Format-Timer([int]$sec) {
    $h = [Math]::Floor($sec / 3600); $m = [Math]::Floor(($sec % 3600) / 60); $s = $sec % 60
    if ($h -gt 0) { return ('{0}:{1:D2}:{2:D2}' -f $h, $m, $s) }
    return ('{0}:{1:D2}' -f $m, $s)
}

function Setup-PmSubTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(10)
    $tab.Controls.Add($root)
    $y = 6
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Location = New-Object System.Drawing.Point(6, $y); $toolbar.Size = New-Object System.Drawing.Size(1200, 42)
    $toolbar.FlowDirection = 'LeftToRight'; $toolbar.WrapContents = $false
    $root.Controls.Add($toolbar)
    foreach ($b in @(
        @{ Text = '+ Import PM Checklist (HTML)'; Style = 'Primary'; Cb = { Import-PmFromClipboardUi } },
        @{ Text = '+ Fetch from eMARS'; Style = 'Primary'; Cb = { Show-PmFetchDialog } },
        @{ Text = 'Import Archive Files'; Style = 'Success'; Cb = { Import-PmArchiveUi } },
        @{ Text = 'Reload'; Style = 'Ghost'; Cb = { $script:state.Remove('pmMachines'); Invoke-RefreshUi } },
        @{ Text = 'Send Checklist'; Style = 'Success'; Cb = { Send-PmUi } }
    )) {
        $btn = New-Button $b.Text $b.Cb $b.Style
        $btn.Size = New-Object System.Drawing.Size($(if ($b.Text.Length -gt 20) { 210 } else { 150 }), 34)
        $toolbar.Controls.Add($btn)
    }
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = '  Date:'; $lblDate.AutoSize = $true; $lblDate.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $toolbar.Controls.Add($lblDate)
    $script:pmDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:pmDatePicker.Size = New-Object System.Drawing.Size(130, 24)
    $script:pmDatePicker.Format = 'Custom'; $script:pmDatePicker.CustomFormat = 'yyyy-MM-dd'
    try { $script:pmDatePicker.Value = [datetime]::ParseExact($script:config.Ui.PmDate, 'yyyy-MM-dd', $null) } catch {}
    $toolbar.Controls.Add($script:pmDatePicker)
    $btnToday = New-Button 'Today' { $script:pmDatePicker.Value = Get-Date } 'Ghost'
    $btnToday.Size = New-Object System.Drawing.Size(90, 34)
    $toolbar.Controls.Add($btnToday)
    $y += 48
    $lblMachine = New-Object System.Windows.Forms.Label
    $lblMachine.Text = 'Machine:'; $lblMachine.Location = New-Object System.Drawing.Point(10, ($y + 4)); $lblMachine.Size = New-Object System.Drawing.Size(60, 20)
    $root.Controls.Add($lblMachine)
    $script:pmMachineCombo = New-Object System.Windows.Forms.ComboBox
    $script:pmMachineCombo.Location = New-Object System.Drawing.Point(76, $y); $script:pmMachineCombo.Size = New-Object System.Drawing.Size(340, 24); $script:pmMachineCombo.DropDownStyle = 'DropDownList'
    $root.Controls.Add($script:pmMachineCombo)
    $lblMeta = New-Object System.Windows.Forms.Label
    $lblMeta.Location = New-Object System.Drawing.Point(440, $y); $lblMeta.Size = New-Object System.Drawing.Size(700, 44)
    $lblMeta.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
    $root.Controls.Add($lblMeta)
    $y += 50
    $script:pmTaskList = New-ListView -X 6 -Y $y -W 1190 -H 400 -Columns @('Done', 'Item', 'Component', 'Power', 'Skill', 'Est', 'Time', 'Due', 'Timer') -Widths @{ 0 = 46; 1 = 50; 2 = 400; 3 = 80; 4 = 90; 5 = 50; 6 = 50; 7 = 90; 8 = 90 }
    $script:pmTaskList.CheckBoxes = $true
    $root.Controls.Add($script:pmTaskList)
    $y += 410
    $lblTotals = New-Object System.Windows.Forms.Label
    $lblTotals.Location = New-Object System.Drawing.Point(10, $y); $lblTotals.Size = New-Object System.Drawing.Size(600, 30)
    $lblTotals.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $root.Controls.Add($lblTotals)
    $btnTimer = New-Button 'Task Timer' {
        $tag = Get-SelectedListViewTag $script:pmTaskList
        if ($tag) { Show-PmTaskTimerForm $script:pmCurrentMachine $tag }
    } 'Primary'
    $btnTimer.Location = New-Object System.Drawing.Point(900, $y); $btnTimer.Size = New-Object System.Drawing.Size(130, 34)
    $root.Controls.Add($btnTimer)
    $btnHtml = New-Button 'Open Original HTML' {
        if ($script:pmCurrentMachine -and (Test-Path $script:pmCurrentMachine.htmlFile)) { Start-Process $script:pmCurrentMachine.htmlFile }
        else { [System.Windows.Forms.MessageBox]::Show('No archived HTML for this checklist.', 'PM', 'OK', 'Information') }
    } 'Ghost'
    $btnHtml.Location = New-Object System.Drawing.Point(1040, $y); $btnHtml.Size = New-Object System.Drawing.Size(156, 34)
    $root.Controls.Add($btnHtml)
    $script:pmCurrentMachine = $null
    $script:pmMachineCombo.Add_SelectedIndexChanged({
        $tag = $script:pmMachineCombo.SelectedItem
        if (-not $tag) { return }
        $script:pmCurrentMachine = $tag
        Render-PmTasks
    })
    $script:pmTaskList.Add_ItemCheck({
        param($s, $e)
        $item = $script:pmTaskList.Items[$e.Index]
        $task = $item.Tag
        if (-not $task) { return }
        $entry = Get-PmEntry $script:pmCurrentMachine $task.ItemNo
        $entry.Selected = $e.NewValue -eq 'Checked'
        Save-PmMachine $script:pmCurrentMachine
        Render-PmTotals
    })
    $script:pmTaskList.Add_DoubleClick({
        $task = Get-SelectedListViewTag $script:pmTaskList
        if (-not $task -or -not $script:pmCurrentMachine) { return }
        $entry = Get-PmEntry $script:pmCurrentMachine $task.ItemNo
        $done = Show-InputBox ('Mark complete? (yes/no) - current: {0}' -f $(if ($entry.Selected) { 'YES' } else { 'NO' }), 'Task') $(if ($entry.Selected) { 'yes' } else { 'no' }) $(if ($entry.Selected) { 'yes' } else { 'no' })
        if ($null -eq $done) { return }
        $entry.Selected = ($done -match 'y')
        $mins = Show-InputBox ('Time (min), blank = est {0}:' -f $task.EstTimeMin) 'Task time' "$(if ($null -ne $entry.CustomTimeMin) { $entry.CustomTimeMin } else { '' })"
        if ($null -ne $mins) {
            if ($mins.Trim() -eq '') { $entry.CustomTimeMin = $null }
            else { $v = 0; if ([int]::TryParse($mins, [ref]$v)) { $entry.CustomTimeMin = $v } }
        }
        Save-PmMachine $script:pmCurrentMachine
        Render-PmTasks
    })
    $script:pmDatePicker.Add_ValueChanged({ Save-UiState; Invoke-RefreshUi })
    function Render-PmTotals {
        $done = 0; $mins = 0
        foreach ($t in @($script:pmCurrentMachine.Tasks)) {
            $e = Get-PmEntry $script:pmCurrentMachine $t.ItemNo
            if ($e -and $e.Selected) { $done++; $mins += $(if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$t.EstTimeMin }) }
        }
        $lblTotals.Text = ('Done: {0} of {1}  •  {2:F2} h' -f $done, @($script:pmCurrentMachine.Tasks).Count, ($mins / 60.0))
        $script:pmTotalSelectedHours = Get-PmSelectedHoursTotal (Get-TodayKey)
    }
    function Render-PmTasks {
        $script:pmTaskList.Items.Clear()
        if (-not $script:pmCurrentMachine) { return }
        $lblMeta.Text = ('Checklist {0}  ·  Date {1}  ·  Generated {2}  ·  Skills {3}  ·  Est Open {4}h  ·  Est Today {5}h' -f $script:pmCurrentMachine.checklistNo, $script:pmCurrentMachine.checklistDate, $script:pmCurrentMachine.generatedOn, $script:pmCurrentMachine.skills, $script:pmCurrentMachine.estOpen, $script:pmCurrentMachine.estDueToday)
        foreach ($task in @($script:pmCurrentMachine.Tasks)) {
            $e = Get-PmEntry $script:pmCurrentMachine $task.ItemNo
            $displayMin = $(if ($null -ne $e.CustomTimeMin) { [int]$e.CustomTimeMin } else { [int]$task.EstTimeMin })
            $tState = if ($e.TimerState) { $e.TimerState } else { 'idle' }
            $tText = 'START'
            if ($tState -eq 'running') { $tText = '> running' }
            elseif ($tState -eq 'paused') { $tText = 'II paused' }
            elseif ($tState -eq 'finished') { $tText = 'OK' }
            $item = Add-ListViewRow $script:pmTaskList @('', "$($task.ItemNo)", "$($task.Component)", "$($task.PowerState)", "$($task.MinSkillLevel)", "$($task.EstTimeMin)", [string]$displayMin, "$($task.DueDate)", $tText) $task
            $item.Checked = [bool]$e.Selected
        }
        Render-PmTotals
    }
    Register-RefreshCallback $tab.Name {
        $dateKey = $script:pmDatePicker.Value.ToString('yyyy-MM-dd')
        $machines = @(Get-PmMachines | Where-Object { (Get-DateKey $_.checklistDate) -eq $dateKey })
        $script:pmMachineCombo.Items.Clear()
        foreach ($m in $machines) { [void]$script:pmMachineCombo.Items.Add($m) }
        if ($machines.Count) { $script:pmMachineCombo.SelectedIndex = 0 } else { $script:pmCurrentMachine = $null; Render-PmTasks; $lblMeta.Text = 'No checklists for this date.' }
    }
}
function Import-PmFromClipboardUi {
    $html = Get-ClipboardText
    if ($html.Length -lt 200) { [System.Windows.Forms.MessageBox]::Show('Copy the PM Checklist popup source first (Ctrl+U, Ctrl+A, Ctrl+C).', 'PM import', 'OK', 'Warning'); return }
    try {
        $machine = Import-PmChecklistFromHtml $html
        $script:config.Ui.PmDate = $machine.dateStamp
        Invoke-RefreshUi
    } catch { [System.Windows.Forms.MessageBox]::Show(('Import failed: {0}' -f $_.Exception.Message), 'PM import', 'OK', 'Error') }
}
function Import-PmArchiveUi {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Select PM checklist files'
    $dlg.Filter = 'PM files (*.html;*.htm;*.json)|*.html;*.htm;*.json'
    $dlg.Multiselect = $true
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $ok = 0
    foreach ($f in $dlg.FileNames) {
        try {
            if ($f -like '*.json') { [void](Import-PmChecklistFromFile $f) }
            else { [void](Import-PmChecklistFromHtml (Read-TextFileUtf8 $f)) }
            $ok++
        } catch { Write-Log ('PM archive {0} failed: {1}' -f $f, $_.Exception.Message) }
    }
    Invoke-RefreshUi
    [System.Windows.Forms.MessageBox]::Show(('Imported {0} file(s).' -f $ok), 'PM import', 'OK', 'Information')
}
function Send-PmUi {
    $dateKey = $script:pmDatePicker.Value.ToString('yyyy-MM-dd')
    $res = Send-PmChecklistToHistorian $dateKey
    if ($res.Written -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing to send for that date.', 'Send Checklist', 'OK', 'Information') }
    else { [System.Windows.Forms.MessageBox]::Show(('Sent {0} machine checklist(s) to Historian.' -f $res.Written), 'Send Checklist', 'OK', 'Information') }
}

function Setup-WorksheetSubTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(10)
    $tab.Controls.Add($root)
    $y = 6
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Location = New-Object System.Drawing.Point(6, $y); $toolbar.Size = New-Object System.Drawing.Size(1200, 42)
    $toolbar.FlowDirection = 'LeftToRight'; $toolbar.WrapContents = $false
    $root.Controls.Add($toolbar)
    foreach ($b in @(
        @{ Text = 'Fetch from eDAC'; Style = 'Primary'; Cb = { Fetch-Edac } },
        @{ Text = 'Paste HTML'; Style = 'Primary'; Cb = {
            $html = Get-ClipboardText
            if ($html.Length -lt 200) { [System.Windows.Forms.MessageBox]::Show('Copy the eDAC page source first (Ctrl+U, Ctrl+A, Ctrl+C).', 'eDAC', 'OK', 'Warning'); return }
            try { $saved = @(New-WorksheetFromHtml $html 'paste'); Invoke-RefreshUi; [System.Windows.Forms.MessageBox]::Show(('Imported {0} date(s).' -f $saved.Count), 'eDAC', 'OK', 'Information') }
            catch { [System.Windows.Forms.MessageBox]::Show(('Import failed: {0}' -f $_.Exception.Message), 'eDAC', 'OK', 'Error') }
        } },
        @{ Text = 'Sync Actual Times'; Style = 'Success'; Cb = {
            $dateKey = $script:wsDatePicker.Value.ToString('yyyy-MM-dd')
            $ws = Get-Worksheet $dateKey
            if (-not $ws) { [System.Windows.Forms.MessageBox]::Show('No worksheet loaded for that date.', 'Worksheet', 'OK', 'Information'); return }
            Sync-WorksheetActualTimes $ws $dateKey
            [void](Import-WorksheetJobsToJobLog $ws $dateKey)
            Sync-WorksheetJobHours $ws $dateKey
            Add-WorksheetPlaceholders $ws $dateKey
            Save-Worksheet $dateKey $ws
            Invoke-RefreshUi
        } },
        @{ Text = 'Send Day'; Style = 'Success'; Cb = { Send-WorksheetUi } },
        @{ Text = 'Reload'; Style = 'Ghost'; Cb = { Invoke-RefreshUi } }
    )) {
        $btn = New-Button $b.Text $b.Cb $b.Style
        $btn.Size = New-Object System.Drawing.Size($(if ($b.Text.Length -gt 14) { 180 } else { 150 }), 34)
        $toolbar.Controls.Add($btn)
    }
    $lblDate = New-Object System.Windows.Forms.Label
    $lblDate.Text = '  Date:'; $lblDate.AutoSize = $true; $lblDate.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $toolbar.Controls.Add($lblDate)
    $script:wsDatePicker = New-Object System.Windows.Forms.DateTimePicker
    $script:wsDatePicker.Size = New-Object System.Drawing.Size(130, 24)
    $script:wsDatePicker.Format = 'Custom'; $script:wsDatePicker.CustomFormat = 'yyyy-MM-dd'
    try { $script:wsDatePicker.Value = [datetime]::ParseExact($script:config.Ui.WsDate, 'yyyy-MM-dd', $null) } catch {}
    $toolbar.Controls.Add($script:wsDatePicker)
    $btnToday = New-Button 'Today' { $script:wsDatePicker.Value = Get-Date } 'Ghost'
    $btnToday.Size = New-Object System.Drawing.Size(90, 34)
    $toolbar.Controls.Add($btnToday)
    $y += 48
    $script:wsIndexList = New-ListView -X 6 -Y $y -W 380 -H 470 -Columns @('Date', 'Rows', 'Fetched') -Widths @{ 0 = 100; 1 = 55; 2 = 200 }
    $root.Controls.Add($script:wsIndexList)
    $script:wsRowList = New-ListView -X 396 -Y $y -W 810 -H 470 -Columns @('W/O #', 'Acronym', 'Class', 'Equip', 'Due', 'PM Description', 'Description', 'Est', 'Act', 'Auto', 'Flag') -Widths @{ 0 = 80; 1 = 60; 2 = 45; 3 = 45; 4 = 75; 5 = 150; 6 = 230; 7 = 45; 8 = 45; 9 = 40; 10 = 60 }
    $root.Controls.Add($script:wsRowList)
    $script:wsIndexList.Add_SelectedIndexChanged({
        $tag = Get-SelectedListViewTag $script:wsIndexList
        if (-not $tag) { return }
        Render-WsRows $tag
    })
    $script:wsRowList.Add_DoubleClick({
        $row = Get-SelectedListViewTag $script:wsRowList
        if (-not $row) { return }
        $dateKey = $script:wsDatePicker.Value.ToString('yyyy-MM-dd')
        $ws = Get-Worksheet $dateKey
        if (-not $ws) { return }
        $val = Show-InputBox ('Actual hours for {0} {1} (blank clears):' -f $row.Acronym, $row.Equipment) 'Worksheet row' "$(if ($null -ne $row.ActualTime) { $row.ActualTime } else { '' })"
        if ($null -eq $val) { return }
        if ($val.Trim() -eq '') { $row.ActualTime = $null; $row.AutoValue = $null; $row.ManualOverride = $false }
        else { $v = 0.0; if ([double]::TryParse($val, [ref]$v)) { $row.ActualTime = [Math]::Round($v, 2); $row.ManualOverride = $true } }
        $row.NeedsAudit = $false
        Save-Worksheet $dateKey $ws
        Invoke-RefreshUi
    })
    $script:wsDatePicker.Add_ValueChanged({ Save-UiState; Invoke-RefreshUi })
    function Render-WsRows($dateKey) {
        $script:wsRowList.Items.Clear()
        $ws = Get-Worksheet $dateKey
        if (-not $ws) { return }
        foreach ($r in @($ws.Rows)) {
            $act = if ($null -ne $r.ActualTime) { '{0:F2}' -f [double]$r.ActualTime } else { '' }
            $auto = if ($null -ne $r.AutoValue -and -not $r.ManualOverride) { [char]0x26A1 } else { '' }
            [void](Add-ListViewRow $script:wsRowList @("$($r.WorkOrderNo)", "$($r.Acronym)", "$($r.ClassCode)", "$($r.Equipment)", "$($r.DueDate)", "$($r.PmDescription)", "$($r.Description)", "$($r.EstimatedHrs)", $act, [string]$auto, $(if ($r.NeedsAudit) { 'AUDIT' } else { '' })) $r)
        }
    }
    Register-RefreshCallback $tab.Name {
        $dateKey = $script:wsDatePicker.Value.ToString('yyyy-MM-dd')
        $script:wsIndexList.Items.Clear()
        $dir = Get-WsDir
        if (Test-Path $dir) {
            foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter '*.json' -File | Sort-Object Name -Descending)) {
                $ws = Read-JsonFile $f.FullName $null
                if (-not $ws) { continue }
                [void](Add-ListViewRow $script:wsIndexList @($ws.Date, [string]@($ws.Rows).Count, $(if ($ws.FetchedAt) { $ws.FetchedAt } else { '' })) $ws.Date)
            }
        }
        Render-WsRows $dateKey
    }
}
function Send-WorksheetUi {
    $dateKey = $script:wsDatePicker.Value.ToString('yyyy-MM-dd')
    $ws = Get-Worksheet $dateKey
    if (-not $ws) { [System.Windows.Forms.MessageBox]::Show('No worksheet loaded for that date.', 'Send Day', 'OK', 'Information'); return }
    $audit = @($ws.Rows | Where-Object { $_.NeedsAudit }).Count
    $missed = @(Get-MissedBreaks $dateKey)
    $msg = ('Send worksheet {0} to Historian?' -f $dateKey)
    if ($audit -gt 0) { $msg += "`r`n`r`n{0} row(s) still need audit." -f $audit }
    if ($missed.Count -gt 0) {
        $msg += "`r`n`r`n{0} break(s) were not logged. They will be recorded as MISSED." -f $missed.Count
        if ([System.Windows.Forms.MessageBox]::Show($msg, 'Send Day', 'YesNo', 'Warning') -ne 'Yes') { return }
        Send-BreakMissedToHistorian $dateKey $missed
    } else {
        if ([System.Windows.Forms.MessageBox]::Show($msg, 'Send Day', 'YesNo', 'Question') -ne 'Yes') { return }
    }
    Send-WorksheetDayToHistorian $dateKey $ws
    Invoke-RefreshUi
}

function Setup-HistorianSubTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(10)
    $tab.Controls.Add($root)
    $y = 6
    $toolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $toolbar.Location = New-Object System.Drawing.Point(6, $y); $toolbar.Size = New-Object System.Drawing.Size(1200, 42)
    $toolbar.FlowDirection = 'LeftToRight'; $toolbar.WrapContents = $false
    $root.Controls.Add($toolbar)
    foreach ($b in @(
        @{ Text = 'Refresh'; Style = 'Primary'; Cb = { Invoke-RefreshUi } },
        @{ Text = 'Export Historian'; Style = 'Ghost'; Cb = {
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.FileName = 'Historian.jsonl'; $dlg.Filter = 'JSONL (*.jsonl)|*.jsonl'
            if ($dlg.ShowDialog() -eq 'OK') {
                $lines = @(Get-HistorianEvents | ForEach-Object { $_ | ConvertTo-Json -Depth 8 -Compress })
                Write-TextFileUtf8 $dlg.FileName ($lines -join "`r`n")
            }
        } },
        @{ Text = 'Generate Report'; Style = 'Success'; Cb = {
            $from = Show-InputBox 'From (yyyy-MM-dd):' 'Report' ((Get-Date).AddDays(-6).ToString('yyyy-MM-dd'))
            if ($null -eq $from) { return }
            $to = Show-InputBox 'To (yyyy-MM-dd):' 'Report' (Get-TodayKey)
            if ($null -eq $to) { return }
            $events = @(Get-HistorianEvents)
            $f = [datetime]::ParseExact($from, 'yyyy-MM-dd', $null)
            $tt = [datetime]::ParseExact($to, 'yyyy-MM-dd', $null)
            $inRange = @($events | Where-Object { $_.capturedAt -and $_.capturedAt -ge $from -and $_.capturedAt -le ($to + ' 23:59:59') })
            $text = Get-HistorianReportText -From $f -To $tt -Sections @{ Jobs = $true; Pm = $true; Worksheet = $true } -Events $inRange
            Show-ReportDialog $text
        } }
    )) {
        $btn = New-Button $b.Text $b.Cb $b.Style
        $btn.Size = New-Object System.Drawing.Size($(if ($b.Text.Length -gt 14) { 180 } else { 150 }), 34)
        $toolbar.Controls.Add($btn)
    }
    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = '  Filter:'; $lblFilter.AutoSize = $true; $lblFilter.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 0)
    $toolbar.Controls.Add($lblFilter)
    $txtFilter = New-Object System.Windows.Forms.TextBox
    $txtFilter.Size = New-Object System.Drawing.Size(260, 24)
    $toolbar.Controls.Add($txtFilter)
    $txtFilter.Add_TextChanged({ Invoke-RefreshUi })
    $y += 48
    $script:histListView = New-ListView -X 6 -Y $y -W 1200 -H 500 -Columns @('Captured', 'Kind', 'Machine', 'Event Time', 'By', 'Summary') -Widths @{ 0 = 140; 1 = 90; 2 = 100; 3 = 130; 4 = 140; 5 = 500 }
    $root.Controls.Add($script:histListView)
    $script:histListView.Add_DoubleClick({
        $e = Get-SelectedListViewTag $script:histListView
        if (-not $e) { return }
        [System.Windows.Forms.MessageBox]::Show(('{0}`r`n`r`n{1}' -f $e.summary, $e.detail), 'Historian Event', 'OK', 'Information')
    })
    Register-RefreshCallback $tab.Name {
        $script:histListView.Items.Clear()
        $filter = $txtFilter.Text
        $events = @(Get-HistorianEvents)
        $events = @($events | Sort-Object capturedAt -Descending)
        foreach ($e in $events) {
            if ($filter -and ("$($e.summary) $($e.detail) $($e.machineId)" -notlike ('*' + $filter + '*'))) { continue }
            $kind = switch ("$($e.kind)") {
                'reactive' { 'Reactive' }
                'workorder' { 'Work Order' }
                'pm.checklist' { 'PM Checklist' }
                'worksheet' { 'Worksheet' }
                'break.missed' { 'Break Missed' }
                default { "$($e.kind)" }
            }
            [void](Add-ListViewRow $script:histListView @("$($e.capturedAt)", $kind, "$($e.machineId)", "$($e.eventTime)", "$($e.capturedBy)", "$($e.summary)") $e)
        }
    }
}
function Show-ReportDialog([string]$text) {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Report'; $form.Size = New-Object System.Drawing.Size(900, 700)
    $form.StartPosition = 'CenterScreen'
    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Multiline = $true; $txt.ScrollBars = 'Both'; $txt.WordWrap = $false
    $txt.Dock = 'Fill'; $txt.Font = New-Object System.Drawing.Font('Consolas', 9)
    $txt.Text = $text
    $form.Controls.Add($txt)
    $btnSave = New-Button 'Save...' {
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.FileName = ('Report_{0}.txt' -f (Get-TodayKey)); $dlg.Filter = 'Text (*.txt)|*.txt'
        if ($dlg.ShowDialog() -eq 'OK') { Write-TextFileUtf8 $dlg.FileName $txt.Text }
    } 'Primary'
    $btnSave.Dock = 'Bottom'
    $form.Controls.Add($btnSave)
    $btnClose = New-Button 'Close' { $form.Close() } ''
    $btnClose.Dock = 'Bottom'
    $form.Controls.Add($btnClose)
    [void]$form.ShowDialog()
}

# ==============================================================================
# Actions tab
# ==============================================================================
function Setup-ActionsTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $tab.Controls.Add($root)
    $actions = @(
        @{ Text = 'Update Files (same-day + local + books)'; Style = 'Success'; Cb = { Update-AllFilesUi } }
        @{ Text = 'Update Parts Books'; Style = 'Primary'; Cb = {
            $pg = Show-ProgressBox -Title 'Updating Parts Books' -Maximum 100
            $pg.Set('Matching sections against the parts room...', 50)
            $res = Update-BooksFromPartsRoom
            $pg.Close()
            [System.Windows.Forms.MessageBox]::Show(('Updated {0} part(s).' -f $res.TotalParts), 'Update Books', 'OK', 'Information')
            Invoke-RefreshUi
        } }
        @{ Text = 'Update Parts Room'; Style = 'Primary'; Cb = {
            $files = @(Get-ChildItem -LiteralPath $script:config.PartsRoomDirectory -Filter '*.csv' -File -ErrorAction SilentlyContinue)
            if ($files.Count -ne 1) { [System.Windows.Forms.MessageBox]::Show('Exactly one CSV is expected in the Parts Room folder.', 'Parts Room', 'OK', 'Warning'); return }
            $pg = Show-ProgressBox -Title 'Updating Parts Room' -Maximum 100
            try {
                $name = $files[0].BaseName
                $site = @(Read-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'sites.csv') | Where-Object { "$($_.'Full Name')" -eq $name }) | Select-Object -First 1
                if (-not $site) { throw ("Site {0} not found in Sites.csv - regenerate the Sites list." -f $name) }
                $pg.Set('Downloading...', 40)
                $stats = Update-PartsRoomFromUrl -SiteId $site.'Site ID' -SiteName $name -TargetCsvPath $files[0].FullName
                $pg.Close()
                [System.Windows.Forms.MessageBox]::Show(('{0} updated, {1} new, {2} removed.' -f $stats.Updated, $stats.Added, $stats.Removed), 'Parts Room', 'OK', 'Information')
                Invoke-RefreshUi
            } catch { $pg.Close(); [System.Windows.Forms.MessageBox]::Show(('Update failed: {0}' -f $_.Exception.Message), 'Parts Room', 'OK', 'Error') }
        } }
        @{ Text = 'Look Up Work Orders (eMARS)'; Style = 'Primary'; Cb = { Show-WoLookupDialog } }
        @{ Text = 'Search for a Part'; Style = 'Primary'; Cb = { $script:mainTabControl.SelectedTab = $script:tabSearch } }
        @{ Text = 'Make an MTSC Ticket'; Style = 'Ghost'; Cb = { Start-Process 'https://tickets.mtsc.usps.gov/login.php' } }
        @{ Text = 'Search Knowledge Base'; Style = 'Ghost'; Cb = {
            $terms = Show-InputBox 'Search terms:' 'Knowledge Base' ''
            if ($null -eq $terms -or -not $terms.Trim()) { return }
            $q = $terms.Trim().Replace(' ', '%20')
            Start-Process ('https://mtscprod.servicenowservices.com/kb?id=kb_search&query={0}&spa={1}' -f $q, ($terms.Trim().Split(' ').Count - 1))
        } }
        @{ Text = 'Add Parts Book'; Style = 'Success'; Cb = { Show-PartsBookCreatorDialog } }
        @{ Text = 'Remove Parts Book'; Style = 'Danger'; Cb = {
            $books = @(Get-PropertyNames $script:config.Books)
            if ($books.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No books configured.', 'Books', 'OK', 'Information'); return }
            $form = New-Object System.Windows.Forms.Form
            $form.Text = 'Remove Parts Book'; $form.Size = New-Object System.Drawing.Size(640, 480); $form.StartPosition = 'CenterScreen'
            $lv = New-ListView -X 12 -Y 12 -W 600 -H 340 -Columns @('Book') -Widths @{ 0 = 590 }
            $form.Controls.Add($lv)
            foreach ($b in $books) { [void](Add-ListViewRow $lv @($b) $b) }
            $btn = New-Button 'Remove Selected' {
                $name = Get-SelectedListViewTag $lv
                if (-not $name) { return }
                if ([System.Windows.Forms.MessageBox]::Show(('Remove book {0} from config? (Files stay on disk.)' -f $name), 'Books', 'YesNo', 'Warning') -ne 'Yes') { return }
                $entry = $script:config.Books.$name
                Push-Undo ('Removed book ' + $name) { $script:config.Books | Add-Member -NotePropertyName $name -NotePropertyValue $entry; Save-Config; $script:state.Remove('searchIndex') }
                $script:config.Books.PSObject.Properties.Remove($name)
                Save-Config
                $script:state.Remove('searchIndex')
                $form.Close()
                Invoke-RefreshUi
            } 'Danger'
            $btn.Location = New-Object System.Drawing.Point(12, 365); $btn.Size = New-Object System.Drawing.Size(150, 36)
            $form.Controls.Add($btn)
            $btn2 = New-Button 'Close' { $form.Close() } ''
            $btn2.Location = New-Object System.Drawing.Point(460, 365); $btn2.Size = New-Object System.Drawing.Size(100, 36)
            $form.Controls.Add($btn2)
            [void]$form.ShowDialog()
        } }
        @{ Text = 'Add Same Day Parts Room'; Style = 'Success'; Cb = {
            $sites = @(Read-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'sites.csv'))
            if ($sites.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Regenerate the Sites list first (Settings).', 'Same Day', 'OK', 'Warning'); return }
            $existing = New-Object "System.Collections.Generic.Dictionary[string,bool]"
            foreach ($s in @($script:config.SameDayPartsRooms)) { $existing["$($s.SiteID)"] = $true }
            $form = New-Object System.Windows.Forms.Form
            $form.Text = 'Add Same Day Parts Room'; $form.Size = New-Object System.Drawing.Size(680, 520); $form.StartPosition = 'CenterScreen'
            $lv = New-ListView -X 12 -Y 12 -W 640 -H 380 -Columns @('Site ID', 'Full Name') -Widths @{ 0 = 90; 1 = 540 }
            $lv.MultiSelect = $true
            $form.Controls.Add($lv)
            foreach ($s in $sites) { if (-not $existing.ContainsKey("$($s.'Site ID')")) { [void](Add-ListViewRow $lv @("$($s.'Site ID')", "$($s.'Full Name')") $s) } }
            $btn = New-Button 'Add Selected' {
                $sel = @($lv.SelectedItems | ForEach-Object { $_.Tag })
                if ($sel.Count -eq 0) { return }
                $pg = Show-ProgressBox -Title 'Adding Same Day rooms' -Maximum $sel.Count
                $i = 0
                foreach ($s in $sel) {
                    $i++
                    $pg.Set(('Downloading {0}...' -f $s.'Full Name'), $i)
                    $dir = Join-Path $script:config.PartsRoomDirectory 'Same Day Parts Room'
                    if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
                    try { [void](Update-PartsRoomFromUrl -SiteId "$($s.'Site ID')" -SiteName "$($s.'Full Name')" -TargetCsvPath (Join-Path $dir ($s.'Full Name' + '.csv'))) }
                    catch { Write-Log ('Same day add {0} failed: {1}' -f $s.'Full Name', $_.Exception.Message) }
                    $list = [System.Collections.ArrayList]@($script:config.SameDayPartsRooms)
                    [void]$list.Add([pscustomobject]@{ SiteID = "$($s.'Site ID')"; FullName = "$($s.'Full Name')"; Email = '' })
                    $script:config.SameDayPartsRooms = @($list)
                }
                $pg.Close()
                Save-Config
                $script:state.Remove('sameDayRows'); $script:state.Remove('searchIndex')
                $form.Close()
                Invoke-RefreshUi
            } 'Success'
            $btn.Location = New-Object System.Drawing.Point(12, 400); $btn.Size = New-Object System.Drawing.Size(150, 36)
            $form.Controls.Add($btn)
            $btn2 = New-Button 'Close' { $form.Close() } ''
            $btn2.Location = New-Object System.Drawing.Point(500, 400); $btn2.Size = New-Object System.Drawing.Size(100, 36)
            $form.Controls.Add($btn2)
            [void]$form.ShowDialog()
        } }
        @{ Text = 'Remove Same Day Parts Room'; Style = 'Danger'; Cb = {
            if (@($script:config.SameDayPartsRooms).Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No same-day sites configured.', 'Same Day', 'OK', 'Information'); return }
            $form = New-Object System.Windows.Forms.Form
            $form.Text = 'Remove Same Day Parts Room'; $form.Size = New-Object System.Drawing.Size(640, 420); $form.StartPosition = 'CenterScreen'
            $lv = New-ListView -X 12 -Y 12 -W 600 -H 280 -Columns @('Site ID', 'Full Name') -Widths @{ 0 = 90; 1 = 500 }
            $form.Controls.Add($lv)
            foreach ($s in @($script:config.SameDayPartsRooms)) { [void](Add-ListViewRow $lv @("$($s.SiteID)", "$($s.FullName)") $s) }
            $btn = New-Button 'Remove Selected' {
                $s = Get-SelectedListViewTag $lv
                if (-not $s) { return }
                if ([System.Windows.Forms.MessageBox]::Show(('Remove {0} from config?' -f $s.FullName), 'Same Day', 'YesNo', 'Warning') -ne 'Yes') { return }
                Push-Undo ('Removed same-day site ' + $s.FullName) { $list = [System.Collections.ArrayList]@($script:config.SameDayPartsRooms); [void]$list.Add($s); $script:config.SameDayPartsRooms = @($list); Save-Config; $script:state.Remove('sameDayRows') }
                $script:config.SameDayPartsRooms = @(@($script:config.SameDayPartsRooms) | Where-Object { $_.SiteID -ne $s.SiteID })
                Save-Config
                $script:state.Remove('sameDayRows'); $script:state.Remove('searchIndex')
                $form.Close()
                Invoke-RefreshUi
            } 'Danger'
            $btn.Location = New-Object System.Drawing.Point(12, 300); $btn.Size = New-Object System.Drawing.Size(150, 36)
            $form.Controls.Add($btn)
            $btn2 = New-Button 'Close' { $form.Close() } ''
            $btn2.Location = New-Object System.Drawing.Point(460, 300); $btn2.Size = New-Object System.Drawing.Size(100, 36)
            $form.Controls.Add($btn2)
            [void]$form.ShowDialog()
        } }
    )
    $y = 10
    foreach ($a in $actions) {
        $b = New-Button $a.Text $a.Cb $a.Style
        $b.Location = New-Object System.Drawing.Point(16, $y)
        $b.Size = New-Object System.Drawing.Size(430, 42)
        $root.Controls.Add($b)
        $y += 52
    }
}

# ==============================================================================
# Parts Books tab
# ==============================================================================
function Setup-BooksTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.AutoScroll = $true; $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $tab.Controls.Add($root)
    $y = 10
    $btnRoom = New-Button 'Open Parts Room CSV' {
        $files = @(Get-ChildItem -LiteralPath $script:config.PartsRoomDirectory -Filter '*.csv' -File -ErrorAction SilentlyContinue)
        if ($files.Count -ge 1) { Invoke-Item $files[0].FullName }
    } 'Primary'
    $btnRoom.Location = New-Object System.Drawing.Point(12, $y); $btnRoom.Size = New-Object System.Drawing.Size(200, 36)
    $root.Controls.Add($btnRoom)
    $btnCreate = New-Button 'Create Parts Book' { Show-PartsBookCreatorDialog } 'Success'
    $btnCreate.Location = New-Object System.Drawing.Point(224, $y); $btnCreate.Size = New-Object System.Drawing.Size(200, 36)
    $root.Controls.Add($btnCreate)
    $btnUpdate = New-Button 'Update All Books from Parts Room' {
        $res = Update-BooksFromPartsRoom
        [System.Windows.Forms.MessageBox]::Show(('Updated {0} part(s).' -f $res.TotalParts), 'Books', 'OK', 'Information')
    } 'Success'
    $btnUpdate.Location = New-Object System.Drawing.Point(436, $y); $btnUpdate.Size = New-Object System.Drawing.Size(230, 36)
    $root.Controls.Add($btnUpdate)
    $y += 48
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = 'Installed books (double-click to open the section workbook):'
    $lbl.Location = New-Object System.Drawing.Point(12, $y); $lbl.AutoSize = $true
    $root.Controls.Add($lbl)
    $y += 24
    $lv = New-ListView -X 12 -Y $y -W 900 -H 420 -Columns @('Book', 'MS Book No', 'Volume', 'Sections', 'Figures') -Widths @{ 0 = 620; 1 = 80; 2 = 60; 3 = 70; 4 = 70 }
    $root.Controls.Add($lv)
    $lv.Add_DoubleClick({
        $name = Get-SelectedListViewTag $lv
        if (-not $name) { return }
        $book = $script:config.Books.$name
        $xlsx = Join-Path ([System.IO.Path]::GetDirectoryName($book.VolumesToUrlCsvPath)) ($name + '.xlsx')
        if (Test-Path $xlsx) { Invoke-Item $xlsx }
        else { [System.Windows.Forms.MessageBox]::Show('No workbook built for this book yet. Use Create Parts Book.', 'Books', 'OK', 'Information') }
    })
    $btnRepair = New-Button 'Repair Figure Hyperlinks' {
        $name = Get-SelectedListViewTag $lv
        if ($name) { Repair-BookFigureHyperlinks $name; [System.Windows.Forms.MessageBox]::Show('Hyperlinks repaired.', 'Books', 'OK', 'Information') }
    } 'Ghost'
    $btnRepair.Location = New-Object System.Drawing.Point(920, ($y + 4)); $btnRepair.Size = New-Object System.Drawing.Size(190, 34)
    $root.Controls.Add($btnRepair)
    $btnRebuild = New-Button 'Rebuild Workbook' {
        $name = Get-SelectedListViewTag $lv
        if ($name) {
            $pg = Show-ProgressBox -Title 'Rebuilding workbook' -Maximum 100
            try { $xlsx = New-BookExcel $name; $pg.Close(); [System.Windows.Forms.MessageBox]::Show(('Rebuilt {0}.' -f $xlsx), 'Books', 'OK', 'Information') }
            catch { $pg.Close(); [System.Windows.Forms.MessageBox]::Show(('Rebuild failed: {0}' -f $_.Exception.Message), 'Books', 'OK', 'Error') }
        }
    } 'Ghost'
    $btnRebuild.Location = New-Object System.Drawing.Point(920, ($y + 44)); $btnRebuild.Size = New-Object System.Drawing.Size(190, 34)
    $root.Controls.Add($btnRebuild)
    Register-RefreshCallback $tab.Name {
        $lv.Items.Clear()
        foreach ($name in Get-PropertyNames $script:config.Books) {
            $book = $script:config.Books.$name
            $dir = Get-BookSectionsPath $book
            $secCount = 0; $figCount = 0
            if (Test-Path $dir) { $secCount = @(Get-ChildItem -LiteralPath $dir -Filter '*.csv' -File).Count }
            $vols = @(Read-CsvRows $book.VolumesToUrlCsvPath)
            $figCount = $vols.Count
            [void](Add-ListViewRow $lv @($name, "$($vols | Select-Object -First 1 -ExpandProperty 'MS Book No')", "$($vols | Select-Object -First 1 -ExpandProperty 'Volume')", [string]$secCount, [string]$figCount) $name)
        }
    }
}

# ==============================================================================
# Settings tab
# ==============================================================================
function Setup-SettingsTab($tab) {
    $t = Get-Theme
    $tab.BackColor = (ConvertFrom-HexColor $t.Bg)
    $root = New-Object System.Windows.Forms.Panel
    $root.Dock = 'Fill'; $root.AutoScroll = $true; $root.Padding = New-Object System.Windows.Forms.Padding(12)
    $tab.Controls.Add($root)
    $y = 8
    $fields = New-Object System.Collections.Generic.List[object]
    foreach ($f in @(
        @{ Label = 'Technician Name'; Key = 'TechnicianName' },
        @{ Label = 'Supervisor Email'; Key = 'SupervisorEmail' },
        @{ Label = 'eDAC Worksheet URL'; Key = 'eDacUrl' },
        @{ Label = 'eMARS Origin'; Key = 'EmarsOrigin' },
        @{ Label = 'eMARS User ID'; Key = 'EmarsUser' },
        @{ Label = 'eMARS Site ID'; Key = 'EmarsSite' },
        @{ Label = 'eMARS Subsite'; Key = 'EmarsSubsite' },
        @{ Label = 'eMARS Facility ID'; Key = 'EmarsFacId' },
        @{ Label = 'Reactive→WO Minutes'; Key = 'ReactiveToWorkOrderMinutes' }
    )) {
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $f.Label + ':'; $lbl.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lbl.Size = New-Object System.Drawing.Size(190, 20)
        $root.Controls.Add($lbl)
        $txt = New-Object System.Windows.Forms.TextBox
        $txt.Location = New-Object System.Drawing.Point(208, $y); $txt.Size = New-Object System.Drawing.Size(480, 24)
        $txt.Text = "$($script:config.WorkTracking.($f.Key))"
        $root.Controls.Add($txt)
        $fields.Add([pscustomobject]@{ Key = $f.Key; Box = $txt })
        $y += 32
    }
    $lblTheme = New-Object System.Windows.Forms.Label
    $lblTheme.Text = 'UI Theme:'; $lblTheme.Location = New-Object System.Drawing.Point(12, ($y + 4)); $lblTheme.Size = New-Object System.Drawing.Size(190, 20)
    $root.Controls.Add($lblTheme)
    $cmbTheme = New-Object System.Windows.Forms.ComboBox
    $cmbTheme.Location = New-Object System.Drawing.Point(208, $y); $cmbTheme.Size = New-Object System.Drawing.Size(180, 24); $cmbTheme.DropDownStyle = 'DropDownList'
    foreach ($name in $script:themes.Keys) { [void]$cmbTheme.Items.Add($name) }
    $cmbTheme.SelectedItem = $script:config.UiTheme
    $root.Controls.Add($cmbTheme)
    $y += 40
    $btnTest = New-Button 'Test eMARS Connection' {
        try {
            $site = (Get-EmarsSetting 'EmarsSite')
            if (-not $site) { [System.Windows.Forms.MessageBox]::Show('Set eMARS Site ID first.', 'eMARS test', 'OK', 'Warning'); return }
            $rows = Invoke-EmarsXmlGet -Proc 'ecbm.ecbm_checklist.getBypassCodes' -Query '' -Label 'getBypassCodes'
            [System.Windows.Forms.MessageBox]::Show(('getBypassCodes: OK ({0} code(s)). eMARS connectivity works.' -f $rows.Count), 'eMARS test', 'OK', 'Information')
        } catch { [System.Windows.Forms.MessageBox]::Show(('eMARS test FAILED: {0}' -f $_.Exception.Message), 'eMARS test', 'OK', 'Error') }
    } 'Primary'
    $btnTest.Location = New-Object System.Drawing.Point(208, $y); $btnTest.Size = New-Object System.Drawing.Size(190, 34)
    $root.Controls.Add($btnTest)
    $y += 46
    $lblWiz = New-Object System.Windows.Forms.Label
    $lblWiz.Text = 'Wizards & tools:'; $lblWiz.Location = New-Object System.Drawing.Point(12, $y); $lblWiz.Size = New-Object System.Drawing.Size(200, 20)
    $lblWiz.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $root.Controls.Add($lblWiz)
    $y += 26
    foreach ($w in @(
        @{ Text = 'Regenerate Sites List'; Style = 'Primary'; Cb = { Show-SitesWizard } },
        @{ Text = 'Regenerate Parts Volumes List'; Style = 'Primary'; Cb = { Show-PartsVolumesWizard } },
        @{ Text = 'Convert Figure HTML to CSV'; Style = 'Ghost'; Cb = { Show-FigureConvertDialog } },
        @{ Text = 'Open Data Folder'; Style = 'Ghost'; Cb = { Invoke-Item $script:config.RootDirectory } },
        @{ Text = 'Open Log'; Style = 'Ghost'; Cb = { if (Test-Path $script:logPath) { Invoke-Item $script:logPath } } }
    )) {
        $b = New-Button $w.Text $w.Cb $w.Style
        $b.Location = New-Object System.Drawing.Point(12, $y); $b.Size = New-Object System.Drawing.Size(260, 34)
        $root.Controls.Add($b)
        $y += 42
    }
    $y += 6
    $btnSave = New-Button 'Save Settings' {
        foreach ($f in $fields) { $script:config.WorkTracking.($f.Key) = $f.Box.Text.Trim() }
        Set-UiTheme ([string]$cmbTheme.SelectedItem)
        Save-Config
        [System.Windows.Forms.MessageBox]::Show('Settings saved.', 'Settings', 'OK', 'Information')
        Invoke-RefreshUi
    } 'Success'
    $btnSave.Location = New-Object System.Drawing.Point(12, $y); $btnSave.Size = New-Object System.Drawing.Size(160, 38)
    $root.Controls.Add($btnSave)
    $btnReload = New-Button 'Reload from File' {
        Initialize-Config
        Invoke-RefreshUi
    } 'Ghost'
    $btnReload.Location = New-Object System.Drawing.Point(184, $y); $btnReload.Size = New-Object System.Drawing.Size(160, 38)
    $root.Controls.Add($btnReload)
}
function Show-SitesWizard {
    try {
        $n = Fetch-Sites
        [System.Windows.Forms.MessageBox]::Show(('Fetched {0} site(s) into Dropdown CSVs\sites.csv.' -f $n), 'Sites', 'OK', 'Information')
    } catch {
        if ([System.Windows.Forms.MessageBox]::Show(('Automatic fetch failed ({0}). Paste the <select> HTML instead?' -f $_.Exception.Message), 'Sites', 'YesNo', 'Warning') -ne 'Yes') { return }
        Start-Process ("$($script:config.WorkTracking.EmarsOrigin)".TrimEnd('/') + '/pemarsnp/nm_national_stock.stockroom_criteria')
        $html = Show-PasteDialog 'Paste Sites Dropdown HTML' 'In the page that opened: right-click the sites dropdown, Inspect, copy the entire <select> element, paste below.'
        if (-not $html) { return }
        $rows = @(Parse-OptionsHtml $html)
        if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No <option> elements found.', 'Sites', 'OK', 'Error'); return }
        Write-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'sites.csv') ($rows | Select-Object @{n = 'Site ID'; e = { $_.SiteId } }, @{n = 'Full Name'; e = { $_.FullName } })
        [System.Windows.Forms.MessageBox]::Show(('Saved {0} site(s).' -f $rows.Count), 'Sites', 'OK', 'Information')
    }
}
function Show-PartsVolumesWizard {
    try {
        $n = Fetch-PartsVolumes
        [System.Windows.Forms.MessageBox]::Show(('Fetched {0} parts-volume entry(ies).' -f $n), 'Parts Volumes', 'OK', 'Information')
    } catch {
        if ([System.Windows.Forms.MessageBox]::Show(('Automatic fetch failed ({0}). Paste the <select> HTML instead?' -f $_.Exception.Message), 'Parts Volumes', 'YesNo', 'Warning') -ne 'Yes') { return }
        Start-Process 'https://www1.mtsc.usps.gov/apps/mtsc/index.php#Doc&partssearch&0&NA'
        $html = Show-PasteDialog 'Paste Parts Handbook HTML' 'In the page that opened: right-click the parts-book dropdown, Inspect, copy the entire <select> element, paste below.'
        if (-not $html) { return }
        $rows = @(Parse-OptionsHtml -Html $html -ExtraAttr 'volno')
        if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No <option> elements found.', 'Parts Volumes', 'OK', 'Error'); return }
        Write-CsvRows (Join-Path $script:config.DropdownCsvsDirectory 'Parsed-Parts-Volumes.csv') ($rows | Select-Object @{n = 'MS Book No'; e = { $_.MsBookNo } }, @{n = 'Volume'; e = { $_.Volume } }, @{n = 'Full Name'; e = { $_.FullName } })
        [System.Windows.Forms.MessageBox]::Show(('Saved {0} entry(ies).' -f $rows.Count), 'Parts Volumes', 'OK', 'Information')
    }
}

# ==============================================================================
# Main form + startup
# ==============================================================================
function Show-MainForm {
    param([switch]$NoShow)
    $t = Get-Theme
    $script:mainForm = New-Object System.Windows.Forms.Form
    $script:mainForm.Text = 'Parts Management System'
    $script:mainForm.Size = New-Object System.Drawing.Size(1400, 900)
    $script:mainForm.MinimumSize = New-Object System.Drawing.Size(1200, 780)
    $script:mainForm.StartPosition = 'CenterScreen'
    $script:mainForm.BackColor = (ConvertFrom-HexColor $t.Bg)
    $script:mainForm.KeyPreview = $true
    $script:mainForm.Add_KeyDown({
        param($s, $e)
        if ($e.Control -and $e.KeyCode -eq 'Z') { Invoke-Undo }
    })
    $script:mainForm.Add_FormClosing({ Save-UiState })
    # header strip
    $header = New-Object System.Windows.Forms.Panel
    $header.Dock = 'Top'; $header.Height = 46
    $header.BackColor = (ConvertFrom-HexColor $t.Header)
    $script:mainForm.Controls.Add($header)
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = '  Parts Management System'
    $lblTitle.AutoSize = $true
    $lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = (ConvertFrom-HexColor $t.HeaderInk)
    $header.Controls.Add($lblTitle)
    $script:undoBtn = New-Button 'Undo (0)' { Invoke-Undo } ''
    $script:undoBtn.Location = New-Object System.Drawing.Point(1180, 8)
    $script:undoBtn.Size = New-Object System.Drawing.Size(130, 30)
    $header.Controls.Add($script:undoBtn)
    $script:mainTabControl = New-Object System.Windows.Forms.TabControl
    $script:mainTabControl.Dock = 'Fill'
    $script:mainForm.Controls.Add($script:mainTabControl)
    $script:tabDashboard = New-Object System.Windows.Forms.TabPage('Dashboard')
    $script:tabDashboard.Name = 'tabDashboard'
    $script:tabSearch = New-Object System.Windows.Forms.TabPage('Search')
    $script:tabSearch.Name = 'tabSearch'
    $script:tabBooks = New-Object System.Windows.Forms.TabPage('Parts Books')
    $script:tabBooks.Name = 'tabBooks'
    $script:tabWork = New-Object System.Windows.Forms.TabPage('Work Tracking')
    $script:tabWork.Name = 'tabWork'
    $script:tabActions = New-Object System.Windows.Forms.TabPage('Actions')
    $script:tabActions.Name = 'tabActions'
    $script:tabSettings = New-Object System.Windows.Forms.TabPage('Settings')
    $script:tabSettings.Name = 'tabSettings'
    foreach ($p in @($script:tabDashboard, $script:tabSearch, $script:tabBooks, $script:tabWork, $script:tabActions, $script:tabSettings)) {
        [void]$script:mainTabControl.TabPages.Add($p)
    }
    Setup-DashboardTab $script:tabDashboard
    Setup-SearchTab $script:tabSearch
    Setup-BooksTab $script:tabBooks
    Setup-WorkTrackingTab $script:tabWork
    Setup-ActionsTab $script:tabActions
    Setup-SettingsTab $script:tabSettings
    foreach ($p in $script:mainTabControl.TabPages) { if ($p.Text -eq $script:config.Ui.LastTab) { $script:mainTabControl.SelectedTab = $p } }
    Update-UndoButton
    Invoke-RefreshUi
    if (-not $NoShow) { [void]$script:mainForm.ShowDialog() }
}

# ==============================================================================
# Self-test (headless validation against the PartsMgmt folder)
# ==============================================================================
function Run-SelfTest {
    $out = New-Object System.Collections.Generic.List[string]
    $pass = 0; $fail = 0
    $t = { param($name, $cond) if ($cond) { $script:passCount++; $out.Add('PASS ' + $name) } else { $script:failCount++; $out.Add('FAIL ' + $name) } }
    $script:passCount = 0; $script:failCount = 0
    Write-Log 'SELFTEST starting'
    # 1. machine id
    & $t 'machine-named' ((Format-MachineId 'dbcs-49').Canonical -eq 'DBCS 49')
    & $t 'machine-bare' ((Format-MachineId '0049').Canonical -eq 'MNO 49')
    & $t 'machine-bad' ($null -eq (Format-MachineId 'abc'))
    # 2. parsers vs real files
    $root2 = 'C:\Users\JR\Desktop\Messy ass Desktop\PartsMgmt'
    $prHtml = Read-TextFileUtf8 (Join-Path $root2 'Parts Room\BROCKTON PDC, MA, 02301-9731.html')
    $prRows = @(Parse-PartsRoomHtml $prHtml)
    $prCsv = @(Read-CsvRows (Join-Path $root2 'Parts Room\BROCKTON PDC, MA, 02301-9731.csv'))
    & $t 'partsroom-html' ($prRows.Count -gt 4000)
    & $t 'partsroom-matches-csv' ([Math]::Abs($prRows.Count - $prCsv.Count) -le 5)
    $figHtml = Read-TextFileUtf8 (Join-Path $root2 'Parts Books\MS-212 Wide Field Of View Camera - WFOV (Vol. B)\HTML and CSV Files\Figure 2-1.html')
    $figCsv = @(Read-CsvRows (Join-Path $root2 'Parts Books\MS-212 Wide Field Of View Camera - WFOV (Vol. B)\HTML and CSV Files\Figure 2-1.csv'))
    $figRows = @(Parse-FigureHtml $figHtml)
    & $t 'figure-parse' ([Math]::Abs($figRows.Count - $figCsv.Count) -le 2 -and $figRows.Count -gt 5)
    $pmHtml = Read-TextFileUtf8 (Join-Path $root2 'Work Tracking\PM Checklists\DBCS_39_36166756_2025-11-19.html')
    $pmParsed = Parse-PmChecklistHtml $pmHtml
    & $t 'pm-parse' (@($pmParsed.Tasks).Count -eq 20 -and $pmParsed.Meta.Acronym -eq 'DBCS' -and $pmParsed.Meta.ChecklistNo -eq '36166756')
    # 3. eDAC parse on synthetic html
    $edac = '<table><tr><th>Scheduled Date:</th><td>06-DEC-26</td></tr><tr><td>W</td><td>WO123</td><td>07</td><td>DBCS-CJ</td><td>49</td><td>R</td><td>D</td><td>1</td><td>06-DEC-26</td><td>REPLACE BELT</td><td>1.50</td></tr><tr><td>PM Description:</td><td colspan="9">DBCS 49 PM</td></tr></table>'
    & $t 'edac-dates' (@(Find-EdacDates $edac).Count -eq 1)
    $edacRows = @(Parse-EdacHtml $edac '06-DEC-26')
    & $t 'edac-parse' ($edacRows.Count -eq 1 -and $edacRows[0].Acronym -eq 'DBCS' -and $edacRows[0].PmDescription -eq 'DBCS 49 PM')
    # 4. WO response parse
    $wo = '<param name="colheadertext" value="Reg No,WO No,WC,Acronym,CC,Equip No,Stts,Crew,Dt Issued,Dt Due,WO Description,i,i,i,rowid"><param name="row14text" value="RA123,WO-555,07,DBCS,CJ,49,E,C1,11/28/2026,12/05/2026,TEST WO,,,,,BASE64PTR12345678">'
    $woRows = @(Parse-WoSearchResponse -Content $wo -FilterMode 'Due' -WindowFrom '11/01/2026' -WindowTo '12/31/2026')
    & $t 'wo-parse' ($woRows.Count -eq 1 -and $woRows[0].workOrderNo -eq 'WO-555' -and $woRows[0].acronym -eq 'DBCS')
    # 5. merge + search vs brute force
    $existing = @(
        [pscustomobject]@{ 'Part (NSN)' = 'N1'; Description = 'd'; QTY = 5; '13 Period Usage' = 0; Location = 'X'; 'OEM 1' = ''; 'OEM 2' = ''; 'OEM 3' = ''; Book = 'Fig' }
        [pscustomobject]@{ 'Part (NSN)' = 'N2'; Description = 'd'; QTY = 2; '13 Period Usage' = 0; Location = 'Y'; 'OEM 1' = ''; 'OEM 2' = ''; 'OEM 3' = ''; Book = '' }
    )
    $incoming = @(
        [pscustomobject]@{ PartNSN = 'N1'; Description = 'd'; Qty = 7; Usage13 = 1; Location = 'X2'; Oem1 = 'o'; Oem2 = ''; Oem3 = '' }
        [pscustomobject]@{ PartNSN = 'N3'; Description = 'd'; Qty = 1; Usage13 = 0; Location = 'Z'; Oem1 = ''; Oem2 = ''; Oem3 = '' }
    )
    $merged = Merge-PartsRoom -existing $existing -incoming $incoming -BookCols @('Book')
    & $t 'merge-updated' ($merged.Stats.Updated -eq 1 -and ($merged.Rows | Where-Object { $_.'Part (NSN)' -eq 'N1' }).QTY -eq 7)
    & $t 'merge-added' ($merged.Stats.Added -eq 1)
    & $t 'merge-removed' ($merged.Stats.Removed -eq 1 -and ($merged.Rows | Where-Object { $_.'Part (NSN)' -eq 'N2' }).QTY -eq 0)
    # job hours + validation
    $job = New-JobObject 'reactive'
    $job.machineId = 'DBCS 49'; $job.startTime = '08:00'; $job.endTime = '09:30'
    & $t 'job-hours' ((Get-JobHours $job) -eq 1.5)
    $job2 = New-JobObject 'reactive'
    & $t 'job-validation' (@(Test-JobFields $job2).Count -gt 0)
    # options parse
    $optHtml = '<select><option value="1">ABILENE PO, TX, 79601-9997</option><option value="2" volno="B">MS-212 (Vol. B)</option></select>'
    & $t 'options-parse' (@(Parse-OptionsHtml $optHtml).Count -eq 2)
    & $t 'options-volno' (@(Parse-OptionsHtml $optHtml 'volno').Count -eq 1)
    # timer math
    $job.timerState = 'running'; $job.timerStartedAt = (Get-Date).AddMinutes(-1).ToString('o'); $job.timerPausedTotalSeconds = 0
    & $t 'timer-elapsed' ((Get-JobTimerElapsedSeconds $job) -ge 55)
    Write-Log ('SELFTEST done: {0} pass, {1} fail' -f $script:passCount, $script:failCount)
    Write-Output ('SELFTEST|' + ($out -join '|'))
    Write-Output ('SELFTEST RESULT: {0} pass, {1} fail' -f $script:passCount, $script:failCount)
}

# ==============================================================================
# Main
# ==============================================================================
try {
    Initialize-Config
    if ($SelfTest) {
        Run-SelfTest
        return
    }
    if ($BuildOnly) {
        # build the entire UI, then dispose without showing (validates construction)
        Show-MainForm -NoShow
        $script:mainForm.Dispose()
        Write-Output 'BUILD-OK: all tabs constructed without errors'
        return
    }
    if ($NoGui) {
        Write-Output 'NO-GUI: script loaded.'
        return
    }
    Show-MainForm
    Write-Log 'Application closed'
} catch {
    $err = $_.Exception.Message
    Write-Log ('STARTUP ERROR: ' + $err)
    try {
        [System.Windows.Forms.MessageBox]::Show(('The application hit a problem during startup:`r`n`r`n{0}`r`n`r`nDetails were written to UI.log next to the script.' -f $err), 'Parts Management - startup error', 'OK', 'Error')
    } catch {}
    Write-Error $err
}




