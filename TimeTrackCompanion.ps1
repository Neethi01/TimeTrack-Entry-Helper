<#
.SYNOPSIS
Shows read-only Outlook, Git, Visual Studio, and VS Code activity beside TimeTrack.
.DESCRIPTION
Run in Windows PowerShell with -STA. Use -InstallStartup to start the watcher
at Windows sign-in, or -RemoveStartup to remove that shortcut. Keep the script
in the same location after enabling startup. Exit using the notification icon.
Classic Outlook must already be open. Editor title observations are saved
locally for 31 calendar days; the helper cannot reconstruct unobserved activity.
Open TimeTrack to show the helper. Open Time Entry to follow its date.
Use Quick Note to save a manual note for the selected day. Import data is hidden.
See README.md for the formats. Imports last only for the current app session.
#>
[CmdletBinding()]
param([switch]$InstallStartup, [switch]$RemoveStartup, [switch]$SelfTest)

$ErrorActionPreference = 'Stop'
$startup = [Environment]::GetFolderPath('Startup')
$shortcutPath = Join-Path $startup 'TimeTrack Companion.lnk'
if ($InstallStartup -and $RemoveStartup) { throw 'Choose only one startup action.' }
if ($RemoveStartup) {
    if (Test-Path -LiteralPath $shortcutPath) { Remove-Item -LiteralPath $shortcutPath }
    'TimeTrack Entry Helper will no longer start with Windows. Close any running copy from its tray menu.'
    return
}
if ($InstallStartup) {
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($shortcutPath)
    $shortcut.TargetPath = Join-Path $PSHOME 'powershell.exe'
    $shortcut.Arguments = '-NoProfile -STA -WindowStyle Hidden -File "' + $PSCommandPath + '"'
    $shortcut.WorkingDirectory = $PSScriptRoot
    $shortcut.Description = 'TimeTrack Entry Helper'
    $shortcut.Save()
    Start-Process -FilePath $shortcut.TargetPath -ArgumentList $shortcut.Arguments
    'Startup enabled for this Windows user. Keep this script at its current path.'
    return
}

function Find-DisplayedDate([string]$Text) {
    $found = foreach ($match in [regex]::Matches($Text, '(?i)\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2}\s*,?\s+20\d{2}\b')) {
        $candidate = [datetime]::MinValue
        if ([datetime]::TryParse($match.Value, [Globalization.CultureInfo]::GetCultureInfo('en-US'),
                [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$candidate)) { $candidate.Date }
    }
    $distinct = @($found | Select-Object -Unique)
    if ($distinct.Count -eq 1) { $distinct[0] }
}

function Get-CalendarLabel($Entry) {
    $subject = ([string]$Entry.Subject).Trim()
    if ($subject) { return $subject }
    'Scheduled event'
}

function Get-CalendarSuggestions([datetime]$Day) {
    try { $outlook = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') }
    catch [Runtime.InteropServices.COMException] { throw 'Open classic Outlook with your signed-in profile, then click Refresh.' }
    $session = $folder = $items = $occurrences = $null
    try {
        $session = $outlook.GetNamespace('MAPI')
        $folder = $session.GetDefaultFolder(9)
        $items = $folder.Items
        $items.Sort('[Start]')
        $items.IncludeRecurrences = $true
        $from = $Day.Date.ToString('g').Replace("'", "''")
        $to = $Day.Date.AddDays(1).ToString('g').Replace("'", "''")
        $occurrences = $items.Restrict("[Start] < '$to' AND [End] > '$from'")
        $seen = 0
        for ($entry = $occurrences.GetFirst(); $null -ne $entry; $entry = $occurrences.GetNext()) {
            try {
                if (++$seen -gt 300) { throw 'Outlook returned too many entries for one day.' }
                if ($entry.Class -ne 26 -or $entry.ResponseStatus -eq 4 -or $entry.MeetingStatus -in @(5,7)) { continue }
                $start = if ($entry.Start -lt $Day.Date) { $Day.Date } else { $entry.Start }
                $end = if ($entry.End -gt $Day.Date.AddDays(1)) { $Day.Date.AddDays(1) } else { $entry.End }
                if ($end -le $start) { continue }
                $time = if ($entry.AllDayEvent) { 'All day' } else { '{0:t} - {1:t}' -f $start, $end }
                [pscustomobject]@{ Type = 'Meetings/Events scheduled'; When = $time; Activity = Get-CalendarLabel $entry }
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($entry) }
        }
    } finally {
        foreach ($object in @($occurrences, $items, $folder, $session, $outlook)) {
            if ($null -ne $object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
        }
    }
}

function Read-ActivityImport([string]$Path) {
    if ($Path -notmatch '\A[A-Z]:\\[^:]+\z') { throw 'Choose a file on a local drive.' }
    $Path = [IO.Path]::GetFullPath($Path)
    if ([IO.DriveInfo]::new([IO.Path]::GetPathRoot($Path)).DriveType -notin @('Fixed','Removable')) {
        throw 'Choose a file on a local drive.'
    }
    # Check ancestors before their children so a link is not traversed.
    $entries = [Collections.Generic.Stack[string]]::new()
    for ($entry = $Path; $entry; $entry = [IO.Path]::GetDirectoryName($entry)) { $entries.Push($entry) }
    foreach ($entry in $entries) {
        if ([IO.File]::GetAttributes($entry) -band [IO.FileAttributes]::ReparsePoint) {
            throw 'Choose a local file outside linked or cloud-placeholder paths.'
        }
    }
    $reader = [IO.BinaryReader]::new([IO.File]::OpenRead($Path))
    try {
        if ($reader.BaseStream.Length -gt 5MB) { throw 'Import files cannot exceed 5 MiB.' }
        $text = [Text.Encoding]::ASCII.GetString($reader.ReadBytes([int]$reader.BaseStream.Length))
    } finally { $reader.Dispose() }
    $lines = $text -csplit '\r?\n'
    $source = switch -CaseSensitive ($lines[0]) {
        "commit_hash`tauthor_unix_seconds" { 'Git' }
        "date`twork_item_id" { 'Azure Boards' }
        "date`trecorded_minutes" { 'TimeTrack' }
        default { throw 'Unrecognized import header. See the TSV formats in README.md.' }
    }
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $unique = @{}
    $byDay = @{}
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if ($line -ceq '' -and $i -eq $lines.Count - 1) { break }
        $lineNumber = $i + 1
        $when = ''
        if ($source -eq 'Git') {
            if ($line -notmatch '\A([a-f0-9]{40}|[a-f0-9]{64})\t(0|[1-9][0-9]{0,11}|-[1-9][0-9]{0,10})\z') {
                throw "Invalid Git metadata on line $lineNumber."
            }
            $key = $Matches[1].ToLowerInvariant()
            $number = [long]$Matches[2]
            if ($number -lt -62135596800 -or $number -gt 253402300799) {
                throw "Author timestamp out of range on line $lineNumber."
            }
            $at = [DateTimeOffset]::FromUnixTimeSeconds($number).LocalDateTime
            $day = $at.Date
            $when = '{0:t}' -f $at
            $activity = $key
        } else {
            if ($line -cnotmatch '\A([0-9]{4}-[0-9]{2}-[0-9]{2})\t(0|[1-9][0-9]{0,9})\z') {
                throw "Invalid $source metadata on line $lineNumber."
            }
            $dateText = $Matches[1]
            $number = [long]$Matches[2]
            $day = [datetime]::MinValue
            if (![datetime]::TryParseExact($dateText, 'yyyy-MM-dd', $culture, [Globalization.DateTimeStyles]::None, [ref]$day)) {
                throw "Invalid calendar date on line $lineNumber."
            }
            if ($source -eq 'Azure Boards') {
                if ($number -lt 1 -or $number -gt [int]::MaxValue) { throw "Work-item ID out of range on line $lineNumber." }
                $key = "$dateText/$number"
                $activity = "Work item #$number"
            } else {
                if ($number -gt 1440) { throw "Recorded minutes out of range on line $lineNumber." }
                $key = $dateText
                $activity = "$number recorded minutes"
            }
        }
        if ($unique.ContainsKey($key)) {
            if ($unique[$key] -ne $number) { throw "Conflicting $source records on line $lineNumber." }
            continue
        }
        $unique[$key] = $number
        if (!$byDay.ContainsKey($day)) { $byDay[$day] = [Collections.Generic.List[object]]::new() }
        $byDay[$day].Add([pscustomobject]@{ When = $when; Activity = $activity; SortKey = $number })
    }
    [pscustomobject]@{ Source = $source; ByDay = $byDay }
}

function Get-ImportedActivity($Snapshot, [datetime]$Day) {
    if ($null -ne $Snapshot -and $Snapshot.ByDay.ContainsKey($Day.Date)) {
        $Snapshot.ByDay[$Day.Date] | Sort-Object -Property @{ Expression = 'SortKey'; Descending = $true }, Activity
    }
}

function ConvertFrom-CodeWindowTitle([string]$Title) {
    # VS Code's default title puts the active file before the workspace.
    if ($Title -notmatch '^(?<context>.+?)\s+[-\u2013\u2014]\s+Visual Studio Code(?:\s*[-(]\s*Insiders\)?)?(?:\s+\[Administrator\])?$') { return }
    $context = ($Matches.context -replace '^[\u25cf\u2022]\s*','').Trim()
    $parts = $context -split '\s+[-\u2013\u2014]\s+'
    if ($parts.Count -gt 1) { return ($parts[-1] + ' - ' + ($parts[0..($parts.Count-2)] -join ' - ')) }
    $context
}

function ConvertFrom-SsmsWindowTitle([string]$Title) {
    if ($Title -notmatch '\A(?<document>.+?)\s+-\s+(?:Microsoft )?SQL Server Management Studio(?:\s+\(Administrator\))?\z') { return }
    # SSMS can append connection details after the document. Never store that suffix.
    $document = (($Matches.document -split '\s+-\s+', 2)[0]).Trim().TrimEnd('*').TrimEnd()
    $leaf = ($document -split '[\\/]')[-1]
    if ($leaf -match '\A[\p{L}\p{N}_][\p{L}\p{N}_. -]*\.sql\z') { return $leaf }
}

function Get-VisualStudioTopic([string]$Title) {
    $leaf = ($Title -split '[\\/]')[-1]
    $words = ($leaf -creplace '([a-z0-9])([A-Z])','$1 $2') -replace '[^a-zA-Z0-9]+',' '
    switch -Regex ($words) {
        '\bcopy\s*(?:item)\b' { return 'copying items' }
        '\bdelete\s*(?:item)\b' { return 'deleting items' }
        '\bxml\s*import(?:er|manager|manger)?\b' { return 'importing XML' }
        '\bimport(?:er|ing)?\b' { return 'importing data' }
        '\bexport(?:er|ing)?\b' { return 'exporting data' }
        '\breport\s*builder\b' { return 'building reports' }
        '\bsearch\s*product\s*prices\b' { return 'looking up product prices' }
    }
    # For other source files, describe the page without its project prefix,
    # path or extensions. Only use simple identifiers, not arbitrary title text.
    $page = ($leaf -split '\s+-\s+')[-1].Trim()
    if ($page -match '^(?<stem>[A-Za-z][A-Za-z0-9_-]{1,79})(?:\.(?:aspx|ascx|cshtml|razor|vb|cs|xaml|designer|js|jsx|ts|tsx|py|json|md|html|css|ps1))+$') {
        $stem = $Matches['stem'] -creplace '^(?:frm|uc)(?=[A-Z])',''
        $label = (($stem -creplace '([A-Z]+)([A-Z][a-z])','$1 $2' -creplace '([a-z0-9])([A-Z])','$1 $2') -replace '[_-]+',' ').Trim().ToLowerInvariant()
        if ($label -match '\bpage$') { return "the $label" }
        if ($label) { return "the $label page" }
    }
}

function Join-ActivityWords([string[]]$Words) {
    if ($Words.Count -le 2) { return ($Words -join ' and ') }
    ($Words[0..($Words.Count - 2)] -join ', ') + ', and ' + $Words[-1]
}

function Get-ObservedProject([string]$Title) {
    $parts = $Title.Trim() -split '\s+-\s+', 2
    $name = $parts[0].Trim()
    if (!$name -or $name -match '[\\/:*?"<>|\p{Cc}]') { return }
    if ($name -match '^(.+)\.(?:slnx?|csproj|vbproj|fsproj|vcxproj|code-workspace)$') { return $Matches[1] }
    if ($parts.Count -gt 1) { return $name }
    # A standalone title can also be a document or an editor tool window.
    if ($name -match '\.(?:vb|cs|fs|cpp|h|xaml|aspx|ascx|cshtml|razor|js|jsx|ts|tsx|py|json|md|html|css|ps1|xml|txt|ya?ml|sql|log|config)$' -or
        $name -match '^(?:Welcome|Start Window|Git Changes|Solution Explorer|Output|Settings|Untitled(?:-\d+)?|Visual Studio Code|Microsoft Visual Studio)$') { return }
    return $name
}

function Get-VisualStudioSummary($Observations) {
    $previous = $null
    $currentProject = $null
    $row = $null
    foreach ($item in $Observations | Sort-Object At, Sequence) {
        $project = Get-ObservedProject $item.Activity
        if ($null -eq $previous -or $item.At.Date -ne $previous.Date -or ($item.At - $previous).TotalHours -ge 3 -or
            ($project -and $currentProject -and $project -ne $currentProject)) {
            if ($row.Activity) { $row }
            $currentProject = $null
            $topics = [Collections.Generic.List[string]]::new()
            $row = [pscustomobject]@{ At = $item.At; Activity = '' }
        }
        if ($project) { $currentProject = $project }
        $topic = Get-VisualStudioTopic $item.Activity
        if ($topic -and !$topics.Contains($topic)) { $topics.Add($topic) }
        $row.Activity = @(
            if ($currentProject) { "You had $currentProject open." }
            if ($topics.Count) { "Topics you viewed: $(Join-ActivityWords $topics)." }
        ) -join ' '
        $previous = $item.At
    }
    if ($row.Activity) { $row }
}

function Get-ObservationKey([datetime]$Day) {
    $Day.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
}

function Get-OldestObservationDay([datetime]$Today) {
    $Today.Date.AddDays(-30)
}

function Add-ObservationToDay($State, [datetime]$At, [string]$Activity) {
    if ($State.Rows.Count -ge 300) { return $false }
    $project = Get-ObservedProject $Activity
    if ($project -and $State.Project -and $project -ne $State.Project) { $State.Seen.Clear() }
    if ($project) { $State.Project = $project }
    if ($State.Seen.ContainsKey($Activity)) { return $false }
    $State.Seen[$Activity] = $true
    $State.Rows.Add([pscustomobject]@{ At = $At; Activity = $Activity; Sequence = $State.Rows.Count })
    return $true
}

function Read-ObservationDay([string]$Folder, [datetime]$Day) {
    $state = @{ Rows = [Collections.Generic.List[object]]::new(); Seen = @{}; Project = $null }
    $file = Join-Path $Folder ((Get-ObservationKey $Day) + '.csv')
    if ([IO.File]::Exists($file)) {
        foreach ($row in Import-Csv -LiteralPath $file -Encoding UTF8) {
            $at = [datetime]::ParseExact($row.Time, 'HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
            if ([string]::IsNullOrWhiteSpace($row.Activity)) { throw 'Invalid saved Visual Studio title.' }
            [void](Add-ObservationToDay $state $Day.Date.Add($at.TimeOfDay) $row.Activity)
        }
    }
    return $state
}

function Save-Observation([string]$Folder, [datetime]$At, [string]$Activity) {
    [void][IO.Directory]::CreateDirectory($Folder)
    $file = Join-Path $Folder ((Get-ObservationKey $At) + '.csv')
    [pscustomobject]@{ Time = $At.ToString('HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture); Activity = $Activity } |
        Export-Csv -LiteralPath $file -NoTypeInformation -Encoding UTF8 -Append
}

function Remove-ExpiredObservations([string]$Folder, [datetime]$Today, [hashtable]$Cache) {
    $oldest = Get-ObservationKey (Get-OldestObservationDay $Today)
    foreach ($key in @($Cache.Keys)) {
        if ([string]::CompareOrdinal($key, $oldest) -lt 0) { $Cache.Remove($key) }
    }
    Remove-ExpiredDayFiles $Folder $Today '.csv'
}

function Remove-ExpiredDayFiles([string]$Folder, [datetime]$Today, [ValidateSet('.txt','.csv')][string]$Extension) {
    $oldest = Get-OldestObservationDay $Today
    if ([IO.Directory]::Exists($Folder)) {
        foreach ($file in Get-ChildItem -LiteralPath $Folder -File -Filter "*$Extension") {
            $day = [datetime]::MinValue
            if ($file.Extension -ieq $Extension -and [datetime]::TryParseExact($file.BaseName, 'yyyy-MM-dd',
                [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$day) -and $day -lt $oldest) {
                Remove-Item -LiteralPath $file.FullName
            }
        }
    }
}

function Test-ObservationHistory {
    $folder = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
    $today = [datetime]::new(2026,12,2,9,15,0)
    $query = ConvertFrom-SsmsWindowTitle 'C:\Example\ItemSearch.sql - sample.database (example (12))* - Microsoft SQL Server Management Studio'
    if ($query -cne 'ItemSearch.sql' -or
        (ConvertFrom-SsmsWindowTitle 'SQLQuery1.sql* - Microsoft SQL Server Management Studio (Administrator)') -cne 'SQLQuery1.sql' -or
        (ConvertFrom-SsmsWindowTitle 'Object Explorer - Microsoft SQL Server Management Studio') -or
        (ConvertFrom-SsmsWindowTitle 'Connect - sample.sql - Microsoft SQL Server Management Studio')) {
        throw 'SSMS title recognition did not isolate the query filename.'
    }
    $codeRows = @(Get-VisualStudioSummary @(
        [pscustomobject]@{ At = $today; Activity = ConvertFrom-CodeWindowTitle 'CopyItem.ts - Sample.Tools - Visual Studio Code' }
        [pscustomobject]@{ At = $today.AddMinutes(2); Activity = ConvertFrom-CodeWindowTitle 'ReportBuilder.ts - Sample.Tools - Visual Studio Code' }
        [pscustomobject]@{ At = $today.AddMinutes(4); Activity = ConvertFrom-CodeWindowTitle 'LaunchTask.py - Demo (Web) - Visual Studio Code - Insiders' }
    ))
    if ($codeRows.Count -ne 2 -or $codeRows[0].Activity -notmatch 'Sample\.Tools.*copying items and building reports' -or
        $codeRows[1].Activity -notmatch 'Demo \(Web\).*launch task' -or
        (ConvertFrom-CodeWindowTitle 'Visual Studio Code') -or (ConvertFrom-CodeWindowTitle 'Example - Browser')) {
        throw 'VS Code title recognition or workspace grouping failed.'
    }
    $summary = @(Get-VisualStudioSummary @(
        [pscustomobject]@{ At = $today.AddMinutes(360); Activity = 'PrivatePage.vb' }
        [pscustomobject]@{ At = $today; Activity = 'Sample Tools.sln' }
        [pscustomobject]@{ At = $today.AddMinutes(1); Activity = 'CopyItem.vb' }
        [pscustomobject]@{ At = $today.AddMinutes(2); Activity = 'CopyItem.aspx' }
        [pscustomobject]@{ At = $today.AddMinutes(180); Activity = 'XmlImportManager.vb' }
    ))
    if ($summary.Count -ne 2 -or $summary[0].Activity -ne 'You had Sample Tools open. Topics you viewed: copying items and importing XML.' -or
        $summary[1].Activity -ne 'Topics you viewed: the private page.' -or $summary[1].At -ne $today.AddHours(6) -or
        @(Get-VisualStudioSummary @([pscustomobject]@{ At = $today; Activity = 'Welcome' })).Count -ne 0 -or
        (Get-VisualStudioTopic 'Sample Tools - ReportBuilder.vb') -ne 'building reports' -or
        (Get-VisualStudioTopic 'Sample Tools - SearchProductPrices.aspx.vb') -ne 'looking up product prices') {
        throw 'Visual Studio observations were not summarized by topic and gap.'
    }
    try {
        foreach ($offset in @(-31,-30,-1,0)) {
            Save-Observation $folder $today.AddDays($offset) 'Example, "project"'
        }
        $cache = @{ (Get-ObservationKey ($today.AddDays(-31))) = @{} }
        Remove-ExpiredObservations $folder $today $cache
        $yesterday = Read-ObservationDay $folder $today.AddDays(-1)
        if ($yesterday.Rows.Count -ne 1 -or $yesterday.Rows[0].At -ne $today.AddDays(-1) -or
            $cache.Count -ne 0 -or (Read-ObservationDay $folder $today.AddDays(-31)).Rows.Count -ne 0 -or
            (Read-ObservationDay $folder $today.AddDays(-30)).Rows.Count -ne 1) { throw 'Observation retention or reload failed.' }
        $visit = Read-ObservationDay $folder $today
        foreach ($title in @('Sample Tools - CopyItem.vb','Sample Tools - ReportBuilder.vb','Demo - Import.vb','Sample Tools - CopyItem.vb','Sample Tools - CopyItem.vb')) {
            if (Add-ObservationToDay $visit $today $title) { Save-Observation $folder $today $title }
        }
        $groups = @(Get-VisualStudioSummary (Read-ObservationDay $folder $today).Rows)
        if ($groups.Count -ne 3 -or $groups[0].Activity -notmatch 'Sample Tools.*copying items and building reports' -or
            $groups[1].Activity -notmatch 'Demo.*importing data' -or $groups[2].Activity -notmatch 'Sample Tools.*copying items' -or
            $visit.Rows.Count -ne 5) { throw 'Project switches or same-project grouping failed after reload.' }
    } finally {
        foreach ($offset in @(-31,-30,-1,0)) {
            [IO.File]::Delete((Join-Path $folder ((Get-ObservationKey ($today.AddDays($offset))) + '.csv')))
        }
        if ([IO.Directory]::Exists($folder)) { [IO.Directory]::Delete($folder) }
    }
}

function Get-LocalScanRoot([string]$Path) {
    if ($Path -notmatch '\A[A-Z]:\\' -or $Path.Substring(2).Contains(':')) { throw 'Choose a local project folder.' }
    $root = [IO.DirectoryInfo]::new([IO.Path]::GetFullPath($Path))
    if (!$root.Parent -or [IO.DriveInfo]::new($root.Root.FullName).DriveType -notin 'Fixed','Removable') {
        throw 'Choose a project folder on a local drive, not an entire drive.'
    }
    $excluded = [IO.FileAttributes]'Hidden,System,ReparsePoint'
    for ($dir = $root; $dir.Parent; $dir = $dir.Parent) {
        if ($dir.Name.StartsWith('.') -or $dir.Name.Contains('~') -or $dir.Attributes -band $excluded) {
            throw 'Choose a regular folder outside hidden, system or linked directories.'
        }
    }
    $root
}

function Read-FolderSnapshot([string]$Path, [datetime]$Since = [datetime]::MinValue, [switch]$Tracking, [string[]]$DayKeys) {
    $root = Get-LocalScanRoot $Path
    $excluded = [IO.FileAttributes]'Hidden,System,ReparsePoint'
    $skipDirs = @('bin','obj','node_modules','packages','dist','build')
    $pending = [Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    $pending.Push($root)
    $days = @{}
    $visited = 0
    while ($pending.Count) {
        $dir = $pending.Pop()
        if ([IO.File]::GetAttributes($dir.FullName) -band $excluded) { throw 'Folder changed during scan. Select it again.' }
        foreach ($entry in $dir.EnumerateFileSystemInfos()) {
            if (++$visited -gt 25000) { throw 'Folder is too large. Select a smaller project subfolder.' }
            if ($entry.Name.StartsWith('.') -or $entry.Attributes -band $excluded) { continue }
            if ($entry -is [IO.DirectoryInfo]) {
                if ($Tracking -and ($entry.Name -match '(?i)copy|backup' -or $entry.Name -eq 'copilot-worktrees')) { continue }
                if ($entry.Name -notin $skipDirs) { $pending.Push($entry) }
            } else {
                if ($Tracking -and $entry.Extension -notin '.vb','.aspx','.sql') { continue }
                $at = $entry.LastWriteTime
                if ($at -lt $Since) { continue }
                $key = Get-ObservationKey $at
                if ($DayKeys -and $key -notin $DayKeys) { continue }
                if (!$days.ContainsKey($key)) { $days[$key] = [Collections.Generic.List[object]]::new() }
                $name = $entry.FullName.Substring($root.FullName.TrimEnd('\').Length + 1)
                $days[$key].Add([pscustomobject]@{ Name = $name; At = $at })
            }
        }
    }
    $days
}

function Get-PageTopic([string]$Name) {
    $leaf = ($Name -split '[\\/]')[-1]
    if ($leaf -match '^(.+?)\.aspx(?:\.(?:designer\.)?vb)?$' -or $leaf -match '^(.+)\.sql$') {
        $stem = $Matches[1]
    } elseif ($leaf -match '^(.+?)(?:\.designer)?\.vb$') {
        $stem = $Matches[1]
        # Without reading source, only identify standalone VB pages by UI naming conventions.
        if ($stem -cnotmatch '^(?i:frm|form|uc)[A-Z0-9_]' -and $stem -notmatch '(?:Page|Form|View|Control)$') { return }
        $stem = $stem -creplace '^(?:frm|uc)(?=[A-Z0-9_])',''
    } else { return }
    $topic = (($stem -creplace '([A-Z]+)([A-Z][a-z])','$1 $2' -creplace '([a-z0-9])([A-Z])','$1 $2') -replace '[._\s-]+',' ').Trim()
    if ($topic -match '^Search Import(?:ed)? Items?$') { return 'Search Imported Items' }
    $topic
}

function Get-ObservedPageTopic([string]$Title) {
    $document = ($Title -split '\s+-\s+')[-1].Trim()
    # Saved editor titles may include tab state after the filename.
    Get-PageTopic ($document -replace '(?:\s*(?:\*|\[(?:Read Only|Design|Designer)\]))+$','')
}

function Read-RepoSuggestions([string]$Path, [datetime]$Today, [datetime]$ViewDay = $Today) {
    $root = Get-LocalScanRoot $Path
    $yesterday = $Today.Date.AddDays(-1)
    $dayKeys = @((Get-ObservationKey $yesterday), (Get-ObservationKey $Today), (Get-ObservationKey $ViewDay)) | Select-Object -Unique
    $rows = [Collections.Generic.List[object]]::new()
    $skipped = 0
    foreach ($project in $root.EnumerateDirectories()) {
        if ($project.Name.StartsWith('.') -or $project.Name -match 'copy|backup' -or $project.Name -in 'copilot-worktrees','bin','obj','node_modules','packages','dist','build' -or
            $project.Attributes -band [IO.FileAttributes]'Hidden,System,ReparsePoint') { continue }
        try { $days = Read-FolderSnapshot $project.FullName -DayKeys $dayKeys -Tracking }
        catch { $skipped++; continue }
        foreach ($key in $dayKeys) {
            foreach ($file in $days[$key]) {
                $topic = Get-PageTopic $file.Name
                if ($topic) { $rows.Add([pscustomobject]@{ Project = $project.Name; File = $file.Name; Topic = $topic; At = $file.At }) }
            }
        }
    }
    [pscustomobject]@{ Rows = $rows; Skipped = $skipped }
}

function Merge-RepoSuggestions($History, $Rows, [datetime]$Today, [datetime]$ViewDay = $Today) {
    foreach ($row in $Rows) {
        $day = Get-ObservationKey $row.At
        if (!$History.ContainsKey($day)) { $History[$day] = @{} }
        $key = $row.Project + [char]0 + $row.File
        if (!$History[$day].ContainsKey($key) -or $row.At -gt $History[$day][$key].At) { $History[$day][$key] = $row }
    }
    $oldest = Get-ObservationKey ($Today.AddDays(-30))
    $viewKey = Get-ObservationKey $ViewDay
    foreach ($key in @($History.Keys)) { if ($key -lt $oldest -and $key -ne $viewKey) { $History.Remove($key) } }
}

function Test-RepoScanDue([datetime]$Now, [datetime]$LastAttempt) {
    $Now.Hour -ge 16 -and $LastAttempt.Date -lt $Now.Date
}

function Get-ProjectDisplayName([string]$Name) {
    # A numbered team prefix followed by an area is not part of the project name.
    $short = $Name -replace '^[a-z]+\d+[-_][^-_]+[-_](?=\S)',''
    if ($short.Trim() -ieq 'SAMPLESLN') { return 'SAMPLE' }
    $words = ($short -creplace '([a-z0-9])([A-Z])','$1 $2' -replace '[-_.\s]+',' ').Trim() -split ' '
    ($words | ForEach-Object {
        if ($_ -ieq 'sample') { 'SAMPLE' }
        elseif ($_ -cmatch '^[a-z]') { $_.Substring(0,1).ToUpperInvariant() + $_.Substring(1) }
        else { $_ }
    }) -join ' '
}

function Get-FileChangeSummary($Files) {
    $previous = $null
    foreach ($item in $Files | Sort-Object At,Project,File) {
        if (!$previous -or $item.Project -ne $previous.Project -or $item.At.Date -ne $previous.At.Date -or ($item.At - $previous.At).TotalHours -ge 3) {
            if ($previous) { $row }
            $topics = [Collections.Generic.List[string]]::new()
            $row = [pscustomobject]@{ At = $item.At; Activity = '' }
        }
        if ($item.Topic -notin $topics) {
            $topics.Add($item.Topic)
            $noun = if ($topics.Count -eq 1) { 'page' } else { 'pages' }
            $row.Activity = "Worked on the $(Join-ActivityWords $topics) $noun in $(Get-ProjectDisplayName $item.Project)."
        }
        $previous = $item
    }
    if ($previous) { $row }
}

function Get-DailyPageSummary($Files, $ViewedTopics) {
    $pages = [ordered]@{}
    $topics = @(foreach ($file in ($Files | Sort-Object At -Descending)) { $file.Topic })
    foreach ($name in ($topics + @($ViewedTopics))) {
        $topic = ($name -replace '\s+',' ').Trim()
        $key = $topic -replace '\s',''
        if ($key -and !$pages.Contains($key)) { $pages[$key] = $topic }
    }
    $pages.Values -join ', '
}

function Get-EditorProjectLabel([string]$Activity) {
    if ($Activity -notmatch '\s+-\s+' -and (Get-ObservedPageTopic $Activity)) { return '' }
    $project = Get-ObservedProject ($Activity -replace '\s+\((Running|Debugging)\)(?=\s+-\s+|$)','')
    if ($project) { return Get-ProjectDisplayName $project }
    return ''
}

function Get-DailyPageSessions($Files, $Views) {
    $groups = @{}
    foreach ($item in $Files) {
        $project = Get-ProjectDisplayName $item.Project
        if (!$groups.ContainsKey($project)) { $groups[$project] = @{ Files=@(); Views=@() } }
        $groups[$project].Files += $item
    }
    foreach ($item in $Views) {
        $project = [string](Get-EditorProjectLabel $item.Activity)
        if (!$groups.ContainsKey($project)) { $groups[$project] = @{ Files=@(); Views=@() } }
        $groups[$project].Views += $item
    }
    $sessions = foreach ($project in $groups.Keys) {
        foreach ($session in (Get-ProjectPageSessions $groups[$project].Files $groups[$project].Views)) {
            [pscustomobject]@{ Project=$project; At=$session.At; Files=$session.Files; Views=$session.Views }
        }
    }
    $sessions | Where-Object { $_ } | Sort-Object At,Project
}

function Get-ProjectPageSessions($Files, $Views) {
    $changes = @{}
    $events = @(
        foreach ($file in $Files) {
            $key = $file.Topic -replace '\s',''
            if (!$changes.ContainsKey($key)) { $changes[$key] = [Collections.Generic.List[object]]::new() }
            $changes[$key].Add($file)
            [pscustomobject]@{ At=$file.At; File=$file; Topic=$file.Topic }
        }
        foreach ($view in $Views) {
            $topic = Get-ObservedPageTopic $view.Activity
            if ($topic) { [pscustomobject]@{ At=$view.At; File=$null; Topic=$topic } }
        }
    )
    $previous = $null
    $session = $null
    $seen = @{}
    foreach ($event in ($events | Sort-Object At)) {
        if (!$previous -or ($event.At - $previous).TotalHours -ge 3) {
            if ($session) { $session }
            $session = $null
            $firstViews = @{}
        }
        $previous = $event.At
        $key = $event.Topic -replace '\s',''
        if ($seen.ContainsKey($key)) { continue }
        if (!$event.File -and $changes.ContainsKey($key)) {
            if (!$firstViews.ContainsKey($key)) { $firstViews[$key] = $event.At }
            continue
        }
        $seen[$key] = $true
        if (!$session) { $session = [pscustomobject]@{ At=$event.At; FirstChange=$null; FirstView=$null; Files=[Collections.Generic.List[object]]::new(); Views=[ordered]@{} } }
        if ($event.File) {
            if ($firstViews.ContainsKey($key) -and $firstViews[$key] -lt $session.At) { $session.At = $firstViews[$key] }
            if (!$session.FirstChange) { $session.FirstChange = $event.At }
            $session.Files.AddRange($changes[$key])
        } else {
            if (!$session.FirstView) { $session.FirstView = $event.At }
            $session.Views[$key] = $event.Topic
        }
    }
    if ($session) { $session }
}

function Get-ProjectOnlyVisits($Views, $Files) {
    $covered = @{}
    foreach ($file in $Files) { $covered[(Get-ProjectDisplayName $file.Project)] = $true }
    $visits = [ordered]@{}
    foreach ($entry in ($Views | Sort-Object At)) {
        $label = Get-EditorProjectLabel $entry.Activity
        if (!$label) { continue }
        if (Get-ObservedPageTopic $entry.Activity) { $covered[$label] = $true; continue }
        if (!$visits.Contains($label)) {
            $visits[$label] = [pscustomobject]@{ At=$entry.At; Project=$label; Source=$entry.Source }
        }
    }
    foreach ($visit in $visits.Values) { if (!$covered.ContainsKey($visit.Project)) { $visit } }
}

function Test-FolderSnapshot {
    $past = [datetime]'2026-03-03T08:00:00'
    $mixedPages = @(Get-DailyPageSessions @() @(
        [pscustomobject]@{ At=$past; Activity='Items.aspx' }
        [pscustomobject]@{ At=$past.AddMinutes(1); Activity='Portal - Items.aspx' }
    ))
    if ($mixedPages.Count -ne 2 -or $mixedPages[0].Project -cne '' -or $mixedPages[0].Views.Values -notcontains 'Items' -or
        $mixedPages[1].Project -cne 'Portal') { throw 'A standalone page must remain visible separately from named projects.' }
    $savedPages = @(Get-DailyPageSessions @() @(
        [pscustomobject]@{ At=$past; Activity='Portal - Items.aspx.vb*' }
        [pscustomobject]@{ At=$past.AddMinutes(1); Activity='Portal - Items.aspx [Design]' }
        [pscustomobject]@{ At=$past.AddMinutes(2); Activity='Portal - FindOrders.sql [Read Only]' }
        [pscustomobject]@{ At=$past.AddMinutes(3); Activity='Portal - OrderModel.vb*' }
    ))
    if ($savedPages.Count -ne 1 -or ($savedPages[0].Views.Values -join ', ') -cne 'Items, Find Orders') { throw 'Saved page titles with editor state were not summarized correctly.' }
    $start = [datetime]'2026-03-03T08:00:00'
    $aliasSessions = @(Get-DailyPageSessions @(
        [pscustomobject]@{ At=$start.AddMinutes(2); Project='SAMPLE'; Topic='Items' }
    ) @([pscustomobject]@{ At=$start; Activity='SAMPLESLN - Items.aspx' }))
    if ($aliasSessions.Count -ne 1 -or $aliasSessions[0].Project -cne 'SAMPLE' -or $aliasSessions[0].At -ne $start -or
        (Get-DailyPageSummary $aliasSessions[0].Files $aliasSessions[0].Views.Values) -cne 'Items') { throw 'Solution and project aliases must show the page once at its first observation in the session.' }
    $visits = @(Get-ProjectOnlyVisits @(
        [pscustomobject]@{ At=$start; Source='VS Code'; Activity='Portal - Settings.json' }
        [pscustomobject]@{ At=$start.AddMinutes(2); Source='VS Code'; Activity='Portal - Helper.cs' }
        [pscustomobject]@{ At=$start; Source='Visual Studio'; Activity='Demo - Helper.cs' }
        [pscustomobject]@{ At=$start.AddHours(1); Source='Visual Studio'; Activity='Demo - Accounts.aspx' }
    ) @())
    if ($visits.Count -ne 1 -or $visits[0].Project -ne 'Portal' -or $visits[0].Source -ne 'VS Code' -or $visits[0].At -ne $start) { throw 'Project-only activity missing or duplicated.' }
    $sessions = @(Get-DailyPageSessions @([pscustomobject]@{ At=$start; Project='Demo'; Topic='Accounts' }) @(
        [pscustomobject]@{ At=$start.AddMinutes(179); Activity='Demo - Accounts.aspx' }
        [pscustomobject]@{ At=$start.AddMinutes(359); Activity='Demo - Search.aspx.vb' }
        [pscustomobject]@{ At=$start.AddMinutes(360); Activity='Demo - Search.aspx' }
        [pscustomobject]@{ At=$start.AddMinutes(540); Activity='Demo - Search.aspx' }
    ))
    if ($sessions.Count -ne 2 -or $sessions[0].Files.Count -ne 1 -or $sessions[1].Views.Count -ne 1 -or
        $sessions[1].At -ne $start.AddMinutes(359)) { throw 'Incorrect three-hour boundary for opened pages.' }
    $changedTwice = @(Get-DailyPageSessions @(
        [pscustomobject]@{ At=$start.AddHours(3); Project='Demo'; Topic='Accounts' }
        [pscustomobject]@{ At=$start.AddHours(6); Project='Portal'; Topic='ACCOUNTS' }
    ) @([pscustomobject]@{ At=$start; Activity='Demo (Running) - Accounts.aspx' }
        [pscustomobject]@{ At=$start.AddHours(6); Activity='Portal - Reports.sql' }))
    if ($changedTwice.Count -ne 2 -or $changedTwice[0].Project -ne 'Demo' -or $changedTwice[0].At -ne $start.AddHours(3) -or
        $changedTwice[1].Project -ne 'Portal' -or $changedTwice[1].Views.Count -ne 1 -or
        (Get-DailyPageSummary $changedTwice[0].Files) -ine 'Accounts') { throw 'Page activity should be deduplicated separately for each project.' }
    $dailySample = @(
        [pscustomobject]@{ Project='Demo'; Topic='Search Imported Item'; At=4 }
        [pscustomobject]@{ Project='Demo'; Topic='SEARCH  IMPORTED ITEM'; At=3 }
        [pscustomobject]@{ Project='Demo'; Topic='Recent Orders'; At=2 }
        [pscustomobject]@{ Project='Portal'; Topic='Search ImportedItem'; At=1 }
    )
    $dailyText = Get-DailyPageSummary $dailySample @('Recent Orders','Reports')
    $aliasRows = foreach ($name in 'SearchImportedItems.aspx','SearchImportItems.aspx.vb','SearchImportHistory.sql') {
        [pscustomobject]@{ Project='Example'; Topic=(Get-PageTopic $name); At=1 }
    }
    $aliasText = (Get-DailyPageSummary $aliasRows) -join ' '
    if ([regex]::Matches($aliasText,'Search Imported Items').Count -ne 1 -or $aliasText -match 'Search Import Items' -or
        $aliasText -notmatch 'Search Import History') { throw 'Import search variants should share one page label without hiding history.' }
    if ($dailyText -cne 'Search Imported Item, Recent Orders, Reports') { throw 'Expected only distinct page names in daily description.' }
    if ((Get-ProjectDisplayName 'team1-apps-sample') -cne 'SAMPLE' -or
        (Get-ProjectDisplayName 'team1-apps-catalog') -cne 'Catalog' -or
        (Get-ProjectDisplayName 'team2-tools-item-review') -cne 'Item Review' -or
        (Get-ProjectDisplayName 'InvoicePortal') -cne 'Invoice Portal') { throw 'Incorrect project display name.' }
    $day = [datetime]'2026-03-03'
    if ((Test-RepoScanDue $day.AddHours(16).AddSeconds(-1) $day.AddDays(-1)) -or
        !(Test-RepoScanDue $day.AddHours(16) $day.AddDays(-1)) -or
        (Test-RepoScanDue $day.AddHours(20) $day.AddHours(16)) -or
        !(Test-RepoScanDue $day.AddDays(1).AddHours(19) $day.AddHours(16))) { throw 'End-of-day scan timing incorrect.' }
    $root = [IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot ([guid]::NewGuid().ToString())))
    try {
        $a = [datetime]'2026-03-03'
        foreach ($sub in 'src','.git','bin') {
            $dir = $root.CreateSubdirectory($sub)
            $file = Join-Path $dir.FullName 'Sample.cs'
            [IO.File]::WriteAllText($file,'synthetic')
            [IO.File]::SetLastWriteTime($file,$a)
        }
        $snapshot = Read-FolderSnapshot $root.FullName
        $key = Get-ObservationKey $a
        if ($snapshot.Count -ne 1 -or $snapshot[$key].Count -ne 1 -or $snapshot[$key][0].Name -ne 'src\Sample.cs' -or $snapshot[$key][0].At -ne $a) {
            throw 'Folder snapshot did not isolate the selected local day and visible source file.'
        }
        $blocked = $false
        try { $null = Read-FolderSnapshot (Join-Path $root.FullName '.git') } catch { $blocked = $true }
        if (!$blocked) { throw 'Git metadata folder should not be selectable.' }
        $project = $root.CreateSubdirectory('Example')
        $nested = $project.CreateSubdirectory('Pages')
        $file = Join-Path $nested.FullName 'frmItemManager.vb'
        [IO.File]::WriteAllText($file,'synthetic')
        [IO.File]::SetLastWriteTime($file,$a)
        $project.LastWriteTime = $a.AddDays(-2)
        $null = $root.CreateSubdirectory('Example Copy')
        [IO.File]::Copy($file,(Join-Path $root.FullName 'Example Copy\Excluded.vb'))
        foreach ($ignored in 'web.config','settings.JSON','SearchImportItemModel.vb','Helper.vb','Unmarked.vb') {
            $p = Join-Path $nested.FullName $ignored
            [IO.File]::Copy($file,$p)
        }
        $markup = Join-Path $nested.FullName 'ItemManager.ASPX'
        [IO.File]::Copy($file,$markup)
        $result = Read-RepoSuggestions $root.FullName $a
        $history = @{}
        Merge-RepoSuggestions $history $result.Rows $a
        Merge-RepoSuggestions $history $result.Rows $a
        if ($result.Skipped -or $history[$key].Count -ne 2 -or !($history[$key].Values | Where-Object { $_.Project -eq 'Example' -and $_.Topic -ceq 'Item Manager' })) { throw 'Daily repo suggestions incorrect.' }
        $behind = Join-Path $nested.FullName 'ItemManager.aspx.designer.vb'
        [IO.File]::Copy($file,$behind)
        $later = Join-Path $nested.FullName 'SearchItems.aspx.vb'
        [IO.File]::Copy($file,$later)
        [IO.File]::SetLastWriteTime($later,$a.AddMinutes(30))
        $groups = @(Get-FileChangeSummary (Read-RepoSuggestions $root.FullName $a).Rows)
        if ($groups.Count -ne 1 -or $groups[0].Activity -cne 'Worked on the Item Manager and Search Items pages in Example.') { throw 'Page grouping or filename filtering failed.' }
        [IO.File]::SetLastWriteTime($later,$a.AddHours(3))
        $groups = @(Get-FileChangeSummary (Read-RepoSuggestions $root.FullName $a).Rows)
        if ($groups.Count -ne 2 -or $groups[1].Activity -cne 'Worked on the Search Items page in Example.') { throw 'Page timing boundary failed.' }
        [IO.File]::Delete($behind)
        [IO.File]::Delete($later)
        [IO.File]::SetLastWriteTime($file,$a.AddDays(1))
        $late = Join-Path $nested.FullName 'LateChange.sql'
        [IO.File]::WriteAllText($late,'synthetic')
        [IO.File]::SetLastWriteTime($late,$a.AddHours(18))
        Merge-RepoSuggestions $history (Read-RepoSuggestions $root.FullName $a.AddDays(1)).Rows $a.AddDays(1)
        $nextKey = Get-ObservationKey $a.AddDays(1)
        if ($history.Count -ne 2 -or $history[$key].Count -ne 3 -or $history[$nextKey].Count -ne 1 -or
            !($history[$key].Values | Where-Object { $_.Topic -ceq 'Late Change' -and $_.At -eq $a.AddHours(18) })) { throw 'Missed edit not recorded on its original day.' }
        $older = $a.AddDays(-40)
        $second = Join-Path $project.FullName 'frmItemManager.vb'
        [IO.File]::Copy($file,$second)
        foreach ($p in $file,$second) { [IO.File]::SetLastWriteTime($p,$older) }
        $history = @{}
        Merge-RepoSuggestions $history (Read-RepoSuggestions $root.FullName $a $older).Rows $a $older
        $files = $history[(Get-ObservationKey $older)].Values.File
        if ($files.Count -ne 2 -or 'Pages\frmItemManager.vb' -notin $files -or 'frmItemManager.vb' -notin $files) { throw 'Selected-day file paths were lost.' }
    } finally { $root.Delete($true) }
}

function Test-ActivityImports {
    $day = [datetime]::new(2026, 12, 1)
    $seconds = ([DateTimeOffset]::new($day.AddHours(12))).ToUnixTimeSeconds()
    $hash = 'a' * 40
    $secondHash = 'b' * 64
    $path = Join-Path $env:LOCALAPPDATA ([IO.Path]::ChangeExtension([IO.Path]::GetRandomFileName(), 'tsv'))
    try {
        @("commit_hash`tauthor_unix_seconds", "$hash`t$seconds", "$($hash.ToUpperInvariant())`t$seconds",
            "$secondHash`t$($seconds + 86400)") | Set-Content -LiteralPath $path -Encoding Ascii
        $snapshot = Read-ActivityImport $path
        $rows = @(Get-ImportedActivity $snapshot $day)
        if ($snapshot.Source -ne 'Git' -or $rows.Count -ne 1 -or $rows[0].Activity -ne $hash -or
            @(Get-ImportedActivity $snapshot $day.AddDays(1))[0].Activity -ne $secondHash) {
            throw 'Git import did not deduplicate or filter by local author date.'
        }

        @("date`twork_item_id", "2026-12-01`t123", "2026-12-01`t123", "2026-12-02`t123") |
            Set-Content -LiteralPath $path -Encoding Ascii
        $snapshot = Read-ActivityImport $path
        $rows = @(Get-ImportedActivity $snapshot $day)
        if ($snapshot.Source -ne 'Azure Boards' -or $rows.Count -ne 1 -or $rows[0].Activity -ne 'Work item #123' -or
            @(Get-ImportedActivity $snapshot $day.AddDays(1)).Count -ne 1) {
            throw 'Boards import did not deduplicate by item and date.'
        }

        @("date`trecorded_minutes", "2026-12-01`t0") | Set-Content -LiteralPath $path -Encoding Ascii
        $snapshot = Read-ActivityImport $path
        $rows = @(Get-ImportedActivity $snapshot $day)
        if ($snapshot.Source -ne 'TimeTrack' -or $rows.Count -ne 1 -or $rows[0].Activity -ne '0 recorded minutes' -or
            @(Get-ImportedActivity $snapshot $day.AddDays(1)).Count -ne 0) {
            throw 'TimeTrack import confused a recorded zero with a missing day.'
        }
        Set-Content -LiteralPath $path -Value "date`trecorded_minutes" -Encoding Ascii
        if ((Read-ActivityImport $path).ByDay.Count -ne 0) { throw 'Header-only import did not produce an empty snapshot.' }

        $invalid = @(
            "commit_hash`tauthor_unix_seconds`n$hash`t$seconds`n$hash`t$($seconds + 1)"
            "commit_hash`tauthor_unix_seconds`n$hash`t253402300800"
            "date`twork_item_id`n2026-02-30`t123"
            "date`twork_item_id`n2026-12-01`t123`textra"
            "date`trecorded_minutes`n2026-12-01`t30`n2026-12-01`t31"
            "date`trecorded_minutes`n2026-12-01`t1441"
        )
        foreach ($fixture in $invalid) {
            Set-Content -LiteralPath $path -Value $fixture -Encoding Ascii
            $rejected = $false
            try { $null = Read-ActivityImport $path }
            catch { $rejected = $_.Exception.Message -match 'line [0-9]+\.'; if (!$rejected) { throw } }
            if (!$rejected) { throw 'Invalid activity metadata was accepted.' }
        }
    } finally { Remove-Item -LiteralPath $path -ErrorAction SilentlyContinue }
}

if ($SelfTest) {
    Test-FolderSnapshot
    Test-ActivityImports
    $appointment = [pscustomobject]@{ Subject = ' Example meeting ' }
    if ((Get-CalendarLabel $appointment) -ne 'Example meeting' -or
        (Get-CalendarLabel ([pscustomobject]@{ Subject = ' ' })) -ne 'Scheduled event') {
        throw 'Outlook calendar label test failed.'
    }
    Test-ObservationHistory
    'Synthetic activity imports passed.'
}

if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Run this script with Windows PowerShell and the -STA flag.' }
Add-Type -AssemblyName System.Windows.Forms,System.Drawing,System.Runtime.WindowsRuntime
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
public class CompanionWindow : Form {
    protected override bool ShowWithoutActivation { get { return true; } }
}
public static class TimeTrackWindow {
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int Left,Top,Right,Bottom; }
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h,out Rect r);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr h);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h,IntPtr dc,uint flags);
    [DllImport("user32.dll",SetLastError=true)] static extern bool SetWindowPos(IntPtr h,IntPtr after,int x,int y,int cx,int cy,uint flags);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr parent,IntPtr after,string cls,string title);
    [DllImport("user32.dll")] static extern IntPtr SendMessageTimeout(IntPtr h,uint msg,IntPtr w,IntPtr l,uint flags,uint ms,out IntPtr result);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h,StringBuilder b,int max);
    public static string Title(IntPtr h) { var b=new StringBuilder(512); GetWindowText(h,b,b.Capacity);return b.ToString(); }
    public static bool PaintDatePicker(IntPtr h,IntPtr dc) {
        IntPtr ignored;
        return SendMessageTimeout(h,0,IntPtr.Zero,IntPtr.Zero,3,200,out ignored)!=IntPtr.Zero && PrintWindow(h,dc,1);
    }
    public static void SetAboveWithoutActivation(IntPtr h,bool above) {
        if(!SetWindowPos(h,new IntPtr(above ? -1 : -2),0,0,0,0,0x0013))
            throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
    }
    public static IntPtr ActiveDatePicker(IntPtr h) {
        var mdi=FindWindowEx(h,IntPtr.Zero,"MDIClient",null);
        IntPtr active;
        if(mdi==IntPtr.Zero || SendMessageTimeout(mdi,0x0229,IntPtr.Zero,IntPtr.Zero,3,200,out active)==IntPtr.Zero ||
            active==IntPtr.Zero || GetDlgCtrlID(active)!=200 || Title(active)!="Time Entry") return IntPtr.Zero;
        var group=FindWindowEx(active,IntPtr.Zero,"FNUDO3",null);
        if(group==IntPtr.Zero || GetDlgCtrlID(group)!=1001) return IntPtr.Zero;
        return FindWindowEx(group,IntPtr.Zero,"pbdw",null);
    }
}
'@ -ReferencedAssemblies System.Windows.Forms

$script:ocr = $null
$script:ocrWarning = ''
try {
    $script:ocr = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]::TryCreateFromUserProfileLanguages()
    if (!$script:ocr) { $script:ocrWarning = 'Windows OCR is not available. Select the same date manually.' }
} catch { $script:ocrWarning = 'Windows OCR could not start. Select the same date manually.' }
$asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Length -eq 1 -and $_.GetGenericArguments().Length -eq 1
} | Select-Object -First 1

function Wait-WinRt($Operation, [type]$ResultType) {
    $task = $asTask.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    if (!$task.Wait(2000)) { throw 'Windows OCR timed out.' }
    $task.GetAwaiter().GetResult()
}

function Read-DateImage([Drawing.Bitmap]$Bitmap) {
    $memory = [IO.MemoryStream]::new()
    $stream = $pixels = $null
    try {
        $Bitmap.Save($memory,[Drawing.Imaging.ImageFormat]::Png)
        $memory.Position = 0
        $stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($memory)
        $decoderType = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Foundation,ContentType=WindowsRuntime]
        $decoder = Wait-WinRt ($decoderType::CreateAsync($stream)) $decoderType
        $pixels = Wait-WinRt ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap,Windows.Foundation,ContentType=WindowsRuntime])
        $result = Wait-WinRt ($script:ocr.RecognizeAsync($pixels)) ([Windows.Media.Ocr.OcrResult,Windows.Foundation,ContentType=WindowsRuntime])
        Find-DisplayedDate $result.Text
    } finally {
        if ($pixels) { $pixels.Dispose() }
        if ($stream) { $stream.Dispose() }
        $memory.Dispose()
    }
}

function Read-TrackerDate([intptr]$Picker, [intptr]$Tracker) {
    $rect = [TimeTrackWindow+Rect]::new()
    if (![TimeTrackWindow]::GetWindowRect($Picker, [ref]$rect)) { return }
    $width = $rect.Right - $rect.Left
    $height = $rect.Bottom - $rect.Top
    if ($width -lt 65 -or $width -gt 500 -or $height -lt 12 -or $height -gt 100) { return }
    $bitmap = [Drawing.Bitmap]::new($width,$height)
    $zoom = [Drawing.Bitmap]::new($width * 3,$height * 3)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $scaled = [Drawing.Graphics]::FromImage($zoom)
    try {
        $hdc = $graphics.GetHdc()
        try { $painted = [TimeTrackWindow]::PaintDatePicker($Picker,$hdc) }
        finally { $graphics.ReleaseHdc($hdc) }
        if (!$painted -or [TimeTrackWindow]::ActiveDatePicker($Tracker) -ne $Picker) { return }
        $scaled.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $scaled.DrawImage($bitmap,0,0,$zoom.Width,$zoom.Height)
        Read-DateImage $zoom
    } finally { $scaled.Dispose(); $graphics.Dispose(); $zoom.Dispose(); $bitmap.Dispose() }
}

if ($SelfTest) {
    $expected = [datetime]'2026-12-01'
    if ((Find-DisplayedDate 'Tue Dec 01, 2026') -ne $expected -or (Find-DisplayedDate 'Nov 30, 2026 Dec 01, 2026')) {
        throw 'Date recognition accepted the wrong date.'
    }
    if (!$script:ocr) { throw $script:ocrWarning }
    $image = [Drawing.Bitmap]::new(465,75)
    $g = [Drawing.Graphics]::FromImage($image)
    $font = [Drawing.Font]::new('Segoe UI',26)
    try {
        $g.Clear([Drawing.Color]::White)
        $g.DrawString('Tue Dec 01, 2026',$font,[Drawing.Brushes]::Black,8,7)
        if ((Read-DateImage $image) -ne $expected) { throw 'OCR did not recognize the synthetic date picker.' }
    } finally { $font.Dispose(); $g.Dispose(); $image.Dispose() }
    'Date parsing and Windows OCR passed.'
    return
}

$newInstance = $false
$mutex = [Threading.Mutex]::new($true,'Local\TimeTrackActivityCompanion',[ref]$newInstance)
if (!$newInstance) { $mutex.Dispose(); return }
[Windows.Forms.Application]::EnableVisualStyles()
$form = [CompanionWindow]::new()
$form.Text = 'TimeTrack Entry Helper | Activity suggestions'
$form.Size = [Drawing.Size]::new(760,470)
$form.MinimumSize = [Drawing.Size]::new(650,330)
$form.StartPosition = 'CenterScreen'
$form.ShowInTaskbar = $false
$form.Font = [Drawing.Font]::new('Segoe UI',10)
$header = [Windows.Forms.FlowLayoutPanel]::new()
$header.Dock = 'Top'
$header.AutoSize = $true
$header.Padding = [Windows.Forms.Padding]::new(8,8,0,0)
$date = [Windows.Forms.DateTimePicker]::new()
$date.Format = 'Long'
$date.Width = 205
$date.AccessibleName = 'Activity date'
$sync = [Windows.Forms.CheckBox]::new()
$sync.Text = 'Follow TimeTrack date'
$sync.AutoSize = $true
$sync.Checked = [bool]$script:ocr
$sync.Enabled = [bool]$script:ocr
$sync.Margin = [Windows.Forms.Padding]::new(8,6,6,0)
$date.Enabled = !$sync.Checked
$refresh = [Windows.Forms.Button]::new()
$refresh.Text = 'Refresh'
$refresh.AutoSize = $true
$import = [Windows.Forms.Button]::new()
$import.Text = 'Import data...'
$import.AutoSize = $true
$quickNote = [Windows.Forms.Button]::new()
$quickNote.Text = 'Quick Note'
$quickNote.AutoSize = $true
$import.Visible = $false
$azureButton = [Windows.Forms.Button]::new()
$azureButton.Text = 'Connect to Azure DevOps'
$azureButton.AutoSize = $true
$header.Controls.AddRange(@($date,$sync,$refresh,$quickNote,$import,$azureButton))
$grid = [Windows.Forms.DataGridView]::new()
$grid.Dock = 'Fill'
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.RowHeadersVisible = $false
$grid.AutoSizeColumnsMode = 'Fill'
$grid.AutoSizeRowsMode = 'DisplayedCells'
$grid.BackgroundColor = [Drawing.Color]::White
$grid.AccessibleName = 'Suggested activities'
foreach ($name in @('Source','When','Activity')) {
    $index = $grid.Columns.Add($name,$name)
    $grid.Columns[$index].FillWeight = if ($name -eq 'Activity') { 250 } else { 100 }
}
$grid.Columns['Activity'].DefaultCellStyle.WrapMode = 'True'
$grid.Columns['Source'].DefaultCellStyle.WrapMode = 'True'
$footer = [Windows.Forms.Label]::new()
$footer.Dock = 'Bottom'
$footer.AutoSize = $true
$importTip = [Windows.Forms.ToolTip]::new()
$footer.Padding = [Windows.Forms.Padding]::new(10,6,7,0)
$form.Controls.AddRange(@($grid,$footer,$header))

$status = @{ Day = $null; Tracker = [intptr]::Zero; Picker = [intptr]::Zero; Hidden = $false
             DateNote = $script:ocrWarning; CalendarNote = ''; DatePending = $null; Exiting = $false; AboveTracker = $false }
$editors = [ordered]@{
    'Visual Studio' = @{ Cache = @{}; Folder = Join-Path $env:LOCALAPPDATA 'TimeTrackCompanion\VisualStudioHistory' }
    'VS Code' = @{ Cache = @{}; Folder = Join-Path $env:LOCALAPPDATA 'TimeTrackCompanion\VSCodeHistory' }
    'SSMS' = @{ Cache = @{}; Folder = Join-Path $env:LOCALAPPDATA 'TimeTrackCompanion\SsmsHistory' }
}
$lastHistoryCleanup = $null
$historyWarning = ''
$calendarRows = @()
$imports = @{}
$repoTrack = @{ History = @{}; Worker = $null; Handle = $null; Pending = $false; ViewDay = $null; LastAttempt = [datetime]::MinValue; Note = '' }
$azure = @{ Session = $null; Repo = $null; Worker = $null; Handle = $null; Cancel = $null
            Day = $null; Rows = @(); Note = 'Azure Repos: not connected.'; Pending = $false }
$notesFolder = Join-Path $env:LOCALAPPDATA 'TimeTrackCompanion\Notes'

function Get-NotesPath([datetime]$Day) {
    Join-Path $notesFolder ($Day.ToString('yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture) + '.txt')
}

function Show-Suggestions {
    $grid.Rows.Clear()
    $fileDay = if ($null -ne $status.Day) { $status.Day } else { $date.Value.Date }
    $views = [Collections.Generic.List[object]]::new()
    $observed = $repoTrack.History[(Get-ObservationKey $fileDay)]
    if ($null -ne $status.Day -and $azure.Day -eq $status.Day -and $azure.Rows.Count) {
        foreach ($row in $azure.Rows) {
            [void]$grid.Rows.Add('You worked on',$row.At.ToString('t'),("Azure Repos: $($row.Repository), commit $($row.Hash)"))
        }
    }
    $quickNote.Enabled = $null -ne $status.Day -and $status.Day -ge (Get-OldestObservationDay ([datetime]::Today)) -and $status.Day -le [datetime]::Today
    $noteWarning = ''
    $importNotes = foreach ($source in @('Git', 'Azure Boards', 'TimeTrack')) {
        if (!$imports.ContainsKey($source)) { "${source}: not imported."; continue }
        if ($null -eq $status.Day) { "${source}: file loaded; select a date."; continue }
        $rows = @(Get-ImportedActivity $imports[$source] $status.Day)
        foreach ($row in $rows) {
            [void]$grid.Rows.Add('You worked on',$row.When,("$source (import): $($row.Activity)"))
        }
        "${source}: $($rows.Count) imported row(s) for this date."
    }
    if ($null -ne $status.Day) {
        foreach ($row in $script:calendarRows) {
            [void]$grid.Rows.Add($row.Type,$row.When,$row.Activity)
        }
        $dayKey = Get-ObservationKey $status.Day
        try {
            $path = Get-NotesPath $status.Day
            if ($quickNote.Enabled -and (Test-Path -LiteralPath $path)) {
                foreach ($line in [IO.File]::ReadAllLines($path)) {
                    if ($line.Trim()) {
                        [void]$grid.Rows.Add('Quick Notes','',$line.Trim())
                    }
                }
            }
        } catch { $noteWarning = 'Could not load notes: ' + $_.Exception.Message }
        foreach ($name in $editors.Keys) {
            $editor = $editors[$name]
            if (!$editor.Cache.ContainsKey($dayKey) -and $status.Day -ge (Get-OldestObservationDay ([datetime]::Today)) -and $status.Day -le [datetime]::Today) {
                try { $editor.Cache[$dayKey] = Read-ObservationDay $editor.Folder $status.Day }
                catch { $noteWarning += " Could not load saved $name history."; continue }
            }
            if ($editor.Cache.ContainsKey($dayKey)) {
                foreach ($entry in $editor.Cache[$dayKey].Rows) {
                    $views.Add([pscustomobject]@{ At=$entry.At; Activity=$entry.Activity; Source=$name })
                }
            }
        }
    }
    foreach ($session in (Get-DailyPageSessions $observed.Values $views)) {
        $pageNames = Get-DailyPageSummary $session.Files $session.Views.Values
        if ($pageNames) {
            if ($session.Project) { $pageNames = "$($session.Project): $pageNames" }
            [void]$grid.Rows.Add('You worked on',$session.At.ToString('t'),$pageNames)
        }
    }
    foreach ($visit in (Get-ProjectOnlyVisits $views $observed.Values)) {
        [void]$grid.Rows.Add('You worked on',$visit.At.ToString('t'),$visit.Project)
    }
    $azureNote = if ($azure.Session.Account -and $null -eq $status.Day -and $null -ne $azure.Day) { 'Azure Repos: signed in; select a date.' } else { $azure.Note }
    $importTip.SetToolTip($import, ($importNotes -join [Environment]::NewLine))
    $footer.Text = (@($status.DateNote, $status.CalendarNote, $noteWarning, $script:historyWarning, $repoTrack.Note, $(if ($azure.Session) { $azureNote })) |
        Where-Object { $_ }) -join [Environment]::NewLine
}

function Set-CompanionAbove([bool]$Above) {
    if ($status.AboveTracker -eq $Above) { return }
    [TimeTrackWindow]::SetAboveWithoutActivation($form.Handle,$Above)
    $status.AboveTracker = $Above
}

function Set-ActivityDate([datetime]$Day, [switch]$Force) {
    if (!$Force -and $status.Day -eq $Day.Date) { return }
    $status.Day = $Day.Date
    $date.Value = $Day.Date
    $repoTrack.Pending = $true
    if ($azure.Session) { Request-AzureDay }
    $script:calendarRows = @()
    $status.CalendarNote = ''
    try {
        $script:calendarRows = @(Get-CalendarSuggestions $Day)
        if (!$script:calendarRows.Count) { $status.CalendarNote = 'Outlook: no scheduled events found for this date.' }
    } catch { $status.CalendarNote = 'Outlook unavailable: ' + $_.Exception.Message }
    Show-Suggestions
}

$tray = [Windows.Forms.NotifyIcon]::new()
$tray.Icon = [Drawing.SystemIcons]::Information
$tray.Text = 'TimeTrack Entry Helper'
$tray.Visible = $true
$menu = [Windows.Forms.ContextMenuStrip]::new()
$show = $menu.Items.Add('Show TimeTrack Entry Helper')
$quit = $menu.Items.Add('Exit TimeTrack Entry Helper')
$tray.ContextMenuStrip = $menu
function Show-HelperFromTray {
    $status.Hidden = $false
    $status.TrayOpened = $true
    if ($form.WindowState -eq 'Minimized') { $form.WindowState = 'Normal' }
    $form.Show()
    $form.BringToFront()
    $form.Activate()
}
$show.add_Click({ Show-HelperFromTray })
$form.add_VisibleChanged({ if ($form.Visible) { $repoTrack.Pending = $true } })
$tray.add_DoubleClick({ Show-HelperFromTray })
$quit.add_Click({ $status.Exiting = $true; $form.Close(); [Windows.Forms.Application]::ExitThread() })
$form.add_FormClosing({
    param($sender,$eventArgs)
    if (!$status.Exiting -and $eventArgs.CloseReason -eq 'UserClosing') {
        $eventArgs.Cancel = $true
        $status.Hidden = $true
        $status.TrayOpened = $false
        $form.Hide()
    }
})
$azureFile = Join-Path $PSScriptRoot 'AzureRepos.ps1'
function Request-AzureDay {
    $azure.Rows = @()
    $azure.Note = if (!$azure.Session.Account) { 'Azure Repos: waiting for Microsoft sign-in...' } else { 'Azure Repos: loading selected date...' }
    if ($azure.Worker) { $azure.Pending = $true; return }
    if (!$azure.Session) { return }
    $azure.Day = $status.Day
    $azure.Pending = $false
    $azure.Cancel = [Threading.CancellationTokenSource]::new()
    $azure.Worker = [powershell]::Create()
    try {
        [void]$azure.Worker.AddScript({
            param($file,$session,$repo,$day,$root,$cancel)
            . $file
            Invoke-HelperAzureRead $session $repo $day $root $cancel
        }).AddArgument($azureFile).AddArgument($azure.Session).AddArgument($azure.Repo).AddArgument($azure.Day).AddArgument($PSScriptRoot).AddArgument($azure.Cancel)
        $azure.Handle = $azure.Worker.BeginInvoke()
    } catch {
        $azure.Worker.Dispose(); $azure.Worker = $null
        $azure.Cancel.Dispose(); $azure.Cancel = $null
        $azure.Note = 'Azure Repos: could not start the reader.'
    }
}
function Receive-AzureDay {
    if (!$azure.Worker -or !$azure.Handle.IsCompleted) { return }
    try {
        $result = @($azure.Worker.EndInvoke($azure.Handle))
        if ($azure.Session -and $result.Count -eq 1 -and $result[0].Ok) {
            $azure.Rows = @($result[0].Rows)
            $azure.Note = if ($null -eq $azure.Day) { 'Azure Repos: signed in; select a date.' } else { "Azure Repos: $($azure.Rows.Count) matching commit(s) in $($azure.Repo.Name)." }
        } elseif ($azure.Session) {
            $azure.Note = if ($result.Count -eq 1 -and $result[0].Message) { $result[0].Message } else { 'Azure Repos: reader unavailable.' }
        }
    } catch { if ($azure.Session) { $azure.Note = 'Azure Repos: reader unavailable.' } }
    finally {
        $azure.Worker.Dispose(); $azure.Worker = $null; $azure.Handle = $null
        $azure.Cancel.Dispose(); $azure.Cancel = $null
    }
    if ($azure.Session -and $azure.Pending -and $null -ne $status.Day) { Request-AzureDay }
    $azureButton.Enabled = $true
    Show-Suggestions
}
$azureButton.add_Click({
    if ($azure.Session) {
        $azure.Session = $null; $azure.Repo = $null; $azure.Rows = @(); $azure.Pending = $false
        if ($azure.Worker) { $azure.Cancel.Cancel(); $azureButton.Enabled = $false }
        $azure.Note = 'Azure Repos: not connected.'
        $azureButton.Text = 'Connect to Azure DevOps'
        Show-Suggestions
        return
    }
    try {
        if (!(Test-Path -LiteralPath $azureFile -PathType Leaf)) {
            throw 'The Azure Repos reader is missing. Place AzureRepos.ps1 beside TimeTrackCompanion.ps1. No sign-in was attempted.'
        }
        if (!(Test-Path -LiteralPath (Join-Path $PSScriptRoot 'msal\Microsoft.Identity.Client.dll') -PathType Leaf)) {
            throw 'The Microsoft sign-in library is missing. Ask IT for the approved MSAL.NET desktop files in the msal subfolder (see README.md). Signing in to the website alone does not connect the helper.'
        }
        . $azureFile
        Add-Type -AssemblyName Microsoft.VisualBasic
        $title = 'Connect to Azure DevOps'
        $tenant = [Microsoft.VisualBasic.Interaction]::InputBox('Approved Microsoft Entra tenant ID (GUID, not a password):',$title)
        if (!$tenant) { return }
        $appId = [Microsoft.VisualBasic.Interaction]::InputBox('Approved desktop application (client) ID (GUID, not a client secret):',$title)
        if (!$appId) { return }
        if ($tenant -notmatch '\A[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\z' -or $appId -notmatch '\A[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\z') { throw 'Both IDs must be GUIDs from the approved app registration.' }
        $url = [Microsoft.VisualBasic.Interaction]::InputBox('Azure Repos URL (https://dev.azure.com/organization/project/_git/repository). Sign in only in the Microsoft browser window.',$title)
        if (!$url) { return }
        $azure.Repo = Resolve-HelperRepo $url
        $azure.Session = [hashtable]::Synchronized(@{ Tenant = $tenant; AppId = $appId; Client = $null; Account = $null })
        $azureButton.Text = 'Disconnect Azure DevOps'
        Request-AzureDay
        Show-Suggestions
    } catch {
        [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.Message,'Azure Repos setup','OK','Information')
    }
})
$date.add_ValueChanged({ if (!$sync.Checked) { Set-ActivityDate $date.Value } })
$sync.add_CheckedChanged({
    $date.Enabled = !$sync.Checked
    $status.DatePending = $null
    if ($sync.Checked) {
        $status.Day = $null
        $status.CalendarNote = ''
        $status.DateNote = if ($status.Picker -eq [intptr]::Zero) {
            'Open Time Entry in TimeTrack to follow its selected date.'
        } else { 'Bring TimeTrack forward to read its selected date.' }
        Show-Suggestions
    } else {
        $status.DateNote = 'Manual date. Match the date shown in TimeTrack.'
        Set-ActivityDate $date.Value -Force
    }
})
$refresh.add_Click({
    if ($null -ne $status.Day) { Set-ActivityDate $status.Day -Force }
    elseif (!$sync.Checked) { Set-ActivityDate $date.Value -Force }
})
$quickNote.add_Click({
    if ($null -eq $status.Day) { return }
    $noteDay = $status.Day
    try {
        Add-Type -AssemblyName Microsoft.VisualBasic
        $text = [Microsoft.VisualBasic.Interaction]::InputBox(
            ('Enter a note for {0:D}:' -f $noteDay), 'Quick Note')
        if ([string]::IsNullOrWhiteSpace($text)) { return }
        if ($noteDay -lt (Get-OldestObservationDay ([datetime]::Today))) { throw 'This date is outside the 31-day note history.' }
        [void][IO.Directory]::CreateDirectory($notesFolder)
        [IO.File]::AppendAllText((Get-NotesPath $noteDay), (($text.Trim() -replace '[\r\n]+',' ') + [Environment]::NewLine))
    } catch {
        [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.Message,'Could not save note','OK','Warning')
    }
    Show-Suggestions
})
function Update-RepoTracking {
    if ($repoTrack.Worker) {
        if (!$repoTrack.Handle.IsCompleted) { return }
        try {
            $result = @($repoTrack.Worker.EndInvoke($repoTrack.Handle))
            if ($result.Count -ne 1 -or $repoTrack.Worker.HadErrors) { throw 'Scan incomplete.' }
            Merge-RepoSuggestions $repoTrack.History $result[0].Rows ([datetime]::Today) $repoTrack.ViewDay
            $repoTrack.Note = if ($result[0].Skipped) { "File changes: $($result[0].Skipped) project(s) could not be scanned." } else { '' }
        } catch { $repoTrack.Note = 'File changes unavailable. Check that source\repos exists and is readable.' }
        finally {
            $repoTrack.Worker.Dispose(); $repoTrack.Worker = $null
        }
        Show-Suggestions
    }
    $now = [datetime]::Now
    $due = Test-RepoScanDue $now $repoTrack.LastAttempt
    if (!$due -and !($form.Visible -and $repoTrack.Pending)) { return }
    if ($due) { $repoTrack.LastAttempt = $now }
    $repoTrack.Pending = $false
    $repoTrack.ViewDay = if ($null -ne $status.Day) { $status.Day } else { $date.Value.Date }
    $repoTrack.Note = "File changes: checking $($repoTrack.ViewDay.ToShortDateString())..."
    Show-Suggestions
    $repoTrack.Worker = [powershell]::Create()
    try {
        $defs = foreach ($name in 'Get-LocalScanRoot','Get-ObservationKey','Read-FolderSnapshot','Get-PageTopic','Read-RepoSuggestions') {
            "function $name { $((Get-Item function:$name).Definition) }"
        }
        [void]$repoTrack.Worker.AddScript(("param(`$path,`$day,`$viewDay)`n`$ErrorActionPreference='Stop'`n" + ($defs -join "`n") + "`nRead-RepoSuggestions `$path `$day `$viewDay")).AddArgument((Join-Path $env:USERPROFILE 'source\repos')).AddArgument($now.Date).AddArgument($repoTrack.ViewDay)
        $repoTrack.Handle = $repoTrack.Worker.BeginInvoke()
    } catch {
        $repoTrack.Worker.Dispose(); $repoTrack.Worker = $null
        $repoTrack.Note = 'File changes: scan could not start.'
        Show-Suggestions
    }
}
$import.add_Click({
    $dialog = [Windows.Forms.OpenFileDialog]::new()
    try {
        $dialog.Title = 'Select a local activity metadata file'
        $dialog.Filter = 'Activity metadata (*.tsv)|*.tsv'
        $dialog.CheckFileExists = $true
        $dialog.DereferenceLinks = $false
        $dialog.RestoreDirectory = $true
        if ($dialog.ShowDialog($form) -ne 'OK') { return }
        try { $snapshot = Read-ActivityImport $dialog.FileName }
        catch {
            [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, 'Import failed', 'OK', 'Warning')
            return
        }
        $imports[$snapshot.Source] = $snapshot
        Show-Suggestions
    } finally { $dialog.Dispose() }
})

function Update-EditorActivity([intptr]$foreground) {
    [uint32]$ownerId = 0
    if ($foreground -eq [intptr]::Zero -or ![TimeTrackWindow]::GetWindowThreadProcessId($foreground,[ref]$ownerId)) { return }
    try { $process = [Diagnostics.Process]::GetProcessById($ownerId) }
    catch [ArgumentException] { return } # Window owner exited between calls.
    try {
        switch ($process.ProcessName) {
            'devenv' {
                if ($process.MainWindowHandle -ne $foreground -or $process.MainWindowTitle -notmatch '^(.+?)\s+-\s+Microsoft Visual Studio(?:\s+\(Administrator\))?$') { return }
                $name = 'Visual Studio'
                $activity = $Matches[1].Trim()
            }
            'ssms' {
                if ($process.MainWindowHandle -ne $foreground) { return }
                $name = 'SSMS'
                $activity = ConvertFrom-SsmsWindowTitle ([TimeTrackWindow]::Title($foreground))
            }
            { $_ -in @('Code','Code - Insiders') } {
                $name = 'VS Code'
                $activity = ConvertFrom-CodeWindowTitle ([TimeTrackWindow]::Title($foreground))
            }
            default { return }
        }
    } finally { $process.Dispose() }
    if (!$activity) { return }
    $editor = $editors[$name]
    $now = Get-Date
    $key = Get-ObservationKey $now
    if (!$editor.Cache.ContainsKey($key)) { $editor.Cache[$key] = Read-ObservationDay $editor.Folder $now }
    if (Add-ObservationToDay $editor.Cache[$key] $now $activity) {
        try { Save-Observation $editor.Folder $now $activity }
        catch { $script:historyWarning = "Some $name observations could not be saved and will be lost on exit." }
        if ($status.Day -eq $now.Date -or $script:historyWarning) { Show-Suggestions }
    }
}

Show-Suggestions
$timer = [Windows.Forms.Timer]::new()
$timer.Interval = 750
$timer.add_Tick({
    try {
        Receive-AzureDay
        Update-RepoTracking
        if ($script:lastHistoryCleanup -ne [datetime]::Today) {
            foreach ($editor in $editors.Values) { Remove-ExpiredObservations $editor.Folder ([datetime]::Today) $editor.Cache }
            Remove-ExpiredDayFiles $notesFolder ([datetime]::Today) '.txt'
            $script:lastHistoryCleanup = [datetime]::Today
            Show-Suggestions
        }
        $foreground = [TimeTrackWindow]::GetForegroundWindow()
        Update-EditorActivity $foreground
        $tracker = @(
            foreach ($process in Get-Process -Name time_track -ErrorAction SilentlyContinue) {
                try { $handle = $process.MainWindowHandle; if ($handle -ne [intptr]::Zero -and $process.MainWindowTitle -like 'Time Tracking System*') { $handle } }
                finally { $process.Dispose() }
            }
        )
        if ($tracker.Count -ne 1) {
            if ($status.Tracker -ne [intptr]::Zero) {
                if (!$status.TrayOpened) { $form.Hide() }
                $status.Tracker = [intptr]::Zero; $status.Picker = [intptr]::Zero
            }
            Set-CompanionAbove $false
            return
        }
        $handle = $tracker[0]
        $picker = [TimeTrackWindow]::ActiveDatePicker($handle)
        if ($handle -ne $status.Tracker -or $picker -ne $status.Picker) {
            $status.Hidden = $false
            $status.DatePending = $null
            $status.Tracker = $handle
            $status.Picker = $picker
            if ($sync.Checked) {
                $status.Day = $null
                $status.CalendarNote = ''
                $status.DateNote = 'Bring TimeTrack forward to read its selected date.'
                Show-Suggestions
            }
        }
        if ([TimeTrackWindow]::IsIconic($handle)) {
            if ($form.Visible -and !$status.TrayOpened) { $form.Hide() }
            Set-CompanionAbove $false
            return
        }
        $trackerIsForeground = $foreground -eq $handle
        if ($trackerIsForeground) { $status.TrayOpened = $false }
        if ($trackerIsForeground -and !$status.Hidden) {
            if (!$form.Visible) {
                if (!$sync.Checked -and $null -eq $status.Day) { Set-ActivityDate $date.Value }
                $form.Show()
            }
        }
        $companionIsForeground = $form.IsHandleCreated -and $foreground -eq $form.Handle
        Set-CompanionAbove ($form.Visible -and !$status.Hidden -and ($trackerIsForeground -or $companionIsForeground))
        if ($sync.Checked -and $picker -ne [intptr]::Zero) {
            $selected = $null
            try { $selected = Read-TrackerDate $picker $handle }
            catch { $selected = $null }
            if ($null -eq $selected) {
                $note = 'Tracker date unreadable. Showing the last synced date, if any.'
            } elseif ($selected -ne $status.DatePending -and $selected -ne $status.Day) {
                $note = 'Reading the new TimeTrack date...'
            } else {
                $note = 'Following the date selected in TimeTrack.'
            }
            $noteChanged = $status.DateNote -ne $note
            $status.DateNote = $note
            if ($null -ne $selected -and $selected -eq $status.DatePending -and $selected -ne $status.Day) {
                Set-ActivityDate $selected
            } elseif ($noteChanged) {
                Show-Suggestions
            }
            $status.DatePending = $selected
        }
    } catch { $footer.Text = 'TimeTrack Entry Helper update failed: ' + $_.Exception.Message }
})

$timer.Start()
try { [Windows.Forms.Application]::Run() }
finally {
    $timer.Dispose()
    $importTip.Dispose()
    if ($repoTrack.Worker) { $repoTrack.Worker.Stop(); $repoTrack.Worker.Dispose() }
    if ($azure.Worker) { $azure.Cancel.Cancel(); $azure.Worker.Stop(); $azure.Worker.Dispose(); $azure.Cancel.Dispose() }
    $tray.Visible = $false
    $tray.Dispose()
    $menu.Dispose()
    $form.Dispose()
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
