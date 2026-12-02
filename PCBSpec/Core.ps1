# PCB Spec module - core logic
# Description: Configuration, sheet context, versions, decisions, XML log, update
#              reminders, card status, backups and file locks. No UI, no Excel.
# Version: 2.1.0
# History:
##########################################################
#
# 2026-11-30 v1.1.0 / v1.2.0
# - Logic introduced in ZPCBSpec_Common.ps1 (H1-H6, M1-M10, UI-4, UI-8, UI-9).
#
# 2026-11-30 v2.0.0
# - [RS-1] Moved here from ZPCBSpec_Common.ps1 and renamed to Verb-PcbNoun.
# - [RS-2] The sheet context (New-PcbSheetContext) replaces the v1.0.0 $PCBSpecData
#   object with readable property names (ProjectFile, TemplateFile, LogFile ...).
# - [RS-3] Status objects are built by one constructor (New-PcbSheetStatus), so every
#   property exists under StrictMode.
# - [CO-1][CO-2] Carry-over keys and matching (Set-PcbFieldKey, Compare-PcbInputField),
#   result model, summary and the HTML report (ConvertTo-PcbReportHtml). docs\CARRY-OVER.md.
# - [CO-1] Config: InputSheet / InputArea replace the fixed copy ranges; Get-PcbExcludedRow removed.
#
# 2026-12-02 v2.1.0
# - [GH-4] Example design name in the help is the demo design, not a real project number.
#
##########################################################

#region Configuration -----------------------------------------------------------------

function Get-PcbConfig {
    <#
    .SYNOPSIS
    Returns the tool configuration: paths, version cells, carry-over settings, cards.
    .DESCRIPTION
    [M1][L4] The single place for every path and cell address. Environment overrides
    (used by tests and the demo design):
      ZPCBSPEC_ROOT   template (Userware) folder, default C:\CAx\App\Userware\ZPCBSpec\
      ZPCBSPEC_ICONS  icon folder, default PCBSpec\ui\icons\ (bundled)
    .OUTPUTS
    PSCustomObject
    .EXAMPLE
    (Get-PcbConfig).Templates['TD4PCB.xlsx'].Name    # TD4PCB
    #>
    [CmdletBinding()]
    param()

    $root = if ($env:ZPCBSPEC_ROOT) { $env:ZPCBSPEC_ROOT } else { 'C:\CAx\App\Userware\ZPCBSpec\' }
    $icons = if ($env:ZPCBSPEC_ICONS) { $env:ZPCBSPEC_ICONS } else { Join-Path $script:ModuleRoot 'ui\icons\' }

    [PSCustomObject]@{
        RootDir       = $root.TrimEnd('\') + '\'
        IconDir       = $icons.TrimEnd('\') + '\'
        UiDir         = Join-Path $script:ModuleRoot 'ui\'
        ThemePath     = Join-Path $script:ModuleRoot 'ui\Theme.xaml'
        ProjectSubDir = 'job\SV\App\PCBSpec\'
        LogFileName   = 'ZPCBSpec_TD4PCB.xml'
        # Card = suffix of the main window controls (cardPcb, pillPcb ...), Icon = file in
        # IconDir, Name = short display name used in titles.
        Templates     = @{
            'TD4PCB.xlsx'          = [PSCustomObject]@{
                Name = 'TD4PCB'; Card = 'Pcb'; Icon = 'pcb.png'
                VersionSheet = 'Hilfen'; VersionRow = 1; VersionCol = 2
                CarryOver = $true; CarryOverMinYear = 2019
                # [CO-1] input form carried over by label / item code (no fixed ranges any more)
                InputSheet = 'INPUT_Mask'; InputArea = 'A1:S200'
            }
            'TD4PCB-Overmold.xlsx' = [PSCustomObject]@{
                Name = 'TD4PCB-Overmold'; Card = 'Overmold'; Icon = 'overmold.png'
                VersionSheet = 'Hilfen'; VersionRow = 1; VersionCol = 2
                CarryOver = $false; CarryOverMinYear = $null; InputSheet = $null; InputArea = $null
            }
            'TD4FPC.xlsx'          = [PSCustomObject]@{
                Name = 'TD4FPC'; Card = 'Flex'; Icon = 'flex.png'
                VersionSheet = 'Datenblatt'; VersionRow = 66; VersionCol = 17
                CarryOver = $false; CarryOverMinYear = $null; InputSheet = $null; InputArea = $null
            }
        }
    }
}

function New-PcbSheetContext {
    <#
    .SYNOPSIS
    Everything the tool needs to know about one data sheet of one design.
    .DESCRIPTION
    [RS-2] Replaces the v1.0.0 $PCBSpecData object. Versions are filled in later
    (they need Excel): ProjectVersion / TemplateVersion start as $null.
    .PARAMETER Project
    Design folder, e.g. C:\CAx\Prj\Zuken\DEMO_PCB_CTRL_V01.
    .PARAMETER DataSheet
    Template file name, e.g. TD4PCB.xlsx.
    .EXAMPLE
    $sheet = New-PcbSheetContext -Project $prj -DataSheet 'TD4PCB.xlsx'
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Project,
        [Parameter(Mandatory)][string]$DataSheet,
        $Config = (Get-PcbConfig)
    )
    $workDir = $Project.TrimEnd('\') + '\' + $Config.ProjectSubDir
    [PSCustomObject]@{
        DataSheet       = $DataSheet
        Name            = $Config.Templates[$DataSheet].Name
        Info            = $Config.Templates[$DataSheet]
        Project         = $Project
        ProjectName     = Split-Path $Project -Leaf
        WorkDir         = $workDir
        ProjectFile     = $workDir + $DataSheet
        TemplateFile    = $Config.RootDir + $DataSheet
        LogFile         = $workDir + $Config.LogFileName
        ProjectVersion  = $null
        TemplateVersion = $null
    }
}

#endregion

#region Versions ----------------------------------------------------------------------

function ConvertTo-PcbVersion {
    <#
    .SYNOPSIS
    Parses a template version string into comparable parts.
    .DESCRIPTION
    Supports every format seen in the templates: '2024/01a' (TD4PCB), '2025_ver01'
    (Overmold), 'V1.4' (TD4FPC) and plain numbers. Returns $null without digits.
    .OUTPUTS
    PSCustomObject Text, Numbers (int[]), Suffix, YearBased
    .EXAMPLE
    ConvertTo-PcbVersion '2024/01a'    # Numbers 2024,1  Suffix 'a'  YearBased True
    #>
    [CmdletBinding()]
    param([AllowNull()]$Version)
    if ($null -eq $Version) { return $null }
    $text = ([string]$Version).Trim()
    $numbers = @([regex]::Matches($text, '\d+') | ForEach-Object { [int]$_.Value })
    if ($numbers.Count -eq 0) { return $null }
    $suffix = ''
    $match = [regex]::Match($text, '\d+([A-Za-z]+)\s*$')
    if ($match.Success) { $suffix = $match.Groups[1].Value.ToLowerInvariant() }
    [PSCustomObject]@{
        Text      = $text
        Numbers   = $numbers
        Suffix    = $suffix
        YearBased = ($numbers[0] -ge 1900 -and $numbers[0] -le 2100)
    }
}

function Compare-PcbVersion {
    <#
    .SYNOPSIS
    Compares two template versions: 1 = A newer, -1 = A older, 0 = equal, $null = can't order.
    .DESCRIPTION
    [M3] v1.0.0 only tested for inequality, so a project NEWER than the template was
    also offered an "update". Different schemes ('2024/01a' vs 'V1.4') can't be ordered.
    .EXAMPLE
    Compare-PcbVersion '2024/01a' '2019/10a'    # 1
    #>
    [CmdletBinding()]
    param([AllowNull()]$A, [AllowNull()]$B)
    $va = ConvertTo-PcbVersion $A
    $vb = ConvertTo-PcbVersion $B
    if (-not $va -or -not $vb) { return $null }
    if ($va.YearBased -ne $vb.YearBased) { return $null }
    $count = [Math]::Max($va.Numbers.Count, $vb.Numbers.Count)
    for ($i = 0; $i -lt $count; $i++) {
        $x = if ($i -lt $va.Numbers.Count) { $va.Numbers[$i] } else { 0 }
        $y = if ($i -lt $vb.Numbers.Count) { $vb.Numbers[$i] } else { 0 }
        if ($x -ne $y) { return [Math]::Sign($x - $y) }
    }
    return [Math]::Sign([string]::CompareOrdinal($va.Suffix, $vb.Suffix))
}

function Get-PcbVersionYear {
    <#
    .SYNOPSIS
    Year of a year-based version ('2024/01a' -> 2024), otherwise $null.
    .DESCRIPTION
    [M2] Replaces Substring(0,4) + [int], which threw for 'V1.4', numbers and empty values.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Version)
    $parsed = ConvertTo-PcbVersion $Version
    if ($parsed -and $parsed.YearBased) { return $parsed.Numbers[0] }
    return $null
}

function Test-PcbCarryOverAvailable {
    <#
    .SYNOPSIS
    True when "Update and carry over my data" may be offered for this data sheet.
    .DESCRIPTION
    Only for templates with CarryOver = $true (TD4PCB) and a project version whose year
    is at least CarryOverMinYear (2019). Unknown year: not offered.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Info, [AllowNull()]$ProjectVersion)
    if (-not $Info -or -not $Info.CarryOver) { return $false }
    $year = Get-PcbVersionYear $ProjectVersion
    return ($null -ne $year -and $year -ge $Info.CarryOverMinYear)
}

#endregion

#region Decision ----------------------------------------------------------------------

function Get-PcbAction {
    <#
    .SYNOPSIS
    Decides what happens when the user opens a data sheet (pure function).
    .DESCRIPTION
      TemplateMissing : project file and template both missing
      CopyMissing     : not in the project -> offer to add the template
      OpenExisting    : reminders off / skipped, versions equal, project newer, or
                        template version unreadable
      OfferUpdate     : template newer (or different and not orderable)
    .EXAMPLE
    Get-PcbAction -ProjectFileExists $true -ProjectVersion '2023/01a' -TemplateVersion '2024/01a'
    #>
    [CmdletBinding()]
    param(
        [bool]$ProjectFileExists,
        [bool]$TemplateExists = $true,
        [AllowNull()]$ProjectVersion,
        [AllowNull()]$TemplateVersion,
        [bool]$SkipActive = $false
    )
    if (-not $ProjectFileExists) {
        if (-not $TemplateExists) { return 'TemplateMissing' }
        return 'CopyMissing'
    }
    if ($SkipActive) { return 'OpenExisting' }
    if ([string]::IsNullOrWhiteSpace([string]$TemplateVersion)) { return 'OpenExisting' }
    $cmp = Compare-PcbVersion $TemplateVersion $ProjectVersion
    if ($null -eq $cmp) {
        if ([string]$TemplateVersion -ne [string]$ProjectVersion) { return 'OfferUpdate' }
        return 'OpenExisting'
    }
    if ($cmp -gt 0) { return 'OfferUpdate' }
    return 'OpenExisting'
}

#endregion

#region XML log and update reminders ---------------------------------------------------
# Format (unchanged since v1.0.0, VersionCheck added in 1.2.0):
#   <Project><Project Name="P1" VersionCheck="On|Off">
#     <Document ID="TD4PCB.xlsx" SkipVersionValidation="False" SkippedVersion="2024/01a" LoggedDateTime="..."/>
#   </Project></Project>

function Read-PcbXml {
    <#
    .SYNOPSIS
    Loads an XML file, or returns $null when it does not exist.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    $xml = New-Object System.Xml.XmlDocument
    $xml.Load($Path)
    return , $xml
}

function New-PcbLogFile {
    <#
    .SYNOPSIS
    Creates an empty log (<Project><Project Name=.../></Project>) and its folder.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$ProjectName)
    $dir = Split-Path $Path -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $doc = New-Object System.Xml.XmlDocument
    [void]$doc.AppendChild($doc.CreateXmlDeclaration('1.0', 'UTF-8', $null))
    $root = $doc.CreateElement('Project')
    [void]$doc.AppendChild($root)
    $prj = $doc.CreateElement('Project')
    $prj.SetAttribute('Name', $ProjectName)
    [void]$root.AppendChild($prj)
    $doc.Save($Path)
}

function Get-PcbLog {
    <#
    .SYNOPSIS
    Loads the design's XML log, creating the file and the <Document> node if needed.
    .DESCRIPTION
    [L3] No stray pipeline output. The format is unchanged since v1.0.0.
    .OUTPUTS
    [xml]
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ProjectName,
        [Parameter(Mandatory)][string]$DocumentId,
        [AllowNull()][string]$TemplateVersion,
        [string]$DateTime = (Get-Date -Format 'yyyy/MM/dd HH:mm K')
    )
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { New-PcbLogFile -Path $Path -ProjectName $ProjectName }
    $xml = Read-PcbXml -Path $Path
    if (-not (Get-PcbLogDocument -Xml $xml -DocumentId $DocumentId)) {
        $node = $xml.CreateElement('Document')
        $node.SetAttribute('ID', $DocumentId)
        $node.SetAttribute('SkipVersionValidation', 'False')
        $node.SetAttribute('SkippedVersion', [string]$TemplateVersion)
        $node.SetAttribute('LoggedDateTime', $DateTime)
        [void]$xml.SelectSingleNode('/Project/Project').AppendChild($node)
        $xml.Save($Path)
    }
    return , $xml
}

function Get-PcbLogDocument {
    <#
    .SYNOPSIS
    The <Document> node of a data sheet, or $null.
    #>
    [CmdletBinding()]
    param([AllowNull()][xml]$Xml, [Parameter(Mandatory)][string]$DocumentId)
    if (-not $Xml) { return $null }
    foreach ($node in $Xml.SelectNodes('//Document')) {
        if ($node.GetAttribute('ID') -eq $DocumentId) { return $node }
    }
    return $null
}

function Test-PcbSkip {
    <#
    .SYNOPSIS
    True when "Don't remind me" was chosen for THIS template version.
    .DESCRIPTION
    [H2] The skip applies only while the template version equals SkippedVersion; a
    newer template asks again.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Node, [AllowNull()][string]$TemplateVersion)
    if (-not $Node) { return $false }
    if ($Node.GetAttribute('SkipVersionValidation') -ne 'True') { return $false }
    return ($Node.GetAttribute('SkippedVersion') -eq [string]$TemplateVersion)
}

function Set-PcbSkip {
    <#
    .SYNOPSIS
    Records "Don't remind me" for one data sheet and template version.
    .DESCRIPTION
    [H2] Stores the skipped version and the date. [M5] Re-reads the log before saving.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$DocumentId,
        [AllowNull()][string]$Version,
        [string]$DateTime = (Get-Date -Format 'yyyy/MM/dd HH:mm K')
    )
    $xml = Read-PcbXml -Path $Path
    $node = Get-PcbLogDocument -Xml $xml -DocumentId $DocumentId
    if (-not $node) { throw "Document '$DocumentId' not found in $Path" }
    $node.SetAttribute('SkipVersionValidation', 'True')
    $node.SetAttribute('SkippedVersion', [string]$Version)
    $node.SetAttribute('LoggedDateTime', $DateTime)
    $xml.Save($Path)
}

function Reset-PcbSkip {
    <#
    .SYNOPSIS
    Clears every per-sheet "Don't remind me". Returns the number of entries changed.
    .DESCRIPTION
    [M5] Re-reads the file first, so entries added in the meantime are kept.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $xml = Read-PcbXml -Path $Path
    if (-not $xml) { return 0 }
    $count = 0
    foreach ($node in $xml.SelectNodes("//Document[@SkipVersionValidation='True']")) {
        $node.SetAttribute('SkipVersionValidation', 'False')
        $count++
    }
    if ($count) { $xml.Save($Path) }
    return $count
}

function Get-PcbSkipCount {
    <#
    .SYNOPSIS
    Number of data sheets with an active "Don't remind me".
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $xml = Read-PcbXml -Path $Path
    if (-not $xml) { return 0 }
    return @($xml.SelectNodes("//Document[@SkipVersionValidation='True']")).Count
}

function Get-PcbVersionCheck {
    <#
    .SYNOPSIS
    True when update reminders are On for the design.
    .DESCRIPTION
    [UI-9] Stored as VersionCheck="On|Off" on <Project>. A missing log or attribute = On.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $xml = Read-PcbXml -Path $Path
    if (-not $xml) { return $true }
    $prj = $xml.SelectSingleNode('/Project/Project')
    return -not ($prj -and $prj.GetAttribute('VersionCheck') -eq 'Off')
}

function Set-PcbVersionCheck {
    <#
    .SYNOPSIS
    Switches update reminders On or Off for the whole design.
    .DESCRIPTION
    [UI-9] Off: no data sheet is checked until switched On. On: also clears every
    per-sheet "Don't remind me" (like the original "Reset version check settings").
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ProjectName,
        [Parameter(Mandatory)][bool]$On
    )
    if (-not (Test-Path -LiteralPath $Path)) { New-PcbLogFile -Path $Path -ProjectName $ProjectName }
    $xml = Read-PcbXml -Path $Path
    $value = if ($On) { 'On' } else { 'Off' }
    $xml.SelectSingleNode('/Project/Project').SetAttribute('VersionCheck', $value)
    $xml.Save($Path)
    if ($On) { [void](Reset-PcbSkip -Path $Path) }
}

function Get-PcbReminderState {
    <#
    .SYNOPSIS
    'On', 'Off' (whole design) or 'Partial' (On, but some sheet has "Don't remind me").
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Get-PcbVersionCheck -Path $Path)) { return 'Off' }
    if ((Get-PcbSkipCount -Path $Path) -gt 0) { return 'Partial' }
    return 'On'
}

function Test-PcbSkipActive {
    <#
    .SYNOPSIS
    True when the version check is skipped for a data sheet (reminders Off, or skipped version).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LogFile, [Parameter(Mandatory)][string]$DataSheet, [AllowNull()][string]$TemplateVersion)
    if (-not (Get-PcbVersionCheck -Path $LogFile)) { return $true }
    $node = Get-PcbLogDocument -Xml (Read-PcbXml -Path $LogFile) -DocumentId $DataSheet
    return (Test-PcbSkip -Node $node -TemplateVersion $TemplateVersion)
}

#endregion

#region Sheet status and cards ----------------------------------------------------------

function New-PcbSheetStatus {
    <#
    .SYNOPSIS
    Constructor for the status of one data sheet (scan result), with defaults.
    .DESCRIPTION
    [RS-3] Accepts a hashtable or object with any subset of the properties; missing
    ones get their default, so every property exists under StrictMode.
    .EXAMPLE
    New-PcbSheetStatus @{ ProjectExists = $true; ProjectVersion = '2023/01a'; TemplateVersion = '2024/01a' }
    #>
    [CmdletBinding()]
    param([AllowNull()]$Values)
    $status = [ordered]@{
        DataSheet = $null; ProjectExists = $false; TemplateExists = $true
        ProjectVersion = $null; TemplateVersion = $null; SkipActive = $false
        ProjectWriteTime = $null; Error = $false
    }
    if ($Values) {
        $pairs = if ($Values -is [System.Collections.IDictionary]) { $Values.GetEnumerator() } else { $Values.PSObject.Properties }
        foreach ($pair in $pairs) { if ($status.Contains($pair.Name)) { $status[$pair.Name] = $pair.Value } }
    }
    return [PSCustomObject]$status
}

function Get-PcbCardStatus {
    <#
    .SYNOPSIS
    Text, glyph and colors of a main window status pill for one data sheet.
    .DESCRIPTION
    [UI-4] Pure function. $Status = New-PcbSheetStatus / scan result, or $null while
    the scan is running. Colors are resource keys of ui\Theme.xaml.
    .OUTPUTS
    PSCustomObject State, Text, Glyph, Foreground, Background
    #>
    [CmdletBinding()]
    param([AllowNull()]$Status)
    $arrow = [string][char]0x2192
    if ($null -eq $Status) { return New-PcbPill 'Loading' 'Checking...' 0xE895 'TextSecondaryBrush' 'NeutralBgBrush' }
    $s = New-PcbSheetStatus $Status
    if ($s.Error) { return New-PcbPill 'Error' 'Could not read the file' 0xEA39 'ErrorBrush' 'ErrorBgBrush' }

    $action = Get-PcbAction -ProjectFileExists ([bool]$s.ProjectExists) -TemplateExists ([bool]$s.TemplateExists) `
        -ProjectVersion $s.ProjectVersion -TemplateVersion $s.TemplateVersion -SkipActive ([bool]$s.SkipActive)
    switch ($action) {
        'TemplateMissing' { return New-PcbPill 'TemplateMissing' 'Template missing - contact the tool admin' 0xEA39 'ErrorBrush' 'ErrorBgBrush' }
        'CopyMissing' { return New-PcbPill 'Missing' 'Not in this project yet' 0xE710 'TextSecondaryBrush' 'NeutralBgBrush' }
        'OfferUpdate' {
            return New-PcbPill 'Outdated' "Update available  $($s.ProjectVersion) $arrow $($s.TemplateVersion)" 0xE896 'WarningBrush' 'WarningBgBrush'
        }
    }
    if ($s.SkipActive) {
        # [UI-9] "reminders off" only when there IS a newer template; a current file stays "Up to date"
        $wouldOffer = (Get-PcbAction -ProjectFileExists $true -ProjectVersion $s.ProjectVersion -TemplateVersion $s.TemplateVersion) -eq 'OfferUpdate'
        if ($wouldOffer) {
            return New-PcbPill 'ReminderOff' "Reminders off  $($s.ProjectVersion), newer $($s.TemplateVersion) available" 0xE7ED 'TextSecondaryBrush' 'NeutralBgBrush'
        }
    }
    if (-not $s.TemplateVersion) { return New-PcbPill 'Unknown' "In project  $($s.ProjectVersion)" 0xE946 'TextSecondaryBrush' 'NeutralBgBrush' }
    return New-PcbPill 'Current' "Up to date  $($s.ProjectVersion)" 0xE73E 'SuccessBrush' 'SuccessBgBrush'
}

function New-PcbPill {
    <#
    .SYNOPSIS
    Constructor for a status pill (state, text, glyph code, theme brush keys).
    #>
    [CmdletBinding()]
    param([string]$State, [string]$Text, [int]$Glyph, [string]$Foreground, [string]$Background)
    [PSCustomObject]@{ State = $State; Text = $Text; Glyph = [string][char]$Glyph; Foreground = $Foreground; Background = $Background }
}

#endregion

#region Files ----------------------------------------------------------------------------

function New-PcbBackupPath {
    <#
    .SYNOPSIS
    A backup path that does not exist yet: yyyyMMdd_HHmmss_<file> (+ _2, _3 ...).
    .DESCRIPTION
    [H4] v1.0.0 used yyyyMMdd_<file> with -Force, so a second update the same day
    overwrote the first backup.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Directory,
        [Parameter(Mandatory)][string]$FileName,
        [datetime]$Now = (Get-Date)
    )
    $dir = $Directory.TrimEnd('\') + '\'
    $base = [IO.Path]::GetFileNameWithoutExtension($FileName)
    $ext = [IO.Path]::GetExtension($FileName)
    $stamp = $Now.ToString('yyyyMMdd_HHmmss')
    $candidate = "$dir$($stamp)_$FileName"
    $i = 2
    while (Test-Path -LiteralPath $candidate) {
        $candidate = "$dir$($stamp)_$($base)_$i$ext"
        $i++
    }
    return $candidate
}

function Test-PcbFileLocked {
    <#
    .SYNOPSIS
    True if the file is open in another program (e.g. Excel).
    .DESCRIPTION
    [H1] Replaces "Stop-Process EXCEL -Force", which closed every Excel window of the user.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    try {
        $stream = [IO.File]::Open($Path, 'Open', 'ReadWrite', 'None')
        $stream.Close()
        return $false
    }
    catch [System.IO.IOException] { return $true }
}

#endregion

#region Carry-over: field keys and matching (pure) ------------------------------------------

function ConvertTo-PcbColumnName {
    <#
    .SYNOPSIS
    Excel column letters of a column number (1 -> A, 19 -> S, 28 -> AB).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Column)
    $name = ''
    while ($Column -gt 0) {
        $rest = ($Column - 1) % 26
        $name = [char](65 + $rest) + $name
        $Column = [int][Math]::Floor(($Column - $rest) / 26)
    }
    return $name
}
# [CO-1] The v1.x copy used fixed cell addresses and skipped whole rows. The carry-over
# matches every input field of the old file with the field that has the SAME MEANING in
# the new template: same row label / item code (a1, b9 ...) and same position in the row.
# Inserted or deleted rows therefore don't break the copy. See docs\CARRY-OVER.md.

function New-PcbInputField {
    <#
    .SYNOPSIS
    Constructor for one input field of a data sheet (one unlocked, non-formula cell).
    #>
    [CmdletBinding()]
    param(
        [int]$Row, [int]$Column, [string]$Address, [string]$ItemCode, [string]$Label,
        $Value, [int]$ValidationType = 0, [string]$ValidationFormula = '', [string]$ValidationFormula2 = ''
    )
    [PSCustomObject]@{
        Key = $null; RowKey = $null; Ordinal = 0; Caption = $Label
        Row = $Row; Column = $Column; Address = $Address
        ItemCode = $ItemCode; Label = $Label; Value = $Value
        ValidationType = $ValidationType; ValidationFormula = $ValidationFormula; ValidationFormula2 = $ValidationFormula2
    }
}

function ConvertTo-PcbLabelKey {
    <#
    .SYNOPSIS
    Normalizes a label or item code for matching: lower case, letters and digits only.
    .EXAMPLE
    ConvertTo-PcbLabelKey 'Cu layer thickness:'    # culayerthickness
    #>
    [CmdletBinding()]
    param([AllowNull()][string]$Text)
    if (-not $Text) { return '' }
    # [CO-1] version numbers in labels (title row: 'Version 2024/01a') change with every release
    $text = $Text.ToLowerInvariant() -replace '(19|20)\d\d\s*[/_.-]?\s*(ver)?\d*[a-z]?', ''
    return ($text -replace '[^a-z0-9]', '')
}

function Set-PcbFieldKey {
    <#
    .SYNOPSIS
    Gives every field its RowKey, Ordinal and Key (fields must be in sheet order).
    .DESCRIPTION
    [CO-1] RowKey = normalized label + item code of the row. A row without a label belongs
    to the labeled row above: '<that row>+1', '+2' ... (counting input rows, so blank
    spacer rows don't matter). Repeated RowKeys get '~2', '~3'. Ordinal = 1st, 2nd ...
    input of the row, left to right. Key = RowKey#Ordinal.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Field)
    $anchor = 'top'
    $anchorCaption = ''
    $offset = 0
    $seen = @{}
    foreach ($rowGroup in ($Field | Group-Object Row | Sort-Object { [int]$_.Name })) {
        $first = $rowGroup.Group[0]
        $label = ConvertTo-PcbLabelKey $first.Label
        $code = ConvertTo-PcbLabelKey $first.ItemCode
        if ($label -or $code) {
            $rowKey = "$label|$code"
            $anchor = $rowKey
            $anchorCaption = if ($first.Caption) { $first.Caption } else { $first.Label }
            $offset = 0
        }
        else {
            $offset++
            $rowKey = "$anchor+$offset"
        }
        # caption shown to the user: own caption (may be formula text) or the labeled row above
        $caption = if ($first.Caption) { $first.Caption } elseif ($anchorCaption) { "$anchorCaption (continued)" } else { '' }
        if ($first.Caption) { $anchorCaption = $first.Caption }      # closest row above that has a caption
        if ($seen.ContainsKey($rowKey)) { $seen[$rowKey]++; $rowKey = "$rowKey~$($seen[$rowKey])" } else { $seen[$rowKey] = 1 }
        $ordinal = 0
        foreach ($item in ($rowGroup.Group | Sort-Object Column)) {
            $ordinal++
            $item.RowKey = $rowKey
            $item.Ordinal = $ordinal
            $item.Key = "$rowKey#$ordinal"
            $item.Caption = $caption
        }
    }
}

function New-PcbFieldResult {
    <#
    .SYNOPSIS
    Constructor for the carry-over result of one field (one line of the report).
    .DESCRIPTION
    Status: Copy (planned) / Copied, Unchanged, Empty, NeedsReview, Removed, NewField.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Status, $Old, $New,
        $OldValue, $NewValue, [string]$Reason = '', [string[]]$Options = @()
    )
    $source = if ($Old) { $Old } else { $New }
    [PSCustomObject]@{
        Status     = $Status
        Key        = $source.Key
        ItemCode   = $source.ItemCode
        Label      = $source.Label
        Caption    = if ($source.Caption) { $source.Caption } elseif ($source.Label) { $source.Label } else { '(no label)' }
        Section    = Get-PcbFieldSection -ItemCode $source.ItemCode
        OldAddress = if ($Old) { $Old.Address } else { '' }
        NewAddress = if ($New) { $New.Address } else { '' }
        Row        = if ($New) { $New.Row } else { $Old.Row }
        OldValue   = $OldValue
        NewValue   = $NewValue
        Reason     = $Reason
        Options    = $Options
    }
}

function Get-PcbFieldSection {
    <#
    .SYNOPSIS
    Section of the TD4PCB input mask from an item code: a1 -> 'a', 'b1/c8' -> 'b', '' -> ''.
    #>
    [CmdletBinding()]
    param([AllowNull()][string]$ItemCode)
    if ($ItemCode -match '^\s*([a-zA-Z])\d') { return $Matches[1].ToLowerInvariant() }
    return ''
}

function ConvertTo-PcbText {
    <#
    .SYNOPSIS
    A cell value as trimmed text; $null becomes ''.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return '' }
    return "$Value".Trim()
}

function Test-PcbValueEmpty {
    <#
    .SYNOPSIS
    True for $null, '' and whitespace-only strings.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Value)
    return ($null -eq $Value -or ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value)))
}

function Test-PcbValueEqual {
    <#
    .SYNOPSIS
    Compares two cell values (numbers numerically, text case-sensitive, trimmed).
    #>
    [CmdletBinding()]
    param([AllowNull()]$A, [AllowNull()]$B)
    if ((Test-PcbValueEmpty $A) -and (Test-PcbValueEmpty $B)) { return $true }
    if ((Test-PcbValueEmpty $A) -or (Test-PcbValueEmpty $B)) { return $false }
    if ($A -is [bool] -or $B -is [bool]) { return ($A -is [bool] -and $B -is [bool] -and $A -eq $B) }
    if (($A -is [double] -or $A -is [int]) -and ($B -is [double] -or $B -is [int])) { return ([double]$A -eq [double]$B) }
    return ([string]$A).Trim() -ceq ([string]$B).Trim()
}

function Compare-PcbInputField {
    <#
    .SYNOPSIS
    Plans the carry-over: matches old fields to new fields (pure function).
    .DESCRIPTION
    [CO-2] Match order for each old field: 1) same Key; 2) same item code + ordinal;
    3) same label + ordinal (the item code was renumbered). Only unambiguous matches.
      Empty      old value empty                     -> nothing to do (not reported)
      Unchanged  same value as the new template      -> nothing to do
      Copy       value will be written               -> becomes Copied or NeedsReview
      Removed    no matching field in the new version
    New fields that no old field matched are returned as NewField.
    .OUTPUTS
    New-PcbFieldResult objects, in new-sheet row order (Removed last).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$OldField,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$NewField
    )
    $byKey = @{}
    foreach ($field in $NewField) { $byKey[$field.Key] = $field }
    $byCode = $NewField | Where-Object { $_.ItemCode } | Group-Object { "$(ConvertTo-PcbLabelKey $_.ItemCode)#$($_.Ordinal)" } -AsHashTable -AsString
    $byLabel = $NewField | Where-Object { $_.Label } | Group-Object { "$(ConvertTo-PcbLabelKey $_.Label)#$($_.Ordinal)" } -AsHashTable -AsString
    if (-not $byCode) { $byCode = @{} }
    if (-not $byLabel) { $byLabel = @{} }

    $used = @{}
    $results = New-Object System.Collections.ArrayList
    foreach ($old in $OldField) {
        $new = $null
        if ($byKey.ContainsKey($old.Key) -and -not $used.ContainsKey($old.Key)) { $new = $byKey[$old.Key] }
        if (-not $new -and $old.ItemCode) {
            $candidates = @($byCode["$(ConvertTo-PcbLabelKey $old.ItemCode)#$($old.Ordinal)"] | Where-Object { $_ -and -not $used.ContainsKey($_.Key) })
            if ($candidates.Count -eq 1) { $new = $candidates[0] }
        }
        if (-not $new -and $old.Label) {
            $candidates = @($byLabel["$(ConvertTo-PcbLabelKey $old.Label)#$($old.Ordinal)"] | Where-Object { $_ -and -not $used.ContainsKey($_.Key) })
            if ($candidates.Count -eq 1) { $new = $candidates[0] }
        }

        if (-not $new) {
            if (-not (Test-PcbValueEmpty $old.Value)) {
                [void]$results.Add((New-PcbFieldResult -Status 'Removed' -Old $old -OldValue $old.Value -Reason 'This field no longer exists in the new version. Copy the value by hand if it is still needed.'))
            }
            continue
        }
        $used[$new.Key] = $true
        $status = if (Test-PcbValueEmpty $old.Value) { 'Empty' } elseif (Test-PcbValueEqual $old.Value $new.Value) { 'Unchanged' } else { 'Copy' }
        [void]$results.Add((New-PcbFieldResult -Status $status -Old $old -New $new -OldValue $old.Value -NewValue $new.Value))
    }
    foreach ($new in $NewField) {
        if ($used.ContainsKey($new.Key)) { continue }
        [void]$results.Add((New-PcbFieldResult -Status 'NewField' -New $new -NewValue $new.Value -Reason 'New in this version. Please fill it in.'))
    }
    # report order: sheet order of the new file, removed fields last
    return @($results | Sort-Object @{ Expression = { if ($_.Status -eq 'Removed') { 1 } else { 0 } } }, Row)
}

function Get-PcbCarryOverSummary {
    <#
    .SYNOPSIS
    Counts of a carry-over result list: Copied, NeedsReview, NewField, Removed, Unchanged.
    .DESCRIPTION
    Before writing (a plan) 'Copy' counts as Copied and 'Unchanged' fields are included.
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][object[]]$Result = @())
    $byStatus = @{}
    foreach ($item in $Result) { if ($item) { $byStatus[$item.Status] = 1 + [int]$byStatus[$item.Status] } }
    [PSCustomObject]@{
        Copied      = [int]$byStatus['Copy'] + [int]$byStatus['Copied']
        NeedsReview = [int]$byStatus['NeedsReview']
        NewField    = [int]$byStatus['NewField']
        Removed     = [int]$byStatus['Removed']
        Unchanged   = [int]$byStatus['Unchanged']
    }
}

function Get-PcbStatusText {
    <#
    .SYNOPSIS
    User-facing name of a carry-over status ('Copied' -> 'Carried over' ...).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Status)
    switch ($Status) {
        'Copied' { 'Carried over' }
        'Copy' { 'Will be carried over' }
        'NeedsReview' { 'Check this value' }
        'NewField' { 'New - please fill in' }
        'Removed' { 'No longer in template' }
        'Unchanged' { 'Same value' }
        default { $Status }
    }
}

function Test-PcbNeedsAttention {
    <#
    .SYNOPSIS
    True for the results the user has to look at: NeedsReview, NewField, Removed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    return ($Result.Status -in 'NeedsReview', 'NewField', 'Removed')
}

function ConvertTo-PcbReportHtml {
    <#
    .SYNOPSIS
    The carry-over report as a self-contained, printable HTML page (pure function).
    .DESCRIPTION
    [CO-8] Saved next to the backup as a permanent record. Same counters as the report
    window, then a table: field | your old value (old cell) | in the new file (new cell) |
    status and reason. Fields that need attention come first.
    .OUTPUTS
    [string] HTML
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Result,
        [Parameter(Mandatory)][string]$Title,
        [string]$OldFile = '', [string]$NewFile = '', [string]$Backup = '',
        [datetime]$GeneratedAt = (Get-Date)
    )
    $encode = { param($text) [System.Net.WebUtility]::HtmlEncode([string]$text) }
    $summary = Get-PcbCarryOverSummary -Result $Result
    $rows = New-Object System.Text.StringBuilder
    $ordered = @($Result | Where-Object { $_ -and $_.Status -notin 'Empty', 'Unchanged' } |
            Sort-Object @{ Expression = { if (Test-PcbNeedsAttention $_) { 0 } else { 1 } } }, Row)
    foreach ($item in $ordered) {
        $detail = $item.Reason
        if (@($item.Options).Count) { $detail += " Options: " + (@($item.Options) -join ' | ') }
        $field = $item.Caption
        if ($item.ItemCode) { $field = "$($item.ItemCode)  $field" }
        [void]$rows.AppendLine(("<tr class='{0}'><td>{1}</td><td><span class='cell'>{2}</span>{3}</td><td><span class='cell'>{4}</span>{5}</td><td><span class='chip'>{6}</span><div class='why'>{7}</div></td></tr>" -f
                $item.Status, (& $encode $field), (& $encode $item.OldAddress), (& $encode $item.OldValue),
                (& $encode $item.NewAddress), (& $encode $item.NewValue), (& $encode (Get-PcbStatusText $item.Status)), (& $encode $detail)))
    }
    $css = @'
body{font-family:'Segoe UI',Arial,sans-serif;color:#1b1b1c;margin:32px;background:#fff}
h1{font-size:22px;margin:0 0 4px} .meta{color:#56606a;font-size:13px;margin-bottom:18px}
.tiles{display:flex;gap:10px;margin-bottom:18px} .tile{flex:1;background:#f3f5f8;border-radius:8px;padding:10px 14px}
.tile b{display:block;font-size:24px} .tile.warn{background:#fff4ce;color:#8a5300}
table{border-collapse:collapse;width:100%;font-size:13px} th{text-align:left;color:#56606a;font-size:11px;text-transform:uppercase;border-bottom:2px solid #dde3ea;padding:6px}
td{border-bottom:1px solid #dde3ea;padding:8px 6px;vertical-align:top} .cell{display:inline-block;min-width:44px;color:#56606a;font-size:11px;margin-right:6px}
.chip{display:inline-block;border-radius:10px;padding:1px 9px;font-size:12px;background:#edf0f3}
.Copied .chip{background:#dff6dd;color:#0f7b0f} .NeedsReview .chip{background:#fff4ce;color:#8a5300}
.NewField .chip{background:#e8f0f7;color:#2f6f9f} .Removed .chip{background:#fde7e9;color:#c42b1c}
.NeedsReview td,.Removed td,.NewField td{background:#fffdf5} .why{color:#56606a;font-size:12px;margin-top:3px}
@media print{body{margin:10mm} .tiles{break-inside:avoid}}
'@
    return @"
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>$(& $encode $Title)</title><style>$css</style></head><body>
<h1>$(& $encode $Title)</h1>
<div class="meta">Created $($GeneratedAt.ToString('yyyy-MM-dd HH:mm')) by PCB Spec v$script:ToolVersion<br>
Old file: $(& $encode $OldFile)<br>New file: $(& $encode $NewFile)<br>Backup: $(& $encode $Backup)</div>
<div class="tiles">
<div class="tile"><b>$($summary.Copied)</b>carried over</div>
<div class="tile warn"><b>$($summary.NeedsReview)</b>need your attention</div>
<div class="tile"><b>$($summary.NewField)</b>new fields to fill in</div>
<div class="tile"><b>$($summary.Removed)</b>no longer in the template</div>
</div>
<table><thead><tr><th>Field</th><th>Your old value</th><th>In the new file</th><th>Status</th></tr></thead><tbody>
$($rows.ToString())</tbody></table>
<p class="meta">$($summary.Unchanged) field(s) already had the same value in the new version and are not listed.</p>
</body></html>
"@
}

#endregion

#region Test hooks -------------------------------------------------------------------------

function Test-PcbTestMode {
    <#
    .SYNOPSIS
    True when ZPCBSPEC_TEST_MODE=1 (tests: record instead of opening Excel / dialogs).
    #>
    [CmdletBinding()]
    param()
    return ($env:ZPCBSPEC_TEST_MODE -eq '1')
}

function Add-PcbTestLog {
    <#
    .SYNOPSIS
    Records an event for the test suite (only in test mode).
    .DESCRIPTION
    The test hook is a global list on purpose: the tests run the real entry script and
    read it afterwards.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'Test hook read by the Pester suite')]
    [CmdletBinding()]
    param([string]$Kind, $Data)
    if (-not (Test-PcbTestMode)) { return }
    if ($null -eq (Get-Variable -Name ZPCBSpecTestLog -Scope Global -ValueOnly -ErrorAction SilentlyContinue)) {
        $global:ZPCBSpecTestLog = New-Object System.Collections.ArrayList
    }
    [void]$global:ZPCBSpecTestLog.Add([PSCustomObject]@{ Kind = $Kind; Data = $Data; Time = Get-Date })
}

#endregion
