# PCB Spec module - Excel
# Description: Everything that talks to Excel through COM: hidden instances, version
#              reading, the project status scan, copying values, opening files for the
#              user, and the demo design files.
# Version: 2.0.0
# History:
##########################################################
#
# 2026-11-30 v1.1.0 / v1.2.0
# - Introduced in ZPCBSpec_Common.ps1 and tools\New-DemoDesign.ps1 (H1, H3, M6, M8, M9,
#   UI-4, UI-8).
#
# 2026-11-30 v2.0.0
# - [RS-1] Moved here, renamed to Verb-PcbNoun. Empty catch blocks now say why the
#   error is ignored (Write-Verbose).
# - [RS-4] The status scan runspace imports the module instead of dot-sourcing a script.
# - [CO-6] .xlsx reader (no Excel): Read-PcbXlsxSheet, Get-PcbInputField (1-2 s instead of
#   15-20 s through COM, works while the file is open).
# - [CO-3][CO-4] Get-PcbCarryOverPlan (preview), Copy-PcbInputValue (write + Excel validation,
#   second pass for dependent dropdowns); replaces Copy-PcbRange (fixed ranges).
# - [CO-5] Realistic fixtures: New-PcbDemoProjectFile (all fields filled), New-PcbNextTemplate.
# - [CO-7] Show-PcbCellInExcel.
#
##########################################################

#region Excel instances -------------------------------------------------------------------

function New-PcbExcel {
    <#
    .SYNOPSIS
    Starts a private, invisible Excel instance for background work.
    .DESCRIPTION
    [M8] Alerts off (no invisible "file in use" prompt can hang the tool), macros and link
    updates disabled. Close it with Close-PcbExcel.
    .OUTPUTS
    PSCustomObject App (Excel.Application), ProcessId
    #>
    [CmdletBinding()]
    param()
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.ScreenUpdating = $false
    $app.AskToUpdateLinks = $false
    $app.AutomationSecurity = 3   # msoAutomationSecurityForceDisable
    [uint32]$processId = 0
    [void][ZPCBSpec.NativeMethods]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$processId)
    [PSCustomObject]@{ App = $app; ProcessId = [int]$processId }
}

function Close-PcbExcel {
    <#
    .SYNOPSIS
    Quits an instance from New-PcbExcel and makes sure its process ends.
    .DESCRIPTION
    [L2][H1] Releases the COM object. If the process is still alive after 5 s, only THAT
    process (our own hidden instance) is stopped - never the user's Excel.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Excel)
    try {
        foreach ($workbook in @($Excel.App.Workbooks)) {
            try { $workbook.Close($false) } catch { Write-Verbose "Workbook already closed: $_" }
        }
        $Excel.App.Quit()
    }
    catch { Write-Verbose "Excel already gone: $_" }
    finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Excel.App)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    }
    if ($Excel.ProcessId) {
        $process = Get-Process -Id $Excel.ProcessId -ErrorAction SilentlyContinue
        if ($process -and -not $process.WaitForExit(5000)) { Stop-Process -Id $Excel.ProcessId -Force -ErrorAction SilentlyContinue }
    }
}

function Set-PcbCellValue {
    <#
    .SYNOPSIS
    Sets Range.Value2 through reflection, keeping the .NET type of the value.
    .DESCRIPTION
    PowerShell caches the COM binding per call site: after a site assigned a string,
    assigning a Double/Boolean there throws "Unable to cast System.Double to
    System.String". InvokeMember bypasses that cache.
    .EXAMPLE
    Set-PcbCellValue -Range $sheet.Range('G39') -Value 42.0
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Range, [AllowNull()]$Value)
    if ($null -ne $Value) { $Value = $Value.PSObject.BaseObject }      # unwrap PSObject (keeps the .NET type)
    [void][System.__ComObject].InvokeMember('Value2', [System.Reflection.BindingFlags]::SetProperty, $null, $Range, @(, $Value))
}

#endregion

#region Versions and status scan ------------------------------------------------------------

function Get-PcbFileVersion {
    <#
    .SYNOPSIS
    Reads the version cell of one or more workbooks with ONE hidden Excel.
    .DESCRIPTION
    [M8] Files are opened read-only, so a file the user has open is still readable.
    Missing or unreadable files return $null.
    .PARAMETER Items
    Objects with Path and Info (VersionSheet / VersionRow / VersionCol).
    .OUTPUTS
    Hashtable Path -> version string or $null
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object[]]$Items)
    $result = @{}
    foreach ($item in $Items) { $result[$item.Path] = $null }
    $existing = @($Items | Where-Object { Test-Path -LiteralPath $_.Path })
    if ($existing.Count -eq 0) { return $result }
    $excel = New-PcbExcel
    try {
        foreach ($item in $existing) {
            $workbook = $null
            try {
                $workbook = $excel.App.Workbooks.Open($item.Path, 0, $true)
                $value = $workbook.Sheets.Item($item.Info.VersionSheet).Cells.Item($item.Info.VersionRow, $item.Info.VersionCol).Value2
                if ($null -ne $value) { $result[$item.Path] = ([string]$value).Trim() }
            }
            catch { Write-Verbose "Version of $($item.Path) unreadable: $_" }
            finally { if ($workbook) { $workbook.Close($false) } }
        }
    }
    finally { Close-PcbExcel $excel }
    return $result
}

function Get-PcbProjectStatus {
    <#
    .SYNOPSIS
    Reads the state of every data sheet of a design (one hidden Excel for all files).
    .DESCRIPTION
    [UI-4] Used by the background scan of the main window; a click reuses the result.
    Never creates or changes the XML log.
    .OUTPUTS
    Hashtable DataSheet -> New-PcbSheetStatus object
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Project, $Config = (Get-PcbConfig))
    $sheets = @{}
    $items = @()
    foreach ($dataSheet in $Config.Templates.Keys) {
        $sheet = New-PcbSheetContext -Project $Project -DataSheet $dataSheet -Config $Config
        $sheets[$dataSheet] = $sheet
        $items += [PSCustomObject]@{ Path = $sheet.ProjectFile; Info = $sheet.Info }
        $items += [PSCustomObject]@{ Path = $sheet.TemplateFile; Info = $sheet.Info }
    }
    $versions = Get-PcbFileVersion -Items $items
    $result = @{}
    foreach ($dataSheet in $sheets.Keys) {
        $sheet = $sheets[$dataSheet]
        $exists = Test-Path -LiteralPath $sheet.ProjectFile
        $templateVersion = $versions[$sheet.TemplateFile]
        $result[$dataSheet] = New-PcbSheetStatus @{
            DataSheet        = $dataSheet
            ProjectExists    = $exists
            TemplateExists   = Test-Path -LiteralPath $sheet.TemplateFile
            ProjectVersion   = $versions[$sheet.ProjectFile]
            TemplateVersion  = $templateVersion
            SkipActive       = Test-PcbSkipActive -LogFile $sheet.LogFile -DataSheet $dataSheet -TemplateVersion $templateVersion
            ProjectWriteTime = if ($exists) { (Get-Item -LiteralPath $sheet.ProjectFile).LastWriteTimeUtc } else { $null }
            Error            = ($exists -and $null -eq $versions[$sheet.ProjectFile])
        }
    }
    return $result
}

function Start-PcbStatusScan {
    <#
    .SYNOPSIS
    Runs Get-PcbProjectStatus in a background runspace (the window opens instantly).
    .DESCRIPTION
    [UI-4][RS-4] Returns a synchronized hashtable (Done, Results, Error). The UI polls Done
    with a DispatcherTimer; WPF objects are never touched from the background thread.
    Release it with Stop-PcbStatusScan.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Project)
    $state = [hashtable]::Synchronized(@{ Done = $false; Results = $null; Error = $null; PowerShell = $null; Runspace = $null; Handle = $null })
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'          # Excel COM
    $runspace.ThreadOptions = 'ReuseThread'
    $runspace.Open()
    $shell = [powershell]::Create()
    $shell.Runspace = $runspace
    [void]$shell.AddScript({
            param($manifest, $project, $state)
            try {
                Import-Module $manifest -Force
                $state.Results = Get-PcbProjectStatus -Project $project
            }
            catch { $state.Error = $_.Exception.Message }
            finally { $state.Done = $true }
        }).AddArgument((Join-Path $script:ModuleRoot 'PCBSpec.psd1')).AddArgument($Project).AddArgument($state)
    $state.PowerShell = $shell
    $state.Runspace = $runspace
    $state.Handle = $shell.BeginInvoke()
    return $state
}

function Stop-PcbStatusScan {
    <#
    .SYNOPSIS
    Releases the runspace of a finished (or abandoned) status scan.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Scan)
    if (-not $Scan -or -not $Scan.PowerShell) { return }
    try {
        if ($Scan.Done) { [void]$Scan.PowerShell.EndInvoke($Scan.Handle) } else { $Scan.PowerShell.Stop() }
    }
    catch { Write-Verbose "Scan ended with an error (already reported in Scan.Error): $_" }
    $Scan.PowerShell.Dispose()
    $Scan.Runspace.Dispose()
    $Scan.PowerShell = $null
}

function Wait-PcbStatusScan {
    <#
    .SYNOPSIS
    Waits for a scan while WPF keeps rendering (busy overlay keeps animating).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Scan, [int]$TimeoutSec = 120)
    $start = Get-Date
    $dispatcher = [System.Windows.Threading.Dispatcher]::CurrentDispatcher
    while (-not $Scan.Done -and ((Get-Date) - $start).TotalSeconds -lt $TimeoutSec) {
        [void]$dispatcher.Invoke([action] {}, [System.Windows.Threading.DispatcherPriority]::Background)
        Start-Sleep -Milliseconds 50
    }
    return [bool]$Scan.Done
}

#endregion

#region Reading .xlsx files without Excel --------------------------------------------------
# [CO-6] An .xlsx file is a zip of XML parts. Reading the cell styles (locked flag), merged
# areas, data validations, formulas and values straight from the XML takes well under a
# second and needs no Excel - the COM inventory took 15-20 s per file. Excel is used only
# to WRITE values (and to confirm them with its own validation).

$script:XlsxNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

function Open-PcbXlsx {
    <#
    .SYNOPSIS
    Opens an .xlsx file as a zip archive, read-only, even while Excel has it open.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    Add-Type -AssemblyName System.IO.Compression
    $stream = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    return New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
}

function Read-PcbXlsxPart {
    <#
    .SYNOPSIS
    Loads one XML part of an opened .xlsx (e.g. 'xl/workbook.xml'); $null if it doesn't exist.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Archive, [Parameter(Mandatory)][string]$Name)
    $entry = $Archive.GetEntry($Name)
    if (-not $entry) { return $null }
    $reader = New-Object IO.StreamReader($entry.Open())
    try { $xml = New-Object System.Xml.XmlDocument; $xml.LoadXml($reader.ReadToEnd()) } finally { $reader.Close() }
    return , $xml
}

function ConvertFrom-PcbCellReference {
    <#
    .SYNOPSIS
    'AB12' -> @{ Row = 12; Column = 28 }  ('$' signs are ignored).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reference)
    $match = [regex]::Match($Reference.Replace('$', ''), '^([A-Za-z]+)(\d+)$')
    if (-not $match.Success) { throw "Invalid cell reference '$Reference'" }
    $column = 0
    foreach ($letter in $match.Groups[1].Value.ToUpperInvariant().ToCharArray()) { $column = $column * 26 + ([int]$letter - 64) }
    [PSCustomObject]@{ Row = [int]$match.Groups[2].Value; Column = $column }
}

function ConvertFrom-PcbRangeReference {
    <#
    .SYNOPSIS
    'B9:F9' or 'J7' -> @{ Top; Left; Bottom; Right }.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reference)
    $parts = $Reference.Split(':')
    $first = ConvertFrom-PcbCellReference $parts[0]
    $last = if ($parts.Count -gt 1) { ConvertFrom-PcbCellReference $parts[1] } else { $first }
    [PSCustomObject]@{ Top = $first.Row; Left = $first.Column; Bottom = $last.Row; Right = $last.Column }
}

function Get-PcbXlsxSheetPart {
    <#
    .SYNOPSIS
    Zip path of a worksheet by its name, e.g. 'INPUT_Mask' -> 'xl/worksheets/sheet1.xml'.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Archive, [Parameter(Mandatory)][string]$Sheet)
    $workbook = Read-PcbXlsxPart -Archive $Archive -Name 'xl/workbook.xml'
    $rels = Read-PcbXlsxPart -Archive $Archive -Name 'xl/_rels/workbook.xml.rels'
    $relId = $null
    foreach ($node in $workbook.GetElementsByTagName('sheet')) {
        if ($node.GetAttribute('name') -eq $Sheet) { $relId = $node.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships') }
    }
    if (-not $relId) { throw "Sheet '$Sheet' not found" }
    foreach ($node in $rels.GetElementsByTagName('Relationship')) {
        if ($node.GetAttribute('Id') -eq $relId) {
            $target = $node.GetAttribute('Target')
            if ($target.StartsWith('/')) { return $target.TrimStart('/') }
            return 'xl/' + $target
        }
    }
    throw "Sheet part of '$Sheet' not found"
}

function Read-PcbXlsxSheet {
    <#
    .SYNOPSIS
    Reads one worksheet of an .xlsx: cells (value, locked, formula), merges, validations.
    .OUTPUTS
    PSCustomObject Cells (hashtable 'row,col' -> cell), Merges, Validations, RowStyle, ColumnStyle, LockedStyle
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sheet)
    $archive = Open-PcbXlsx -Path $Path
    try {
        $strings = @()
        $shared = Read-PcbXlsxPart -Archive $archive -Name 'xl/sharedStrings.xml'
        if ($shared) { $strings = @(foreach ($si in $shared.DocumentElement.ChildNodes) { $si.InnerText }) }
        # styles: xf index -> locked (an xf without <protection locked="0"/> is locked)
        $styles = Read-PcbXlsxPart -Archive $archive -Name 'xl/styles.xml'
        $lockedStyle = @(foreach ($xf in $styles.GetElementsByTagName('cellXfs')[0].ChildNodes) {
                $protection = $xf.ChildNodes | Where-Object LocalName -eq 'protection'
                -not ($protection -and $protection.GetAttribute('locked') -eq '0')
            })
        $xml = Read-PcbXlsxPart -Archive $archive -Name (Get-PcbXlsxSheetPart -Archive $archive -Sheet $Sheet)
    }
    finally { $archive.Dispose() }

    $columnStyle = @{}
    foreach ($col in $xml.GetElementsByTagName('col')) {
        if (-not $col.GetAttribute('style')) { continue }
        for ($c = [int]$col.GetAttribute('min'); $c -le [int]$col.GetAttribute('max'); $c++) { $columnStyle[$c] = [int]$col.GetAttribute('style') }
    }
    # hot loop (thousands of cells): plain foreach, no pipelines, no function calls
    $rowStyle = @{}
    $cells = @{}
    $invariant = [Globalization.CultureInfo]::InvariantCulture
    foreach ($rowNode in $xml.GetElementsByTagName('row')) {
        $rowNumber = [int]$rowNode.GetAttribute('r')
        if ($rowNode.GetAttribute('customFormat') -eq '1') { $rowStyle[$rowNumber] = [int]$rowNode.GetAttribute('s') }
        foreach ($c in $rowNode.ChildNodes) {
            if ($c.LocalName -ne 'c') { continue }
            $column = 0
            foreach ($ch in $c.GetAttribute('r').ToCharArray()) { if ($ch -ge 'A' -and $ch -le 'Z') { $column = $column * 26 + ([int]$ch - 64) } else { break } }
            $raw = $null
            $hasFormula = $false
            foreach ($child in $c.ChildNodes) {
                if ($child.LocalName -eq 'v') { $raw = $child.InnerText }
                elseif ($child.LocalName -eq 'f') { $hasFormula = $true }
            }
            $value = $null
            switch ($c.GetAttribute('t')) {
                's' { if ($null -ne $raw) { $value = $strings[[int]$raw] } }
                'b' { if ($null -ne $raw) { $value = ($raw -eq '1') } }
                'inlineStr' { $value = $c.InnerText }
                'str' { $value = $raw }
                'e' { $value = $raw }
                default { if ($null -ne $raw) { $value = [double]::Parse($raw, $invariant) } }
            }
            $styleText = $c.GetAttribute('s')
            $cells["$rowNumber,$column"] = [PSCustomObject]@{
                Value      = $value
                Style      = if ($styleText) { [int]$styleText } else { 0 }
                HasFormula = $hasFormula
            }
        }
    }
    $merges = @(foreach ($m in $xml.GetElementsByTagName('mergeCell')) { ConvertFrom-PcbRangeReference $m.GetAttribute('ref') })
    $typeNumber = @{ whole = 1; decimal = 2; list = 3; date = 4; time = 5; textLength = 6; custom = 7 }
    $validations = @(foreach ($v in $xml.GetElementsByTagName('dataValidation')) {
            $formula = ''
            $formula2 = ''
            foreach ($child in $v.ChildNodes) {
                if ($child.LocalName -eq 'formula1') { $formula = $child.InnerText }
                elseif ($child.LocalName -eq 'formula2') { $formula2 = $child.InnerText }
            }
            # same text as Excel COM's Validation.Formula1: '=Name' or the literal list
            $numeric = 0.0
            $formula = if ($formula.StartsWith('"')) { $formula.Trim('"') }
            elseif ([double]::TryParse($formula, [Globalization.NumberStyles]::Float, $invariant, [ref]$numeric)) { $formula }
            elseif ($formula) { "=$formula" } else { '' }
            $type = $typeNumber[$v.GetAttribute('type')]
            [PSCustomObject]@{
                Type     = if ($type) { $type } else { 0 }
                Formula  = $formula
                Formula2 = $formula2
                Ranges  = @($v.GetAttribute('sqref').Split(' ') | Where-Object { $_ } | ForEach-Object { ConvertFrom-PcbRangeReference $_ })
            }
        })
    [PSCustomObject]@{
        Cells = $cells; Merges = $merges; Validations = $validations
        RowStyle = $rowStyle; ColumnStyle = $columnStyle; LockedStyle = $lockedStyle
    }
}

function Get-PcbInputField {
    <#
    .SYNOPSIS
    Reads every input field of a data sheet file: unlocked, no formula, top-left of a merge.
    .DESCRIPTION
    [CO-1][CO-6] Reads the .xlsx directly (no Excel, works while the file is open). The row
    label is the first text in columns B-H that is not an input; the item code is the
    text in column A. Keys are set with Set-PcbFieldKey.
    .PARAMETER Area
    Part of the sheet that holds the form, e.g. 'A1:S200'.
    .OUTPUTS
    New-PcbInputField objects in sheet order
    .EXAMPLE
    Get-PcbInputField -Path .\TD4PCB.xlsx -Sheet 'INPUT_Mask' -Area 'A1:S200'
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sheet, [Parameter(Mandatory)][string]$Area)
    $data = Read-PcbXlsxSheet -Path $Path -Sheet $Sheet
    $box = ConvertFrom-PcbRangeReference $Area
    # lookup maps for the form area: cells inside a merge (except its top-left) and the
    # validation rule of every cell (filled once instead of searched per cell)
    $insideMerge = @{}
    foreach ($merge in $data.Merges) {
        for ($r = [Math]::Max($merge.Top, $box.Top); $r -le [Math]::Min($merge.Bottom, $box.Bottom); $r++) {
            for ($c = [Math]::Max($merge.Left, $box.Left); $c -le [Math]::Min($merge.Right, $box.Right); $c++) {
                if ($r -ne $merge.Top -or $c -ne $merge.Left) { $insideMerge["$r,$c"] = $true }
            }
        }
    }
    $ruleOf = @{}
    foreach ($rule in $data.Validations) {
        foreach ($rect in $rule.Ranges) {
            for ($r = [Math]::Max($rect.Top, $box.Top); $r -le [Math]::Min($rect.Bottom, $box.Bottom); $r++) {
                for ($c = [Math]::Max($rect.Left, $box.Left); $c -le [Math]::Min($rect.Right, $box.Right); $c++) {
                    if (-not $ruleOf.ContainsKey("$r,$c")) { $ruleOf["$r,$c"] = $rule }
                }
            }
        }
    }
    $fields = New-Object System.Collections.ArrayList
    for ($row = $box.Top; $row -le $box.Bottom; $row++) {
        $rowFields = @()
        for ($column = $box.Left; $column -le $box.Right; $column++) {
            $key = "$row,$column"
            $cell = $data.Cells[$key]
            $style = if ($cell) { $cell.Style } elseif ($data.RowStyle.ContainsKey($row)) { $data.RowStyle[$row] } elseif ($data.ColumnStyle.ContainsKey($column)) { $data.ColumnStyle[$column] } else { 0 }
            if ($data.LockedStyle[$style]) { continue }
            if ($cell -and $cell.HasFormula) { continue }
            if ($insideMerge.ContainsKey($key)) { continue }      # not the top-left cell of a merge
            $rule = $ruleOf[$key]
            $value = if ($cell) { $cell.Value } else { $null }
            $type = 0
            $formula1 = ''
            $formula2 = ''
            if ($rule) { $type = $rule.Type; $formula1 = $rule.Formula; $formula2 = $rule.Formula2 }
            $rowFields += New-PcbInputField -Row $row -Column $column -Address "$(ConvertTo-PcbColumnName $column)$row" -Value $value `
                -ValidationType $type -ValidationFormula $formula1 -ValidationFormula2 $formula2
        }
        if ($rowFields.Count -eq 0) { continue }
        $inputColumns = @($rowFields | ForEach-Object { $_.Column })
        # label = first CONSTANT text in B-H that is not an input; formula results (e.g.
        # 'True', 'INFO: PCB thickness = ...') change with the inputs and can't identify a row
        $label = ''
        for ($column = 2; $column -le 8; $column++) {
            $cell = $data.Cells["$row,$column"]
            if (-not $cell -or $cell.HasFormula -or $column -in $inputColumns) { continue }
            $text = ConvertTo-PcbText $cell.Value
            if ($text) { $label = $text; break }
        }
        # caption for the user: the constant label, else the first text even if a formula made it
        $caption = $label
        for ($column = 2; -not $caption -and $column -le 8; $column++) {
            $cell = $data.Cells["$row,$column"]
            if ($cell -and $column -notin $inputColumns) { $caption = ConvertTo-PcbText $cell.Value }
        }
        $codeCell = $data.Cells["$row,1"]
        $code = if (1 -notin $inputColumns -and $codeCell -and -not $codeCell.HasFormula) { ConvertTo-PcbText $codeCell.Value } else { '' }
        foreach ($field in $rowFields) { $field.Label = $label; $field.Caption = $caption; $field.ItemCode = $code; [void]$fields.Add($field) }
    }
    $list = @($fields)
    if ($list.Count) { Set-PcbFieldKey -Field $list }
    return $list
}

#endregion

#region Carry-over (2.0): plan and apply ----------------------------------------------------
function Get-PcbListOption {
    <#
    .SYNOPSIS
    The allowed values of a dropdown (list validation) cell, evaluated in its workbook.
    .DESCRIPTION
    Handles named lists ('=SAP'), ranges ('=$L$5'), formulas ('=OFFSET(...)') and literal
    lists ('a,b,c'). Returns at most -Max values.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Cell, [int]$Max = 40)
    try { $rule = [string]$Cell.Validation.Formula1 } catch { return @() }
    if (-not $rule) { return @() }
    if (-not $rule.StartsWith('=')) { return @($rule -split '[,;]' | ForEach-Object { $_.Trim() } | Select-Object -First $Max) }
    try { $evaluated = $Cell.Worksheet.Evaluate($rule.Substring(1)) } catch { return @() }
    $items = if ($evaluated -is [System.__ComObject]) { $evaluated.Value2 } else { $evaluated }
    $options = foreach ($item in @($items)) { if (-not (Test-PcbValueEmpty $item)) { [string]$item } }
    return @($options | Select-Object -First $Max)
}

function Get-PcbXlsxListOption {
    <#
    .SYNOPSIS
    Options of a dropdown rule read from the file: literal lists, named lists and ranges.
    .DESCRIPTION
    [CO-4] Used by the preview (no Excel). Handles 'a,b,c', '=Name' (defined name) and
    '=Sheet!$A$1:$A$9'. Dynamic rules (OFFSET, INDIRECT ...) return $null = unknown; the
    real check happens when the value is written (Copy-PcbInputValue).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Rule,
        [Parameter(Mandatory)][string]$Sheet,
        [hashtable]$Cache = @{}
    )
    if (-not $Rule.StartsWith('=')) { return , @($Rule -split '[,;]' | ForEach-Object { $_.Trim() }) }
    $reference = $Rule.Substring(1)
    if (-not $Cache.ContainsKey('#names')) {
        $archive = Open-PcbXlsx -Path $Path
        try { $workbook = Read-PcbXlsxPart -Archive $archive -Name 'xl/workbook.xml' } finally { $archive.Dispose() }
        $names = @{}
        foreach ($node in $workbook.GetElementsByTagName('definedName')) {
            if (-not $node.GetAttribute('localSheetId')) { $names[$node.GetAttribute('name')] = $node.InnerText }
        }
        $Cache['#names'] = $names
    }
    if ($Cache['#names'].ContainsKey($reference)) { $reference = $Cache['#names'][$reference] }
    $pattern = '^(?:''?([^''!]+)''?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$'
    $match = [regex]::Match($reference, $pattern)
    if (-not $match.Success) { return $null }            # dynamic rule: unknown
    $sheetName = if ($match.Groups[1].Success) { $match.Groups[1].Value } else { $Sheet }
    # a list made of cells of the form itself (e.g. 'Responsible' = the names typed in row 5)
    # depends on the user's own inputs, which are copied first: unknown before writing
    if ($sheetName -eq $Sheet) { return $null }
    if (-not $Cache.ContainsKey($sheetName)) { $Cache[$sheetName] = Read-PcbXlsxSheet -Path $Path -Sheet $sheetName }
    $rect = ConvertFrom-PcbRangeReference $match.Groups[2].Value
    $options = New-Object System.Collections.ArrayList
    for ($r = $rect.Top; $r -le $rect.Bottom; $r++) {
        for ($c = $rect.Left; $c -le $rect.Right; $c++) {
            $cell = $Cache[$sheetName].Cells["$r,$c"]
            if (-not $cell) { continue }
            # options calculated by formulas (e.g. drawing numbers built from the inputs)
            # only get their real values after the copy: unknown
            if ($cell.HasFormula) { return $null }
            if (-not (Test-PcbValueEmpty $cell.Value)) { [void]$options.Add([string]$cell.Value) }
        }
    }
    if (@($options).Count -eq 0) { return $null }       # nothing readable (e.g. filled by formulas later): unknown
    return , @($options)
}

function Get-PcbCarryOverPlan {
    <#
    .SYNOPSIS
    Preview of a carry-over without writing anything (and without Excel).
    .DESCRIPTION
    [CO-4] What will be copied, what is new, what no longer exists, and how many values
    are likely not accepted by a dropdown of the new version. Shown before the user starts.
    .OUTPUTS
    PSCustomObject Result (New-PcbFieldResult list), Summary, LikelyIssues
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$OldFile, [Parameter(Mandatory)][string]$TemplateFile, [Parameter(Mandatory)]$Info)
    $oldFields = Get-PcbInputField -Path $OldFile -Sheet $Info.InputSheet -Area $Info.InputArea
    $newFields = Get-PcbInputField -Path $TemplateFile -Sheet $Info.InputSheet -Area $Info.InputArea
    $result = Compare-PcbInputField -OldField $oldFields -NewField $newFields
    $newByAddress = @{}
    foreach ($field in $newFields) { $newByAddress[$field.Address] = $field }
    $cache = @{}
    $likely = 0
    foreach ($item in ($result | Where-Object { $_.Status -eq 'Copy' })) {
        $target = $newByAddress[$item.NewAddress]
        if ($target.ValidationType -in 1, 2) {
            # number range with constant limits (formulas = unknown)
            $low = 0.0; $high = 0.0
            if ([double]::TryParse($target.ValidationFormula, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$low) -and
                [double]::TryParse($target.ValidationFormula2, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$high) -and
                $item.OldValue -is [double] -and ($item.OldValue -lt $low -or $item.OldValue -gt $high)) { $likely++ }
            continue
        }
        if ($target.ValidationType -ne 3) { continue }
        $options = Get-PcbXlsxListOption -Path $TemplateFile -Rule $target.ValidationFormula -Sheet $Info.InputSheet -Cache $cache
        if ($null -ne $options -and ([string]$item.OldValue) -notin $options) { $likely++ }
    }
    [PSCustomObject]@{ Result = $result; Summary = (Get-PcbCarryOverSummary -Result $result); LikelyIssues = $likely }
}

function Copy-PcbInputValue {
    <#
    .SYNOPSIS
    Carries the user's values from the old data sheet into a copy of the new template.
    .DESCRIPTION
    [CO-3] Plans with Compare-PcbInputField, then writes every 'Copy' field top-down (so
    the cells that drive dependent dropdowns are set first). After each write Excel's own
    validation is checked (Range.Validation.Value). A value the new version doesn't accept
    (not in the dropdown, out of range, wrong date ...) is undone and reported as
    NeedsReview with the reason and, for dropdowns, the allowed options. This replaces the
    v1.x fixed ranges and the skipped rows.
    [H3] Only input cells are written: formulas, labels and the sheet protection are kept.
    .PARAMETER OnProgress
    Optional scriptblock called with (message, percent).
    .OUTPUTS
    New-PcbFieldResult list (Copy becomes Copied or NeedsReview)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$OldFile,
        [Parameter(Mandatory)][string]$TargetFile,
        [Parameter(Mandatory)]$Info,
        [scriptblock]$OnProgress
    )
    # [CO-6] fields are read from the files; Excel is only opened to write
    $oldFields = Get-PcbInputField -Path $OldFile -Sheet $Info.InputSheet -Area $Info.InputArea
    $newFields = Get-PcbInputField -Path $TargetFile -Sheet $Info.InputSheet -Area $Info.InputArea
    $result = Compare-PcbInputField -OldField $oldFields -NewField $newFields
    $excel = New-PcbExcel
    try {
        $newBook = $excel.App.Workbooks.Open($TargetFile, 0, $false)
        $newSheet = $newBook.Sheets.Item($Info.InputSheet)
        $todo = @($result | Where-Object { $_.Status -eq 'Copy' })
        $isAccepted = {
            param($range)
            try { return [bool]$range.Validation.Value } catch { return $true }      # no validation = accepted
        }
        # Pass 1: write top-down; a rejected value is undone for now
        $done = 0
        foreach ($item in $todo) {
            $done++
            $cell = $newSheet.Range($item.NewAddress)
            $value = if ($item.OldValue -is [bool] -or $item.OldValue -is [double]) { $item.OldValue } else { [string]$item.OldValue }
            Set-PcbCellValue -Range $cell -Value $value
            if (& $isAccepted $cell) { $item.Status = 'Copied' }
            else { Set-PcbCellValue -Range $cell -Value $item.NewValue; $item.Status = 'NeedsReview' }   # undo: template value
            if ($OnProgress) {
                & $OnProgress "$($item.NewAddress)  $($item.Caption): $($item.Status)" ([int](90 * $done / [Math]::Max(1, $todo.Count))) | Out-Null
            }
        }
        # Pass 2: dependent dropdowns. A list can depend on a field further down (written
        # later in pass 1) - retry the rejected values now that every driver is set, then
        # recheck every written value (a later write can invalidate an earlier one).
        foreach ($item in ($todo | Where-Object { $_.Status -eq 'NeedsReview' })) {
            $cell = $newSheet.Range($item.NewAddress)
            $value = if ($item.OldValue -is [bool] -or $item.OldValue -is [double]) { $item.OldValue } else { [string]$item.OldValue }
            Set-PcbCellValue -Range $cell -Value $value
            if (& $isAccepted $cell) { $item.Status = 'Copied' } else { Set-PcbCellValue -Range $cell -Value $item.NewValue }
        }
        foreach ($item in $todo) {
            $cell = $newSheet.Range($item.NewAddress)
            if ($item.Status -eq 'Copied' -and -not (& $isAccepted $cell)) {
                Set-PcbCellValue -Range $cell -Value $item.NewValue
                $item.Status = 'NeedsReview'
                $item.Reason = "'$($item.OldValue)' no longer fits once the fields it depends on were filled in. Choose a value from the list."
            }
            if ($item.Status -eq 'NeedsReview') {
                $item.Options = @(Get-PcbListOption -Cell $cell)
                if (-not $item.Reason) { $item.Reason = Get-PcbRejectReason -Cell $cell -Value $item.OldValue }
            }
        }
        # Fields we did not write (same value, empty in the old file, new fields) keep the
        # template's value - which may not fit the user's other entries any more
        foreach ($item in ($result | Where-Object { $_.Status -in 'Unchanged', 'Empty', 'NewField' -and $_.NewAddress })) {
            $cell = $newSheet.Range($item.NewAddress)
            if (& $isAccepted $cell) { continue }
            if ($item.Status -ne 'NewField') { $item.Status = 'NeedsReview' }
            $item.Options = @(Get-PcbListOption -Cell $cell)
            $item.Reason = if (Test-PcbValueEmpty $item.NewValue) { 'This field must be filled in in the new version. Choose a value from the list.' }
            else { "The value '$($item.NewValue)' does not fit your other entries in the new version. Choose a value from the list." }
        }
        # Was the value already invalid in the OLD file? (e.g. a dependent dropdown that went
        # stale there) - say so, the user then knows the new version is not the cause
        $review = @($result | Where-Object { $_.Status -eq 'NeedsReview' -and $_.OldAddress })
        if ($review.Count) {
            $oldBook = $excel.App.Workbooks.Open($OldFile, 0, $true)
            $oldSheet = $oldBook.Sheets.Item($Info.InputSheet)
            foreach ($item in $review) {
                if (-not (& $isAccepted $oldSheet.Range($item.OldAddress))) { $item.Reason = "Already not valid in your old file. $($item.Reason)" }
            }
            $oldBook.Close($false)
        }
        if ($OnProgress) { & $OnProgress 'Checked every value against the new version' 100 | Out-Null }
        $newBook.Save()
        $newBook.Close($false)
    }
    finally { Close-PcbExcel $excel }
    return $result
}

function Get-PcbRejectReason {
    <#
    .SYNOPSIS
    Plain-language reason why Excel's validation rejected a value.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Cell, $Value)
    $type = 0
    try { $type = [int]$Cell.Validation.Type } catch { Write-Verbose 'no validation' }
    switch ($type) {
        3 { return "'$Value' is not one of the options in the new version. Choose a value from the list." }
        { $_ -in 1, 2 } {
            $limits = ''
            try { $limits = " (allowed: $($Cell.Validation.Formula1) to $($Cell.Validation.Formula2))" } catch { Write-Verbose 'no limits' }
            return "$Value is outside the allowed range$limits."
        }
        { $_ -in 4, 5 } { return "'$Value' is not an allowed date or time in the new version." }
        6 { return "'$Value' is too long or too short for this field in the new version." }
        default { return "The new version does not accept '$Value' here." }
    }
}

#endregion

#region Opening files for the user -----------------------------------------------------------

function Open-PcbWorkbook {
    <#
    .SYNOPSIS
    Opens workbooks in a visible Excel for the user (recorded instead in test mode).
    .DESCRIPTION
    [L2] Our COM references are released; Excel stays open for the user.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string[]]$Path)
    if (Test-PcbTestMode) {
        foreach ($file in $Path) { Add-PcbTestLog -Kind 'Open' -Data $file }
        return
    }
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $true
    foreach ($file in $Path) {
        $workbook = $app.Workbooks.Open($file)
        $workbook.Sheets.Item(1).Activate()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}

function Show-PcbCellInExcel {
    <#
    .SYNOPSIS
    Selects a cell of an open workbook in the user's Excel (the "Show in Excel" button).
    .DESCRIPTION
    [CO-7] Finds the running Excel and the workbook by its full path; opens it if needed.
    Recorded instead in test mode.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$File, [Parameter(Mandatory)][string]$Sheet, [Parameter(Mandatory)][string]$Address)
    if (Test-PcbTestMode) { Add-PcbTestLog -Kind 'ShowCell' -Data "$Sheet!$Address"; return }
    try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') }
    catch { $app = New-Object -ComObject Excel.Application; $app.Visible = $true }
    $workbook = $null
    foreach ($candidate in $app.Workbooks) { if ($candidate.FullName -eq $File) { $workbook = $candidate } }
    if (-not $workbook) { $workbook = $app.Workbooks.Open($File) }
    [void]$workbook.Activate()
    $worksheet = $workbook.Sheets.Item($Sheet)
    [void]$worksheet.Activate()
    [void]$worksheet.Range($Address).Select()
    $app.Visible = $true
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}

#endregion

#region Demo design (manual testing, test fixtures) ------------------------------------------

function Get-PcbDemoPath {
    <#
    .SYNOPSIS
    Paths of the demo design: sandbox\ in the repository, or under -Root.
    #>
    [CmdletBinding()]
    param([string]$Root)
    $base = if ($Root) { $Root } else { Join-Path (Split-Path $script:ModuleRoot -Parent) 'sandbox' }
    $project = Join-Path $base 'Prj\Zuken\DEMO_PCB_CTRL_V01'
    [PSCustomObject]@{
        Root     = $base
        Userware = Join-Path $base 'Userware\ZPCBSpec'
        Project  = $project
        SpecDir  = Join-Path $project 'job\SV\App\PCBSpec'
    }
}

function Set-PcbWorkbookValue {
    <#
    .SYNOPSIS
    Writes one value into a workbook cell and saves it (fixtures, demo).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sheet, [Parameter(Mandatory)][string]$Cell, $Value)
    $excel = New-PcbExcel
    try {
        $workbook = $excel.App.Workbooks.Open($Path)
        Set-PcbCellValue -Range $workbook.Sheets.Item($Sheet).Range($Cell) -Value $Value
        $workbook.Save()
        $workbook.Close($false)
    }
    finally { Close-PcbExcel $excel }
}

function New-PcbDemoProjectFile {
    <#
    .SYNOPSIS
    Builds a filled-in "old version" project file from a template, as a user would have it.
    .DESCRIPTION
    [CO-5] Every input field of the input sheet gets a value its own validation accepts:
    dropdowns get one of their options (the 2nd when there is one, so it differs from the
    usual default), numbers the lower limit (or 1), free text a readable sample. Dependent
    dropdowns work because fields are filled top-down. The version cell is set to -Version.
    .OUTPUTS
    Hashtable: Version, plus Address -> value written
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Template,
        [Parameter(Mandatory)][string]$Destination,
        [string]$Version = '2023/01a',
        $Info = (Get-PcbConfig).Templates['TD4PCB.xlsx']
    )
    Copy-Item -LiteralPath $Template -Destination $Destination -Force
    $written = @{ Version = $Version }
    $excel = New-PcbExcel
    try {
        $workbook = $excel.App.Workbooks.Open($Destination)
        Set-PcbCellValue -Range $workbook.Sheets.Item($Info.VersionSheet).Cells.Item($Info.VersionRow, $Info.VersionCol) -Value $Version
        $sheet = $workbook.Sheets.Item($Info.InputSheet)
        foreach ($field in (Get-PcbInputField -Path $Template -Sheet $Info.InputSheet -Area $Info.InputArea)) {
            $cell = $sheet.Range($field.Address)
            $value = $null
            switch ($field.ValidationType) {
                0 { $value = "$($field.ItemCode) $($field.Label)".Trim(); if (-not $value) { $value = 'Sample' }; $value = "DEMO $value".Substring(0, [Math]::Min(30, "DEMO $value".Length)) }
                3 {
                    $options = @(Get-PcbListOption -Cell $cell)
                    if ($options.Count -gt 1) { $value = $options[1] } elseif ($options.Count -eq 1) { $value = $options[0] }
                }
                { $_ -in 1, 2 } {
                    $minimum = 0.0
                    $value = if ([double]::TryParse(([string]$cell.Validation.Formula1).TrimStart('='), [ref]$minimum)) { $minimum } else { 1.0 }
                }
            }
            if ($null -eq $value) { continue }
            $before = $field.Value
            Set-PcbCellValue -Range $cell -Value $value
            $accepted = $true
            try { $accepted = [bool]$cell.Validation.Value } catch { Write-Verbose 'no validation' }
            if ($accepted) { $written[$field.Address] = $value } else { Set-PcbCellValue -Range $cell -Value $before }
        }
        $workbook.Save()
        $workbook.Close($false)
    }
    finally { Close-PcbExcel $excel }
    return $written
}

function New-PcbNextTemplate {
    <#
    .SYNOPSIS
    Builds a synthetic "next version" (2025/01a) of the TD4PCB template for tests and the demo.
    .DESCRIPTION
    [CO-5] Covers the carry-over challenges of a real template update:
      - a new row 'Data package revision:' (a1b) inserted after 'Data package' (new field,
        and every row below moves down one row)
      - the 'Teardrops:' row deleted (removed field)
      - 'Surface finish:' loses its first two dropdown options (old value not accepted)
      - 'Array (Panel):' number range changed to 1000-2000 (old value out of range)
    .OUTPUTS
    PSCustomObject with the labels of the changed rows
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Template,
        [Parameter(Mandatory)][string]$Destination,
        [string]$Version = '2025/01a',
        $Info = (Get-PcbConfig).Templates['TD4PCB.xlsx']
    )
    Copy-Item -LiteralPath $Template -Destination $Destination -Force
    # rows of the source template; the insert (+1 below it) and delete are applied by hand
    $fields = Get-PcbInputField -Path $Template -Sheet $Info.InputSheet -Area $Info.InputArea
    $first = { param($label, $type) $fields | Where-Object { $_.Label -like "$label*" -and ($null -eq $type -or $_.ValidationType -in $type) } | Select-Object -First 1 }
    $packageRow = (& $first 'Data package' $null).Row
    $teardropRow = (& $first 'Teardrops' $null).Row + 1
    $surface = & $first 'Surface finish' 3
    $array = & $first 'Array (Panel)' @(1, 2)
    $shift = { param($field) if ($field.Row -gt $packageRow) { "$(ConvertTo-PcbColumnName $field.Column)$($field.Row + 1)" } else { $field.Address } }
    $excel = New-PcbExcel
    try {
        $workbook = $excel.App.Workbooks.Open($Destination)
        Set-PcbCellValue -Range $workbook.Sheets.Item($Info.VersionSheet).Cells.Item($Info.VersionRow, $Info.VersionCol) -Value $Version
        $sheet = $workbook.Sheets.Item($Info.InputSheet)
        $sheet.Unprotect()

        # 1. new field: copy the 'Data package' row below itself and relabel it
        [void]$sheet.Rows.Item($packageRow + 1).Insert()
        [void]$sheet.Rows.Item($packageRow).Copy($sheet.Rows.Item($packageRow + 1))
        $newRow = $packageRow + 1
        Set-PcbCellValue -Range $sheet.Cells.Item($newRow, 1) -Value 'a1b'
        foreach ($cell in $sheet.Range("B$($newRow):H$($newRow)").Cells) {
            if ($cell.Locked -and -not (Test-PcbValueEmpty $cell.Value2)) { Set-PcbCellValue -Range $cell -Value 'Data package revision:'; break }
        }
        foreach ($cell in $sheet.Range("A$($newRow):S$($newRow)").Cells) {
            if (-not $cell.Locked -and -not $cell.HasFormula) { $cell.Validation.Delete(); Set-PcbCellValue -Range $cell -Value $null }
        }

        # 3. dropdown option removed: 'Surface finish' keeps all options but the first two
        #    (done before the delete below; both rows are above 'Teardrops')
        $surfaceCell = $sheet.Range((& $shift $surface))
        $remaining = @(Get-PcbListOption -Cell $surfaceCell -Max 200 | Select-Object -Skip 2)
        $surfaceCell.Validation.Delete()
        $surfaceCell.Validation.Add(3, 1, 1, ($remaining -join ','))

        # 4. number range changed: 'Array (Panel)' whole number now 1000-2000
        $arrayCell = $sheet.Range((& $shift $array))
        $arrayCell.Validation.Delete()
        $arrayCell.Validation.Add(1, 1, 1, '1000', '2000')

        # 2. removed field: delete the 'Teardrops' row (one row lower after the insert)
        [void]$sheet.Rows.Item($teardropRow).Delete()

        $sheet.Protect()
        $workbook.Save()
        $workbook.Close($false)
    }
    finally { Close-PcbExcel $excel }
    [PSCustomObject]@{
        NewFieldLabel     = 'Data package revision:'
        RemovedLabel      = 'Teardrops:'
        OptionsRemovedFor = 'Surface finish:'
        RangeChangedFor   = 'Array (Panel):'
    }
}

function New-PcbDemoDesign {
    <#
    .SYNOPSIS
    Creates (or with -Reset rebuilds) the demo design. Returns its paths.
    .DESCRIPTION
    [UI-8] One scenario per card: TD4PCB outdated, TD4FPC current, Overmold missing.
    [CO-5] The demo templates hold a synthetic TD4PCB 2025/01a (New-PcbNextTemplate), and
    the design holds a filled-in 2023/01a file, so "Update and carry over my data" shows
    every kind of result. An existing design is kept unless -Reset.
    #>
    [CmdletBinding()]
    param([switch]$Reset, [string]$Root)
    $paths = Get-PcbDemoPath -Root $Root
    if ($Reset -and (Test-Path -LiteralPath $paths.Root)) { Remove-Item -LiteralPath $paths.Root -Recurse -Force }
    if (Test-Path -LiteralPath (Join-Path $paths.SpecDir 'TD4PCB.xlsx')) { return $paths }

    New-Item -ItemType Directory -Path $paths.Userware, $paths.SpecDir -Force | Out-Null
    $repo = Split-Path $script:ModuleRoot -Parent
    foreach ($template in 'TD4FPC.xlsx', 'TD4PCB-Overmold.xlsx') {
        Copy-Item -LiteralPath (Join-Path $repo $template) -Destination $paths.Userware -Force
    }
    $current = Join-Path $repo 'TD4PCB.xlsx'
    New-PcbNextTemplate -Template $current -Destination (Join-Path $paths.Userware 'TD4PCB.xlsx') | Out-Null
    New-PcbDemoProjectFile -Template $current -Destination (Join-Path $paths.SpecDir 'TD4PCB.xlsx') | Out-Null
    Copy-Item -LiteralPath (Join-Path $paths.Userware 'TD4FPC.xlsx') -Destination $paths.SpecDir -Force
    return $paths
}
#endregion
