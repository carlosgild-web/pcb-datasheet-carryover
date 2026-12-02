# Builds the sample data sheet templates shipped with the repository
# Description: PCB Spec - writes TD4PCB.xlsx, TD4PCB-Overmold.xlsx and TD4FPC.xlsx with
#              invented, generic content. They work like real templates, so the tool, the
#              demo design and the tests can run without any company data.
# Version: 2.1.0
# History:
##########################################################
#
# 2026-12-02 v2.1.0
# - [GH-1] Initial version. Replaces the company templates, which can't be published.
#
##########################################################
#
# Usage:
#   .\tools\New-SampleTemplates.ps1                    rebuild the 3 templates in the repository root
#   .\tools\New-SampleTemplates.ps1 -Destination <dir> write them to another folder
#
# Needs Excel. Takes about a minute. Close the templates in Excel first.

<#
.SYNOPSIS
Builds the three sample (synthetic) data sheet templates with Excel.
.DESCRIPTION
[GH-1] The templates have the file names, sheet names and version cells the tool reads
(Get-PcbConfig), and the form mechanics the carry-over handles (docs\CARRY-OVER.md):
  - item codes in column A, constant labels in B-F, unlocked inputs in G-N and R
  - dropdowns from named lists, a literal list, a dependent dropdown (INDIRECT), whole
    and decimal number ranges, a 'Responsible' list built from the form's own inputs
  - a row label made by a formula, an unlabeled continuation row, formula cells
  - a protected input sheet (no password); the TD4FPC sheet is not protected
  - the rows New-PcbNextTemplate changes: 'Data package:', 'Surface finish:',
    'Array (Panel):' and 'Teardrops:'
Every label and option is invented. Document properties name no person, company or path.
Template versions: TD4PCB 2024/01a, TD4PCB-Overmold 2025_ver01, TD4FPC V1.4.
.PARAMETER Destination
Folder for the three files. Default: the repository root.
.EXAMPLE
.\tools\New-SampleTemplates.ps1
#>
[CmdletBinding()]
param([string]$Destination = (Split-Path $PSScriptRoot -Parent))

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'PCBSpec\PCBSpec.psd1') -Force

$script:SampleAuthor = 'PCB Spec sample template'
$script:InputColor = 13431551     # light yellow (BGR): unlocked input
$script:HeaderColor = 14277081    # light gray: section header

#region Building blocks ----------------------------------------------------------------------

function Add-SampleList {
    <#
    .SYNOPSIS
    Writes option lists into columns of a helper sheet and names each one (workbook names).
    .PARAMETER List
    Ordered hashtable: name -> options. The name becomes a defined name, e.g. '=SurfaceFinish'.
    .PARAMETER FirstColumn
    Column of the first list; each list gets its own column (name in row 3, options below).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Workbook, [Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)]$List, [int]$FirstColumn = 4)
    $column = $FirstColumn
    foreach ($name in $List.Keys) {
        Set-PcbCellValue -Range $Sheet.Cells.Item(3, $column) -Value $name
        $Sheet.Cells.Item(3, $column).Font.Bold = $true
        $row = 4
        foreach ($option in $List[$name]) {
            $Sheet.Cells.Item($row, $column).NumberFormat = '@'
            Set-PcbCellValue -Range $Sheet.Cells.Item($row, $column) -Value ([string]$option)
            $row++
        }
        $letter = ConvertTo-PcbColumnName $column
        [void]$Workbook.Names.Add($name, "='$($Sheet.Name)'!`$$letter`$4:`$$letter`$$($row - 1)")
        $column++
    }
}

function Set-SampleInput {
    <#
    .SYNOPSIS
    Makes a cell (or merged area) an input: unlocked, colored, with an optional validation.
    .PARAMETER Rule
    $null (free text) or @{ Type = 'list'; Formula = '=Name' | 'a,b,c' } /
    @{ Type = 'whole' | 'decimal'; Min = 1; Max = 9 }. Limits are integers, so the
    validation reads the same in every Excel locale.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)][string]$Address, $Rule)
    $range = $Sheet.Range($Address)
    if ($range.Cells.Count -gt 1) { [void]$range.Merge() }
    $range.Locked = $false
    $range.Interior.Color = $script:InputColor
    if (-not $Rule) { return }
    $validation = $range.Validation
    $validation.Delete()
    switch ($Rule.Type) {
        'list' { $validation.Add(3, 1, 1, $Rule.Formula) }
        'whole' { $validation.Add(1, 1, 1, "$($Rule.Min)", "$($Rule.Max)") }
        'decimal' { $validation.Add(2, 1, 1, "$($Rule.Min)", "$($Rule.Max)") }
        default { throw "Unknown rule type '$($Rule.Type)'" }
    }
}

function Set-SampleLabel {
    <#
    .SYNOPSIS
    Writes a constant label (or a formula) into a merged, locked label area.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)][string]$Address, [string]$Text, [string]$Formula)
    $range = $Sheet.Range($Address)
    if ($range.Cells.Count -gt 1) { [void]$range.Merge() }
    if ($Formula) { $range.Cells.Item(1, 1).Formula = $Formula } else { Set-PcbCellValue -Range $range.Cells.Item(1, 1) -Value $Text }
}

function Add-SampleSection {
    <#
    .SYNOPSIS
    Writes a section header row (gray, bold) over columns B-R.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)][int]$Row, [Parameter(Mandatory)][string]$Title)
    Set-PcbCellValue -Range $Sheet.Cells.Item($Row, 2) -Value $Title
    $Sheet.Range("B$($Row):R$Row").Interior.Color = $script:HeaderColor
    $Sheet.Range("B$($Row):R$Row").Font.Bold = $true
}

function Add-SampleRow {
    <#
    .SYNOPSIS
    One labeled form row: item code (A), label (B-F), one input (G-N) and a 'Responsible'
    dropdown (R).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Sheet,
        [Parameter(Mandatory)][int]$Row,
        [string]$Code,
        [Parameter(Mandatory)][string]$Label,
        $Rule,
        $Default
    )
    if ($Code) { Set-PcbCellValue -Range $Sheet.Cells.Item($Row, 1) -Value $Code }
    Set-SampleLabel -Sheet $Sheet -Address "B$($Row):F$Row" -Text $Label
    if ($null -ne $Default) { Set-PcbCellValue -Range $Sheet.Cells.Item($Row, 7) -Value $Default }
    Set-SampleInput -Sheet $Sheet -Address "G$($Row):N$Row" -Rule $Rule
    Set-SampleInput -Sheet $Sheet -Address "R$Row" -Rule @{ Type = 'list'; Formula = '=Responsible' }
}

function Add-SampleTableRow {
    <#
    .SYNOPSIS
    One table row: optional code and label, one input per column (each with the same rule).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Sheet,
        [Parameter(Mandatory)][int]$Row,
        [string]$Code,
        [string]$Label,
        [string]$LabelFormula,
        [Parameter(Mandatory)][string[]]$Column,
        $Rule
    )
    if ($Code) { Set-PcbCellValue -Range $Sheet.Cells.Item($Row, 1) -Value $Code }
    if ($Label -or $LabelFormula) { Set-SampleLabel -Sheet $Sheet -Address "B$($Row):F$Row" -Text $Label -Formula $LabelFormula }
    foreach ($letter in $Column) { Set-SampleInput -Sheet $Sheet -Address "$letter$Row" -Rule $Rule }
}

function Get-SampleRule {
    <#
    .SYNOPSIS
    Short constructor for validation rules: Get-SampleRule list '=YesNo', Get-SampleRule whole 1 100.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Type, [Parameter(Mandatory)][string]$Formula, [string]$Max)
    if ($Type -eq 'list') { return @{ Type = 'list'; Formula = $Formula } }
    return @{ Type = $Type; Min = $Formula; Max = $Max }
}

function Set-SampleDocumentProperty {
    <#
    .SYNOPSIS
    Rewrites the document properties of a saved .xlsx so they name no person, company or path.
    .DESCRIPTION
    [GH-1] Excel stamps the Office user name (creator, last modified by), the company and
    the folder it saved to (workbook.xml absPath). This sets creator and last modified by
    to the sample name, drops company/manager, the save path and any custom properties
    (e.g. a sensitivity label set by an Office policy).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Title)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $titleText = [Security.SecurityElement]::Escape($Title)     # used inside the edit blocks below
    $archive = [System.IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        $edit = {
            param([string]$name, [scriptblock]$change)
            $entry = $archive.GetEntry($name)
            if (-not $entry) { return }
            $reader = New-Object IO.StreamReader($entry.Open())
            try { $text = $reader.ReadToEnd() } finally { $reader.Close() }
            $text = & $change $text
            $entry.Delete()
            $writer = New-Object IO.StreamWriter($archive.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
            try { $writer.Write($text) } finally { $writer.Close() }
        }
        & $edit 'docProps/core.xml' {
            param($xml)
            $xml = $xml -replace '<dc:creator>[^<]*</dc:creator>', "<dc:creator>$script:SampleAuthor</dc:creator>"
            $xml = $xml -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', "<cp:lastModifiedBy>$script:SampleAuthor</cp:lastModifiedBy>"
            $xml = $xml -replace '<cp:lastPrinted>[^<]*</cp:lastPrinted>', ''
            if ($xml -notmatch '<dc:creator>') { $xml = $xml -replace '</cp:coreProperties>', "<dc:creator>$script:SampleAuthor</dc:creator></cp:coreProperties>" }
            if ($xml -notmatch '<cp:lastModifiedBy>') { $xml = $xml -replace '</cp:coreProperties>', "<cp:lastModifiedBy>$script:SampleAuthor</cp:lastModifiedBy></cp:coreProperties>" }
            if ($xml -match '<dc:title>') { $xml = $xml -replace '<dc:title>[^<]*</dc:title>', "<dc:title>$titleText</dc:title>" }
            else { $xml = $xml -replace '</cp:coreProperties>', "<dc:title>$titleText</dc:title></cp:coreProperties>" }
            return $xml
        }
        & $edit 'docProps/app.xml' {
            param($xml)
            return ($xml -replace '<Company>[^<]*</Company>|<Company/>', '' -replace '<Manager>[^<]*</Manager>|<Manager/>', '')
        }
        # the folder the file was saved to
        & $edit 'xl/workbook.xml' {
            param($xml)
            return ($xml -replace '(?s)<mc:AlternateContent[^>]*>(?:(?!</mc:AlternateContent>).)*absPath(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>', '')
        }
        # custom properties (sensitivity labels, ...): remove the part and its references
        $custom = $archive.GetEntry('docProps/custom.xml')
        if ($custom) {
            $custom.Delete()
            & $edit '[Content_Types].xml' { param($xml) return ($xml -replace '<Override PartName="/docProps/custom.xml"[^>]*/>', '') }
            & $edit '_rels/.rels' { param($xml) return ($xml -replace '<Relationship [^>]*Target="docProps/custom.xml"[^>]*/>', '') }
        }
    }
    finally { $archive.Dispose() }
}

function Save-SampleWorkbook {
    <#
    .SYNOPSIS
    Saves a new workbook as .xlsx (replacing the file) and cleans its document properties.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Workbook, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Title)
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $Workbook.Sheets.Item(1).Activate()
    $Workbook.SaveAs($Path, 51)          # xlOpenXMLWorkbook
    $Workbook.Close($false)
    Set-SampleDocumentProperty -Path $Path -Title $Title
}

function Set-SampleColumnWidth {
    <#
    .SYNOPSIS
    Sets column widths from a hashtable: column number -> width.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)][hashtable]$Width)
    foreach ($column in $Width.Keys) { $Sheet.Columns.Item([int]$column).ColumnWidth = $Width[$column] }
}

#endregion

#region TD4PCB and TD4PCB-Overmold -----------------------------------------------------------

function New-SamplePcbTemplate {
    <#
    .SYNOPSIS
    Builds the TD4PCB sample (or, with -Overmold, the TD4PCB-Overmold sample).
    .DESCRIPTION
    Sheets: INPUT_Mask (the form, first sheet), Hilfen (version in B1 and the option
    lists), Change log. Row layout (A1:S200):
      4-7    team names (E5:I5 = 'Responsible' list), project name
      9-22   a  general           ('Data package:' in row 20)
      24-36  b  material          (dependent dropdown in row 29)
      38-49  stackup tables       (formula label row 39, unlabeled row 40,
                                   'Cu layer thickness:' in row 41, formulas in column P)
      51-62  c  surface           ('Surface finish:' in row 52)
      64-75  d  panel and marking ('Array (Panel):' in row 65)
      77-90  e  drilling table
      92-101 f  impedance table
      103-113 g testing           ('Teardrops:' in row 112)
      115-119 h overmolding       (only with -Overmold)
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Excel, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Version, [switch]$Overmold)
    $workbook = $Excel.App.Workbooks.Add(-4167)     # xlWBATWorksheet: one sheet
    $form = $workbook.Sheets.Item(1)
    $form.Name = 'INPUT_Mask'
    $helper = $workbook.Sheets.Add([Reflection.Missing]::Value, $form)
    $helper.Name = 'Hilfen'
    $history = $workbook.Sheets.Add([Reflection.Missing]::Value, $helper)
    $history.Name = 'Change log'      # 'History' is reserved by Excel

    # --- Hilfen: version and option lists ------------------------------------------------
    Set-PcbCellValue -Range $helper.Range('A1') -Value 'Template version'
    $helper.Range('B1').NumberFormat = '@'
    Set-PcbCellValue -Range $helper.Range('B1') -Value $Version
    Set-PcbCellValue -Range $helper.Range('A2') -Value 'Sample template - every value is invented (tools\New-SampleTemplates.ps1)'
    $lists = [ordered]@{
        ProjectType    = 'New design', 'Redesign', 'Cost reduction', 'Sample build'
        Department     = 'Hardware', 'Layout', 'Mechanics', 'Test', 'Quality'
        LayoutSystem   = 'Zuken CR-8000', 'Other ECAD'
        ProductFamily  = 'Controller', 'Sensor', 'Power', 'Display', 'Other'
        LayerCount     = '2 layers', '4 layers', '6 layers', '8 layers', '10 layers', '12 layers', '14 layers', '16 layers'
        ThicknessTol   = '+/- 10 %', '+/- 0.1 mm', '+/- 0.15 mm'
        MaterialClass  = 'Standard_FR4', 'High_Tg_FR4', 'Halogen_free'
        Standard_FR4   = 'FR4 Tg135 sample A', 'FR4 Tg135 sample B'
        High_Tg_FR4    = 'FR4 Tg170 sample A', 'FR4 Tg170 sample B', 'FR4 Tg180 sample C'
        Halogen_free   = 'HF FR4 Tg150 sample A', 'HF FR4 Tg170 sample B'
        CtiClass       = 'PLC 0 (600 V and more)', 'PLC 1 (400-599 V)', 'PLC 2 (250-399 V)', 'PLC 3 (175-249 V)'
        YesNo          = 'Yes', 'No'
        CuFoil         = 'ED standard', 'ED low profile', 'RA (rolled annealed)'
        CuWeight       = '12 um', '18 um', '35 um', '70 um', '105 um'
        LayerType      = 'Signal', 'Plane', 'Mixed', 'Not used'
        DielectricType = 'Core', 'Prepreg'
        SurfaceFinish  = 'ENIG', 'HASL lead-free', 'OSP', 'Immersion silver', 'Immersion tin', 'ENEPIG'
        MaskColor      = 'Green', 'Blue', 'Black', 'White', 'Red'
        MaskType       = 'LPI matte', 'LPI glossy', 'Dry film'
        LegendColor    = 'White', 'Black', 'Yellow'
        ViaFill        = 'None', 'Resin filled', 'Copper filled'
        ViaPlug        = 'None', 'Top', 'Bottom', 'Both'
        Depanel        = 'Routing', 'V-scoring', 'Routing with tabs'
        DateCode       = 'YYWW', 'WWYY', 'None'
        DataMatrix     = 'None', 'On board', 'On panel', 'Board and panel'
        DrillType      = 'Plated', 'Non-plated', 'Laser via', 'Back drill'
        ImpedanceType  = 'Single-ended', 'Differential', 'Coplanar'
        ImpedanceTol   = '+/- 5 %', '+/- 10 %'
        ElectricalTest = 'Flying probe', 'Fixture', 'None'
        IpcClass       = 'Class 2', 'Class 3'
        Packaging      = 'Vacuum sealed', 'ESD bag', 'Tray'
        OvermoldResin  = 'Epoxy sample A', 'Polyamide sample B', 'Silicone sample C'
    }
    Add-SampleList -Workbook $workbook -Sheet $helper -List $lists
    [void]$helper.Range('A:AL').EntireColumn.AutoFit()

    # --- Change log -------------------------------------------------------------------------
    $i = 1
    foreach ($text in 'Version', 'Date', 'Changes') { Set-PcbCellValue -Range $history.Cells.Item(1, $i) -Value $text; $i++ }
    $history.Range('A1:C1').Font.Bold = $true
    $history.Range('A2:B2').NumberFormat = '@'
    Set-PcbCellValue -Range $history.Range('A2') -Value $Version
    Set-PcbCellValue -Range $history.Range('B2') -Value '2024-01-15'
    Set-PcbCellValue -Range $history.Range('C2') -Value 'Sample template generated by tools\New-SampleTemplates.ps1'
    [void]$history.Range('A:C').EntireColumn.AutoFit()

    # --- INPUT_Mask ---------------------------------------------------------------------------
    $s = $form
    Set-SampleColumnWidth -Sheet $s -Width @{ 1 = 6; 2 = 7; 3 = 7; 4 = 9; 5 = 9; 6 = 9; 15 = 3; 16 = 8; 17 = 3; 18 = 18 }
    foreach ($column in 7..14) { $s.Columns.Item($column).ColumnWidth = 12 }
    $kind = if ($Overmold) { 'PCB with overmolding' } else { 'PCB' }
    Set-SampleLabel -Sheet $s -Address 'A1' -Text 'INPUT'
    Set-SampleLabel -Sheet $s -Address 'G1:R1' -Formula "=""Technical Data Sheet ($kind, sample)   Version ""&Hilfen!`$B`$1"
    $s.Range('G1').Font.Bold = $true
    $s.Range('G1').Font.Size = 14
    Set-SampleLabel -Sheet $s -Address 'R2' -Text 'Responsible:'

    # team: the names typed in E5:I5 are the options of every 'Responsible' dropdown
    Set-SampleLabel -Sheet $s -Address 'B4' -Text 'TEAM'
    $i = 5
    foreach ($role in 'Project lead', 'Hardware', 'Mechanics', 'Layout', 'Test') { Set-SampleLabel -Sheet $s -Address "$(ConvertTo-PcbColumnName $i)4" -Text $role; $i++ }
    Set-SampleLabel -Sheet $s -Address 'D5' -Text 'Names:'
    [void]$workbook.Names.Add('Responsible', '=INPUT_Mask!$E$5:$I$5')
    foreach ($letter in 'E', 'F', 'G', 'H', 'I') { Set-SampleInput -Sheet $s -Address "$($letter)5" }
    Add-SampleRow -Sheet $s -Row 7 -Label 'Project name:'

    Add-SampleSection -Sheet $s -Row 9 -Title 'a  GENERAL'
    $row = 10
    $general = @(
        , @('a1', 'Document number:', $null)
        , @('a2', 'Project type:', (Get-SampleRule list '=ProjectType'))
        , @('a3', 'Customer:', $null)
        , @('a4', 'Issue date:', $null)
        , @('a5', 'Department:', (Get-SampleRule list '=Department'))
        , @('a6', 'Release status:', (Get-SampleRule list 'Draft,In review,Released'))
        , @('a7', 'Layout system:', (Get-SampleRule list '=LayoutSystem'))
        , @('a8', 'Product family:', (Get-SampleRule list '=ProductFamily'))
        , @('a9', 'Board name:', $null)
        , @('a10', 'Board revision:', $null)
        , @('a11', 'Data package:', $null)
        , @('a12', 'Name of layer files:', $null)
        , @('a13', 'Drawing number:', $null)
    )
    foreach ($item in $general) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2]; $row++ }

    Add-SampleSection -Sheet $s -Row 24 -Title 'b  BASE MATERIAL'
    $row = 25
    $material = @(
        , @('b1', 'Number of layers:', (Get-SampleRule list '=LayerCount'), $null)
        , @('b2', 'Board thickness (um):', (Get-SampleRule whole 400 3200), $null)
        , @('b3', 'Thickness tolerance:', (Get-SampleRule list '=ThicknessTol'), $null)
        , @('b4', 'Material class:', (Get-SampleRule list '=MaterialClass'), 'Standard_FR4')
        # dependent dropdown: the options are the list named by the material class
        , @('b5', 'Base material:', (Get-SampleRule list '=INDIRECT($G$28)'), $null)
        , @('b6', 'Tg minimum (deg C):', (Get-SampleRule whole 130 200), $null)
        , @('b7', 'CTI class:', (Get-SampleRule list '=CtiClass'), $null)
        , @('b8', 'Halogen free:', (Get-SampleRule list '=YesNo'), $null)
        , @('b9', 'Copper foil type:', (Get-SampleRule list '=CuFoil'), $null)
        , @('b10', 'Base copper outer layers:', (Get-SampleRule list '=CuWeight'), $null)
        , @('b11', 'Base copper inner layers:', (Get-SampleRule list '=CuWeight'), $null)
        , @('b12', 'Stackup name:', $null, $null)
    )
    foreach ($item in $material) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2] -Default $item[3]; $row++ }

    # stackup, layers 1-8: the first row's label is a formula (changes with the layer count),
    # the second row has no label at all (continuation of the row above)
    $layers = 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N'
    $gaps = 'G', 'H', 'I', 'J', 'K', 'L', 'M'
    Set-SampleLabel -Sheet $s -Address 'B38:F38' -Text 'Stackup layers 1-8'
    $i = 1; foreach ($letter in $layers) { Set-SampleLabel -Sheet $s -Address "$($letter)38" -Text "L$i"; $i++ }
    Set-SampleLabel -Sheet $s -Address 'P38' -Text 'Count'
    $s.Range('B38:P38').Font.Bold = $true
    Add-SampleTableRow -Sheet $s -Row 39 -LabelFormula '=IF($G$25="","Layertype:","Layertype ("&$G$25&"):")' -Column $layers -Rule (Get-SampleRule list '=LayerType')
    Add-SampleTableRow -Sheet $s -Row 40 -Column $layers
    Add-SampleTableRow -Sheet $s -Row 41 -Label 'Cu layer thickness:' -Column $layers -Rule (Get-SampleRule list '=CuWeight')
    Add-SampleTableRow -Sheet $s -Row 42 -Label 'Dielectric thickness (um):' -Column $gaps -Rule (Get-SampleRule whole 25 1000)
    Add-SampleTableRow -Sheet $s -Row 43 -Label 'Dielectric type:' -Column $gaps -Rule (Get-SampleRule list '=DielectricType')
    $s.Range('P39').Formula = '=COUNTA(G39:N39)'
    $s.Range('P41').Formula = '=COUNTA(G41:N41)'
    $s.Range('P42').Formula = '=SUM(G42:M42)'

    # stackup, layers 9-16
    Set-SampleLabel -Sheet $s -Address 'B44:F44' -Text 'Stackup layers 9-16'
    $i = 9; foreach ($letter in $layers) { Set-SampleLabel -Sheet $s -Address "$($letter)44" -Text "L$i"; $i++ }
    $s.Range('B44:P44').Font.Bold = $true
    Add-SampleTableRow -Sheet $s -Row 45 -Label 'Layertype L9-L16:' -Column $layers -Rule (Get-SampleRule list '=LayerType')
    Add-SampleTableRow -Sheet $s -Row 46 -Label 'Layer name L9-L16:' -Column $layers
    Add-SampleTableRow -Sheet $s -Row 47 -Label 'Cu thickness L9-L16:' -Column $layers -Rule (Get-SampleRule list '=CuWeight')
    Add-SampleTableRow -Sheet $s -Row 48 -Label 'Dielectric L8-L16 (um):' -Column $layers -Rule (Get-SampleRule whole 25 1000)
    Add-SampleTableRow -Sheet $s -Row 49 -Label 'Dielectric type L8-L16:' -Column $layers -Rule (Get-SampleRule list '=DielectricType')
    $s.Range('P45').Formula = '=COUNTA(G45:N45)'
    $s.Range('P48').Formula = '=SUM(G48:N48)+P42'

    Add-SampleSection -Sheet $s -Row 51 -Title 'c  SURFACE AND PRINT'
    $row = 52
    $surface = @(
        , @('c1', 'Surface finish:', (Get-SampleRule list '=SurfaceFinish'))
        , @('c2', 'Alternative surface:', (Get-SampleRule list 'None,ENIG,OSP'))
        , @('c3', 'Solder mask color:', (Get-SampleRule list '=MaskColor'))
        , @('c4', 'Solder mask type:', (Get-SampleRule list '=MaskType'))
        , @('c5', 'Legend color:', (Get-SampleRule list '=LegendColor'))
        , @('c6', 'Legend sides:', (Get-SampleRule list 'Top,Bottom,Both,None'))
        , @('c7', 'Peelable mask:', (Get-SampleRule list '=YesNo'))
        , @('c8', 'Carbon print:', (Get-SampleRule list '=YesNo'))
        , @('c9', 'Gold fingers:', (Get-SampleRule list '=YesNo'))
        , @('c10', 'Via filling:', (Get-SampleRule list '=ViaFill'))
        , @('c11', 'Via plugging side:', (Get-SampleRule list '=ViaPlug'))
    )
    foreach ($item in $surface) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2]; $row++ }

    Add-SampleSection -Sheet $s -Row 64 -Title 'd  PANEL AND MARKING'
    $row = 65
    $panel = @(
        , @('d1', 'Array (Panel):', (Get-SampleRule whole 1 100))
        , @('d2', 'Panel width (mm):', (Get-SampleRule whole 50 600))
        , @('d3', 'Panel height (mm):', (Get-SampleRule whole 50 600))
        , @('d4', 'Depanelization:', (Get-SampleRule list '=Depanel'))
        , @('d5', 'Fiducials on panel:', (Get-SampleRule list '=YesNo'))
        , @('d6', 'X-out boards allowed:', (Get-SampleRule list '=YesNo'))
        , @('d7', 'Date code:', (Get-SampleRule list '=DateCode'))
        , @('d8', 'UL marking:', (Get-SampleRule list '=YesNo'))
        , @('d9', 'Manufacturer logo:', (Get-SampleRule list '=YesNo'))
        , @('d10', 'DataMatrix code:', (Get-SampleRule list '=DataMatrix'))
        , @('d11', 'Serial number format:', $null)
    )
    foreach ($item in $panel) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2]; $row++ }

    Add-SampleSection -Sheet $s -Row 77 -Title 'e  DRILLING'
    $i = 7
    foreach ($text in 'Type', 'Diameter (um)', 'Tolerance (um)', 'Quantity') { Set-SampleLabel -Sheet $s -Address "$(ConvertTo-PcbColumnName $i)78" -Text $text; $i++ }
    $s.Range('G78:J78').Font.Bold = $true
    for ($n = 1; $n -le 12; $n++) {
        $row = 78 + $n
        Add-SampleTableRow -Sheet $s -Row $row -Code "e$n" -Label "Drill $($n):" -Column 'G' -Rule (Get-SampleRule list '=DrillType')
        Set-SampleInput -Sheet $s -Address "H$row" -Rule (Get-SampleRule whole 50 6500)
        Set-SampleInput -Sheet $s -Address "I$row" -Rule (Get-SampleRule whole 0 200)
        Set-SampleInput -Sheet $s -Address "J$row" -Rule (Get-SampleRule whole 0 100000)
    }

    Add-SampleSection -Sheet $s -Row 92 -Title 'f  IMPEDANCE'
    $i = 7
    foreach ($text in 'Type', 'Ohm', 'Tolerance', 'Reference layer', 'Trace width (um)') { Set-SampleLabel -Sheet $s -Address "$(ConvertTo-PcbColumnName $i)93" -Text $text; $i++ }
    $s.Range('G93:K93').Font.Bold = $true
    for ($n = 1; $n -le 8; $n++) {
        $row = 93 + $n
        Add-SampleTableRow -Sheet $s -Row $row -Code "f$n" -Label "Impedance $($n):" -Column 'G' -Rule (Get-SampleRule list '=ImpedanceType')
        Set-SampleInput -Sheet $s -Address "H$row" -Rule (Get-SampleRule decimal 25 150)
        Set-SampleInput -Sheet $s -Address "I$row" -Rule (Get-SampleRule list '=ImpedanceTol')
        Set-SampleInput -Sheet $s -Address "J$row"
        Set-SampleInput -Sheet $s -Address "K$row" -Rule (Get-SampleRule whole 50 1000)
    }

    Add-SampleSection -Sheet $s -Row 103 -Title 'g  TESTING AND DELIVERY'
    $row = 104
    $testing = @(
        , @('g1', 'Electrical test:', (Get-SampleRule list '=ElectricalTest'))
        , @('g2', 'IPC class:', (Get-SampleRule list '=IpcClass'))
        , @('g3', 'Microsection report:', (Get-SampleRule list '=YesNo'))
        , @('g4', 'CAF test:', (Get-SampleRule list '=YesNo'))
        , @('g5', 'Bow and twist max (%):', (Get-SampleRule decimal 0 2))
        , @('g6', 'Ionic contamination test:', (Get-SampleRule list '=YesNo'))
        , @('g7', 'Solderability test:', (Get-SampleRule list '=YesNo'))
        , @('g8', 'Packaging:', (Get-SampleRule list '=Packaging'))
        , @('g9', 'Teardrops:', (Get-SampleRule list '=YesNo'))
        , @('g10', 'Additional requirements:', $null)
    )
    foreach ($item in $testing) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2]; $row++ }

    if ($Overmold) {
        Add-SampleSection -Sheet $s -Row 115 -Title 'h  OVERMOLDING'
        $row = 116
        $molding = @(
            , @('h1', 'Overmold resin:', (Get-SampleRule list '=OvermoldResin'))
            , @('h2', 'Overmold thickness (um):', (Get-SampleRule whole 200 5000))
            , @('h3', 'Keep-out to board edge (um):', (Get-SampleRule whole 0 5000))
            , @('h4', 'Pre-bake before molding:', (Get-SampleRule list '=YesNo'))
        )
        foreach ($item in $molding) { Add-SampleRow -Sheet $s -Row $row -Code $item[0] -Label $item[1] -Rule $item[2]; $row++ }
    }

    $s.Range('A1:A200').Font.Color = 8421504      # gray item codes
    $s.Protect()
    $title = if ($Overmold) { 'TD4PCB-Overmold (sample)' } else { 'TD4PCB (sample)' }
    Save-SampleWorkbook -Workbook $workbook -Path $Path -Title $title
}

#endregion

#region TD4FPC -----------------------------------------------------------------------------

function New-SampleFpcTemplate {
    <#
    .SYNOPSIS
    Builds the TD4FPC sample: sheet Datenblatt (form, version in Q66, not protected) and Data (option lists).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Excel, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Version)
    $workbook = $Excel.App.Workbooks.Add(-4167)
    $form = $workbook.Sheets.Item(1)
    $form.Name = 'Datenblatt'
    $data = $workbook.Sheets.Add([Reflection.Missing]::Value, $form)
    $data.Name = 'Data'
    Set-PcbCellValue -Range $data.Range('A1') -Value 'Option lists (sample, invented values)'
    $lists = [ordered]@{
        FpcLayers    = '1 layer', '2 layers', '3 layers', '4 layers'
        FpcReference = 'Single FPC', 'Panel'
        FpcCoverlay  = 'Polyimide 25 um', 'Polyimide 50 um', 'Flexible solder mask'
        FpcAdhesive  = 'Acrylic', 'Epoxy', 'Adhesiveless'
        FpcStiffener = 'None', 'FR4', 'Polyimide', 'Stainless steel'
        FpcSurface   = 'ENIG', 'OSP', 'Immersion silver'
        FpcBending   = 'Static (install only)', 'Dynamic'
        FpcOutline   = 'Laser cut', 'Punched', 'Milled'
        FpcYesNo     = 'Yes', 'No'
    }
    Add-SampleList -Workbook $workbook -Sheet $data -List $lists -FirstColumn 1
    [void]$data.Range('A:I').EntireColumn.AutoFit()

    $s = $form
    Set-SampleColumnWidth -Sheet $s -Width @{ 1 = 4; 2 = 10; 3 = 10; 4 = 10; 5 = 10; 16 = 10; 17 = 10 }
    foreach ($column in 6..10) { $s.Columns.Item($column).ColumnWidth = 12 }
    Set-SampleLabel -Sheet $s -Address 'B1:J1' -Text 'Technical Data Sheet - flexible printed circuit (sample)'
    $s.Range('B1').Font.Bold = $true
    $s.Range('B1').Font.Size = 14
    $rows = @(
        , @('Part number:', $null)
        , @('Reference:', '=FpcReference')
        , @('Number of layers:', '=FpcLayers')
        , @('Total thickness (um):', 'whole')
        , @('Coverlay:', '=FpcCoverlay')
        , @('Adhesive:', '=FpcAdhesive')
        , @('Stiffener:', '=FpcStiffener')
        , @('Surface finish:', '=FpcSurface')
        , @('Bending:', '=FpcBending')
        , @('Outline:', '=FpcOutline')
        , @('Halogen free:', '=FpcYesNo')
        , @('Electrical test:', '=FpcYesNo')
        , @('Remarks:', $null)
    )
    $row = 3
    foreach ($item in $rows) {
        Set-SampleLabel -Sheet $s -Address "B$($row):E$row" -Text $item[0]
        $rule = if (-not $item[1]) { $null } elseif ($item[1] -eq 'whole') { Get-SampleRule whole 50 1000 } else { Get-SampleRule list $item[1] }
        Set-SampleInput -Sheet $s -Address "F$($row):J$row" -Rule $rule
        $row++
    }
    Set-SampleLabel -Sheet $s -Address 'P66' -Text 'Version:'
    $s.Range('Q66').NumberFormat = '@'
    Set-PcbCellValue -Range $s.Range('Q66') -Value $Version
    # not protected, like the real TD4FPC: the version cell is written by tests and fixtures
    Save-SampleWorkbook -Workbook $workbook -Path $Path -Title 'TD4FPC (sample)'
}

#endregion

$Destination = (Resolve-Path -LiteralPath $Destination).Path
$targets = foreach ($name in 'TD4PCB.xlsx', 'TD4PCB-Overmold.xlsx', 'TD4FPC.xlsx') { Join-Path $Destination $name }
foreach ($target in $targets) {
    if ((Test-Path -LiteralPath $target) -and (Test-PcbFileLocked -Path $target)) { throw "Close $target in Excel first." }
}
$excel = New-PcbExcel
try {
    Write-Host 'TD4PCB.xlsx          2024/01a'
    New-SamplePcbTemplate -Excel $excel -Path $targets[0] -Version '2024/01a'
    Write-Host 'TD4PCB-Overmold.xlsx 2025_ver01'
    New-SamplePcbTemplate -Excel $excel -Path $targets[1] -Version '2025_ver01' -Overmold
    Write-Host 'TD4FPC.xlsx          V1.4'
    New-SampleFpcTemplate -Excel $excel -Path $targets[2] -Version 'V1.4'
}
finally { Close-PcbExcel $excel }
Write-Host "Sample templates written to $Destination"
