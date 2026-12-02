# Builds the README video from a Video take and video\storyboard.json
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-10] Initial version.
#
# Input:  tests\output\showcase\video\take.mp4 + cues.json   (.\tests\showcase\Record-Demo.ps1 -Pace Video)
#         docs\comparison\results.json                        (.\tests\Compare-Versions.ps1 -Report)
#         tests\output\TestResults.xml of a full local run     (.\tests\Run-Tests.ps1), for the test counts
# Output: video\out\video.mp4 (1920x1080), video-readme.mp4 (1280x720, < 10 MB), subtitles.en.srt,
#         poster.png, social-preview.png (1280x640), frames\ ; -Publish copies poster, social
#         preview and subtitles to docs\showcase\.
#
# Every frame is drawn with WPF (no browser, no npm): the 1920x1080 stage has the take on the
# left (1280x800), the "Under the hood" panel on the right and the subtitles at the bottom.
# The panel shows code found by file + function (video\CodeExcerpt.ps1) and data from this
# take (cues.json "data"). Waits are cut and labelled with their real length.
#
# Usage: .\video\Build-Video.ps1 [-Publish]

[CmdletBinding()]
param([switch]$Publish)

$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot 'CodeExcerpt.ps1')
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xml.Linq

$takeDir = Join-Path $repo 'tests\output\showcase\video'
$take = Join-Path $takeDir 'take.mp4'
if (-not (Test-Path $take)) { throw 'No video take: run .\tests\showcase\Record-Demo.ps1 -Pace Video first.' }
$cues = Get-Content (Join-Path $takeDir 'cues.json') -Raw -Encoding UTF8 | ConvertFrom-Json
if (@($cues.errors).Count) { throw "The take has errors: $($cues.errors -join '; ')" }
$board = Get-Content (Join-Path $PSScriptRoot 'storyboard.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$compare = Get-Content (Join-Path $repo 'docs\comparison\results.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$testsXml = Join-Path $repo 'tests\output\TestResults.xml'
if (-not (Test-Path $testsXml)) { throw 'No tests\output\TestResults.xml: run .\tests\Run-Tests.ps1 (all suites) first.' }

$out = Join-Path $PSScriptRoot 'out'
$frames = Join-Path $out 'frames'
$clips = Join-Path $out 'clips'
foreach ($d in $out, $frames, $clips) { New-Item -ItemType Directory $d -Force | Out-Null }
Get-ChildItem $frames, $clips -File | Remove-Item
$inv = [Globalization.CultureInfo]::InvariantCulture
# non-ASCII characters by code: .ps1 files stay ASCII (PowerShell 5.1 reads them as ANSI)
$dot = [string][char]0x00B7; $arrow = [string][char]0x2192; $check = [string][char]0x2713

#region Test counts from the last full run -----------------------------------------------------
[xml]$nunit = Get-Content $testsXml -Raw
$suites = [ordered]@{ Unit = 0; Excel = 0; GUI = 0; Comparison = 0 }
foreach ($case in $nunit.SelectNodes('//test-case')) {
    if ($case.result -ne 'Success') { continue }
    $suite = $case.SelectSingleNode('ancestor::test-suite[contains(@name, ".Tests.ps1")]').name
    $file = Split-Path $suite -Leaf
    if ($file -like 'Common*') { $suites.Unit++ } elseif ($file -like 'Excel*') { $suites.Excel++ } elseif ($file -like 'Gui*') { $suites.GUI++ } elseif ($file -like 'Comparison*') { $suites.Comparison++ }
}
$failed = [int]$nunit.'test-results'.failures + [int]$nunit.'test-results'.errors
if ($failed) { throw "The last test run has $failed failures: fix them before recording." }
$testTotal = ($suites.Values | Measure-Object -Sum).Sum
#endregion

#region Drawing helpers (WPF) -------------------------------------------------------------------
$C = @{
    Bg = '#0E1621'; Panel = '#132131'; Line = '#23384D'; Code = '#0A111A'; Ink = '#E8EEF5'; Muted = '#9DB0C3'
    Dim = '#64798E'; Accent = '#5AA9E6'; AccentInk = '#0E1621'; Amber = '#E8A33D'; Hot = '#1B3550'; Green = '#5CC28A'; Red = '#E27D7D'
}
$sans = New-Object System.Windows.Media.FontFamily 'Segoe UI'
$mono = New-Object System.Windows.Media.FontFamily 'Cascadia Mono, Consolas'

function Get-Brush([string]$Color) { (New-Object System.Windows.Media.BrushConverter).ConvertFromString($Color) }

function New-Text {
    param([string]$Text, [double]$Size = 20, [string]$Color = $C.Ink, [string]$Weight = 'Normal', $Font = $sans, [string]$Wrap = 'Wrap', [string]$Align = 'Left')
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $Text; $t.FontSize = $Size; $t.Foreground = Get-Brush $Color; $t.FontWeight = $Weight; $t.FontFamily = $Font
    $t.TextWrapping = $Wrap; $t.TextAlignment = $Align
    $t
}

function New-Box {
    param($Child, [string]$Background = $C.Panel, [string]$Border = $C.Line, [double]$Radius = 10, [string]$Padding = '16')
    $b = New-Object System.Windows.Controls.Border
    $b.Background = Get-Brush $Background; $b.BorderBrush = Get-Brush $Border; $b.BorderThickness = 1.5
    $b.CornerRadius = $Radius; $b.Padding = $Padding; $b.Child = $Child
    $b
}

function New-Stack([string]$Orientation = 'Vertical') { $s = New-Object System.Windows.Controls.StackPanel; $s.Orientation = $Orientation; $s }

function Add-At {
    param($Canvas, $Element, [double]$X, [double]$Y, [double]$W = [double]::NaN, [double]$H = [double]::NaN)
    if (-not [double]::IsNaN($W)) { $Element.Width = $W }
    if (-not [double]::IsNaN($H)) { $Element.Height = $H }
    [System.Windows.Controls.Canvas]::SetLeft($Element, $X); [System.Windows.Controls.Canvas]::SetTop($Element, $Y)
    [void]$Canvas.Children.Add($Element)
}

function Save-Frame {
    param($Canvas, [string]$Name)
    $Canvas.Width = 1920; $Canvas.Height = 1080
    $Canvas.Measure((New-Object System.Windows.Size 1920, 1080)); $Canvas.Arrange((New-Object System.Windows.Rect 0, 0, 1920, 1080)); $Canvas.UpdateLayout()
    $bmp = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(1920, 1080, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($Canvas)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $path = Join-Path $frames "$Name.png"
    $fs = [IO.File]::Create($path)
    try { $enc.Save($fs) } finally { $fs.Close() }
    $path
}

function New-Stage {
    param([string]$Subtitle)
    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Background = Get-Brush $C.Bg
    $bar = New-Object System.Windows.Controls.Border
    $bar.Background = Get-Brush '#070C12'
    $sub = New-Text $Subtitle 31 '#FFFFFF' 'Normal' $sans 'Wrap' 'Center'
    $sub.VerticalAlignment = 'Center'; $sub.Margin = '120,0,120,0'
    $bar.Child = $sub
    Add-At $canvas $bar 0 960 1920 120
    $canvas
}

function Get-TakeData([string]$Path) {
    # 'moved.0' -> $cues.data.moved[0]
    $value = $cues.data
    foreach ($part in $Path -split '\.') { $value = if ($part -match '^\d+$') { @($value)[[int]$part] } else { $value.$part } }
    $value
}

function Format-Payload($Value, [int]$Indent = 0) {
    # YAML-like lines: easier to read in a video than JSON
    $pad = ' ' * $Indent
    $lines = New-Object System.Collections.ArrayList
    foreach ($p in $Value.PSObject.Properties) {
        $v = $p.Value
        if ($null -eq $v -or "$v" -eq '') { continue }
        if ($v -is [System.Array]) {
            if (-not $v.Count) { continue }
            $text = ($v | Select-Object -First 6) -join ' | '
            if ($v.Count -gt 6) { $text += ' | ...' }
            [void]$lines.Add("$pad$($p.Name): $text")
        }
        elseif ($v -is [System.Management.Automation.PSCustomObject]) {
            [void]$lines.Add("$pad$($p.Name):"); foreach ($l in (Format-Payload $v ($Indent + 2))) { [void]$lines.Add($l) }
        }
        else { [void]$lines.Add("$pad$($p.Name): $v") }
    }
    @($lines)
}

function New-Callout($Excerpt) {
    $stack = New-Stack
    $where = New-Text ("{0}  $dot  {1}" -f ($Excerpt.File -replace '^PCBSpec\\', ''), $Excerpt.Function) 15 $C.Accent 'Normal' $mono 'NoWrap'
    $head = New-Box $where '#162A40' $C.Line 0 '12,7,12,7'
    [void]$stack.Children.Add($head)
    $code = New-Stack
    foreach ($l in $Excerpt.Lines) {
        $row = New-Object System.Windows.Controls.Grid
        $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = 46
        $c2 = New-Object System.Windows.Controls.ColumnDefinition
        $row.ColumnDefinitions.Add($c1); $row.ColumnDefinitions.Add($c2)
        $no = New-Text $(if ($l.No) { [string]$l.No } else { '' }) 13 $C.Dim 'Normal' $mono 'NoWrap' 'Right'
        $no.Margin = '0,0,10,0'
        $tx = New-Text $l.Text 13.5 $(if ($l.Hot) { '#F2F6FA' } else { '#8FA3B8' }) 'Normal' $mono 'Wrap'
        [System.Windows.Controls.Grid]::SetColumn($tx, 1)
        [void]$row.Children.Add($no); [void]$row.Children.Add($tx)
        $wrap = New-Object System.Windows.Controls.Border
        $wrap.Padding = '0,2,8,2'
        if ($l.Hot) { $wrap.Background = Get-Brush $C.Hot; $wrap.BorderBrush = Get-Brush $C.Amber; $wrap.BorderThickness = '3,0,0,0' }
        $wrap.Child = $row
        [void]$code.Children.Add($wrap)
    }
    $body = New-Box $code $C.Code $C.Code 0 '0,6,0,6'
    [void]$stack.Children.Add($body)
    New-Box $stack $C.Code $C.Line 8 '0'
}

function New-AppFrame {
    param($Segment, [string]$Subtitle, [string]$CutLabel, [string]$Name)
    $canvas = New-Stage $Subtitle
    # header over the take
    $head = New-Stack 'Horizontal'
    $pill = New-Box (New-Text 'REAL TOOL' 15 $C.AccentInk 'Bold') $C.Accent $C.Accent 12 '12,4,12,4'
    $pill.VerticalAlignment = 'Center'
    [void]$head.Children.Add($pill)
    $t = New-Text "Demo design  $dot  driven by the test robot  $dot  Windows PowerShell 5.1 + WPF + Excel" 18 $C.Muted
    $t.Margin = '16,0,0,0'; $t.VerticalAlignment = 'Center'
    [void]$head.Children.Add($t)
    Add-At $canvas $head 28 22
    if ($CutLabel) {
        $cut = New-Box (New-Text $CutLabel 17 '#1A1206' 'SemiBold') $C.Amber $C.Amber 12 '12,5,12,5'
        Add-At $canvas $cut 0 0
        $cut.Measure((New-Object System.Windows.Size 1000, 100))
        [System.Windows.Controls.Canvas]::SetLeft($cut, 1280 - 28 - $cut.DesiredSize.Width); [System.Windows.Controls.Canvas]::SetTop($cut, 20)
    }
    # pipeline strip under the take
    $pipe = New-Stack 'Horizontal'
    $steps = 'Status', 'Plan', 'Write', 'Report'
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $on = $steps[$i] -eq $Segment.step
        $chip = New-Box (New-Text $steps[$i] 17 $(if ($on) { $C.AccentInk } else { $C.Dim }) $(if ($on) { 'SemiBold' } else { 'Normal' })) $(if ($on) { $C.Accent } else { $C.Bg }) $(if ($on) { $C.Accent } else { $C.Line }) 8 '14,4,14,5'
        [void]$pipe.Children.Add($chip)
        if ($i -lt $steps.Count - 1) { $sep = New-Text "  $arrow  " 17 $C.Dim; $sep.VerticalAlignment = 'Center'; [void]$pipe.Children.Add($sep) }
    }
    Add-At $canvas $pipe 28 902
    # the panel
    $panel = New-Object System.Windows.Controls.Border
    $panel.Background = Get-Brush $C.Panel; $panel.BorderBrush = Get-Brush $C.Line; $panel.BorderThickness = '1.5,0,0,0'
    $ps = New-Stack
    $ps.Margin = '24,22,24,18'
    [void]$ps.Children.Add((New-Text 'UNDER THE HOOD' 14 $C.Dim 'SemiBold'))
    $h = New-Text $Segment.panel.heading 23 $C.Ink 'SemiBold'; $h.Margin = '0,8,0,16'
    [void]$ps.Children.Add($h)
    foreach ($callout in @($Segment.panel.callouts)) {
        $ctx = if ($callout.context) { [int]$callout.context } else { 0 }
        $e = Get-PcbCodeExcerpt -Root $repo -File $callout.file -Function $callout.function -Match $callout.match -Context $ctx
        $box = New-Callout $e; $box.Margin = '0,0,0,14'
        [void]$ps.Children.Add($box)
    }
    if ($Segment.panel.payload) {
        $data = Get-TakeData $Segment.panel.payload.data
        if ($null -eq $data) { throw "payload '$($Segment.panel.payload.data)' is not in this take's data" }
        $lines = @(Format-Payload $data)
        $pl = New-Stack
        $lab = New-Box (New-Text $Segment.panel.payload.label 15 $C.Amber 'SemiBold') '#162A40' $C.Line 0 '12,7,12,7'
        [void]$pl.Children.Add($lab)
        $txt = New-Text ($lines -join "`n") 14 '#DCE5EE' 'Normal' $mono 'Wrap'
        $txt.Margin = '12,8,12,10'
        [void]$pl.Children.Add($txt)
        [void]$ps.Children.Add((New-Box $pl $C.Code $C.Line 8 '0'))
    }
    $panel.Child = $ps
    Add-At $canvas $panel 1280 0 640 960
    Save-Frame $canvas $Name
}

function New-SlideFrame {
    param($Segment, [string]$Subtitle, [string]$Name)
    $canvas = New-Stage $Subtitle
    $root = New-Stack
    $root.Width = 1560
    switch ($Segment.layout) {
        'title' {
            [void]$root.Children.Add((New-Text $Segment.heading 96 $C.Ink 'SemiBold'))
            $l = New-Text $Segment.lead 36 $C.Muted; $l.Margin = '0,10,0,40'; [void]$root.Children.Add($l)
            [void]$root.Children.Add((New-Text $Segment.tagline 42 $C.Amber 'SemiBold'))
            $f = New-Text $Segment.foot 24 $C.Dim; $f.Margin = '0,46,0,0'; [void]$root.Children.Add($f)
        }
        'problem' {
            [void]$root.Children.Add((New-Text $Segment.heading 56 $C.Ink 'SemiBold'))
            $row = New-Stack 'Horizontal'; $row.Margin = '0,36,0,36'
            $i = 0
            foreach ($b in $Segment.boxes) {
                $s = New-Stack
                [void]$s.Children.Add((New-Text $b.title 32 $(if ($b.hot) { $C.Amber } else { $C.Ink }) 'SemiBold'))
                $t = New-Text $b.text 24 $C.Muted; $t.Margin = '0,10,0,0'; [void]$s.Children.Add($t)
                $box = New-Box $s $C.Panel $(if ($b.hot) { $C.Amber } else { $C.Line }) 14 '28'
                $box.Width = 700; $box.MinHeight = 190
                [void]$row.Children.Add($box)
                if ($i++ -eq 0) { $a = New-Text $arrow 48 $C.Dim; $a.VerticalAlignment = 'Center'; $a.Margin = '40,0,40,0'; [void]$row.Children.Add($a) }
            }
            [void]$root.Children.Add($row)
            [void]$root.Children.Add((New-Text $Segment.lead 30 $C.Ink))
        }
        'key' {
            [void]$root.Children.Add((New-Text $Segment.heading 56 $C.Ink 'SemiBold'))
            $m = Get-TakeData 'needs_review.0'
            $oldRow = [int]($m.old_cell -replace '\D'); $newRow = [int]($m.new_cell -replace '\D')
            $row = New-Stack 'Horizontal'; $row.Margin = '0,40,0,36'
            $mk = {
                param($title, $rowNo, $cell, $value)
                $s = New-Stack
                [void]$s.Children.Add((New-Text $title 24 $C.Muted))
                $line = New-Text ("row {0}   {1}   {2}" -f $rowNo, $m.item_code, $m.field.TrimEnd(':')) 28 $C.Ink 'Normal' $mono 'NoWrap'; $line.Margin = '0,14,0,6'
                [void]$s.Children.Add($line)
                [void]$s.Children.Add((New-Text ("cell {0}   {1}" -f $cell, $value) 26 $C.Dim 'Normal' $mono))
                $b = New-Box $s $C.Panel $C.Line 14 '26'; $b.Width = 600; $b
            }
            [void]$row.Children.Add((& $mk 'Old file, 2023/01a' $oldRow $m.old_cell $m.old_value))
            $mid = New-Stack; $mid.Margin = '30,0,30,0'; $mid.VerticalAlignment = 'Center'
            [void]$mid.Children.Add((New-Text 'same key' 22 $C.Dim 'Normal' $sans 'NoWrap' 'Center'))
            [void]$mid.Children.Add((New-Box (New-Text $m.key 26 $C.AccentInk 'SemiBold' $mono 'NoWrap') $C.Accent $C.Accent 10 '16,8,16,8'))
            [void]$row.Children.Add($mid)
            [void]$row.Children.Add((& $mk 'New template, 2025/01a' $newRow $m.new_cell '?'))
            [void]$root.Children.Add($row)
            $rules = @(
                '1.  Same key: row label + item code + position in the row',
                '2.  Else the same item code (a reworded label), then the same label (a renumbered code)',
                '3.  No unambiguous match: reported as removed or new, never guessed'
            )
            foreach ($r in $rules) { $t = New-Text $r 28 $C.Ink; $t.Margin = '0,0,0,10'; [void]$root.Children.Add($t) }
            $f = New-Text "Data from this take ($($m.field) $($m.old_cell) $arrow $($m.new_cell)). Code: Set-PcbFieldKey, Compare-PcbInputField in PCBSpec\Core.ps1" 20 $C.Dim; $f.Margin = '0,20,0,0'
            [void]$root.Children.Add($f)
        }
        'compare' {
            [void]$root.Children.Add((New-Text $Segment.heading 56 $C.Ink 'SemiBold'))
            $sc = New-Text $compare.scenario 22 $C.Muted; $sc.Margin = '0,10,0,30'; [void]$root.Children.Add($sc)
            $grid = New-Object System.Windows.Controls.Grid
            foreach ($w in 760, 380, 420) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = $w; $grid.ColumnDefinitions.Add($cd) }
            $rows = @(
                @('', 'v1.2 fixed-range copy', '2.0 carry-over', $C.Muted, $C.Muted),
                @("Values in the right field (of $($compare.expected_values))", [string]$compare.legacy.right_field, [string]$compare.carryover.right_field, $C.Red, $C.Green),
                @('Inputs Excel rejects after the copy', [string]$compare.legacy.rejected_by_excel, [string]$compare.carryover.rejected_by_excel, $C.Red, $C.Green),
                @("Formulas kept (template has $($compare.template_formulas))", [string]$compare.legacy.formulas, [string]$compare.carryover.formulas, $C.Ink, $C.Ink),
                @('What the user is told', 'which rows it never copies', "$($compare.carryover.to_check) to check, $($compare.carryover.new_fields) new, $($compare.carryover.removed) removed, with reasons", $C.Muted, $C.Ink)
            )
            for ($r = 0; $r -lt $rows.Count; $r++) {
                $rd = New-Object System.Windows.Controls.RowDefinition; $grid.RowDefinitions.Add($rd)
                for ($k = 0; $k -lt 3; $k++) {
                    $color = if ($k -eq 0) { $(if ($r -eq 0) { $C.Muted } else { $C.Ink }) } elseif ($k -eq 1) { $rows[$r][3] } else { $rows[$r][4] }
                    $size = if ($r -eq 0 -or $k -eq 0 -or $r -eq 4) { 26 } else { 44 }
                    $cell = New-Text $rows[$r][$k] $size $color $(if ($r -gt 0 -and $k -gt 0 -and $r -lt 4) { 'SemiBold' } else { 'Normal' }) $(if ($r -gt 0 -and $k -gt 0 -and $r -lt 4) { $mono } else { $sans })
                    $cell.VerticalAlignment = 'Center'
                    $bd = New-Object System.Windows.Controls.Border
                    $bd.BorderBrush = Get-Brush $C.Line; $bd.BorderThickness = '0,0,0,1.5'; $bd.Padding = '6,12,16,12'; $bd.Child = $cell
                    [System.Windows.Controls.Grid]::SetRow($bd, $r); [System.Windows.Controls.Grid]::SetColumn($bd, $k)
                    [void]$grid.Children.Add($bd)
                }
            }
            [void]$root.Children.Add($grid)
            $f = New-Text "Sample template, both algorithms on the same files: tests\Compare-Versions.ps1  $dot  docs\comparison.md" 20 $C.Dim; $f.Margin = '0,26,0,0'
            [void]$root.Children.Add($f)
        }
        'tests' {
            [void]$root.Children.Add((New-Text $Segment.heading 56 $C.Ink 'SemiBold'))
            $row = New-Stack 'Horizontal'; $row.Margin = '0,34,0,34'
            $counters = @(
                @([string]$testTotal, 'Pester tests, all passing'),
                @("$($suites.Unit) / $($suites.Excel + $suites.Comparison) / $($suites.GUI)", 'unit  /  Excel  /  GUI end-to-end'),
                @('0', 'analyzer warnings (a unit test)')
            )
            foreach ($c2 in $counters) {
                $s = New-Stack
                [void]$s.Children.Add((New-Text $c2[0] 54 $C.Accent 'SemiBold' $mono))
                [void]$s.Children.Add((New-Text $c2[1] 22 $C.Muted))
                $b = New-Box $s $C.Panel $C.Line 14 '26,18,26,18'; $b.Margin = '0,0,24,0'; $b.MinWidth = 330
                [void]$row.Children.Add($b)
            }
            [void]$root.Children.Add($row)
            $rules = @(
                'Formulas and labels of the new version are never overwritten',
                "Only values Excel's own validation accepts are written",
                'The backup is verified before the file is replaced',
                "The user's Excel is never closed or killed",
                'A preview comes before any write; every unmatched field is reported'
            )
            foreach ($r in $rules) { $t = New-Text ("$check  " + $r) 27 $C.Ink; $t.Margin = '0,0,0,8'; [void]$root.Children.Add($t) }
        }
        'end' {
            [void]$root.Children.Add((New-Text 'PCB Spec' 40 $C.Muted))
            $u = New-Text $Segment.heading 54 $C.Accent 'SemiBold'; $u.Margin = '0,12,0,40'; [void]$root.Children.Add($u)
            [void]$root.Children.Add((New-Text 'Built by Carlos Velazquez' 36 $C.Ink 'SemiBold'))
            $l = New-Text 'linkedin.com/in/carlos-v-90b99149' 30 $C.Muted; $l.Margin = '0,8,0,0'; [void]$root.Children.Add($l)
            $f = New-Text "MIT License  $dot  synthetic sample templates  $dot  built with Claude Code" 22 $C.Dim; $f.Margin = '0,40,0,0'; [void]$root.Children.Add($f)
        }
        default { throw "unknown slide layout '$($Segment.layout)'" }
    }
    $root.Measure((New-Object System.Windows.Size 1560, 960))
    Add-At $canvas $root 180 ([Math]::Max(40, (960 - $root.DesiredSize.Height) / 2))
    Save-Frame $canvas $Name
}
#endregion

#region Timeline ------------------------------------------------------------------------------
function Get-Cue([string]$Name) {
    $cue = $cues.cues | Where-Object step -eq $Name | Select-Object -First 1
    if (-not $cue) { throw "cue '$Name' is not in the take" }
    $cue.ms / 1000.0
}

$clipList = New-Object System.Collections.ArrayList
$srt = New-Object System.Collections.ArrayList
$clock = 0.0
$n = 0

function Invoke-Ffmpeg([string[]]$Arguments) {
    & ffmpeg -y -loglevel error @Arguments
    if ($LASTEXITCODE) { throw "ffmpeg failed: $($Arguments -join ' ')" }
}

function Add-Srt([string]$Text, [double]$From, [double]$To) {
    $fmt = { param($t) $ts = [TimeSpan]::FromSeconds($t); '{0:00}:{1:00}:{2:00},{3:000}' -f [int][Math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds, $ts.Milliseconds }
    [void]$srt.Add("$($srt.Count + 1)`n$(& $fmt $From) --> $(& $fmt $To)`n$Text`n")
}

function Get-ReadSeconds([string]$Text) { [Math]::Round($Text.Length / 16.0 + 0.6, 2) }   # never under 16 characters per second

foreach ($seg in $board.segments) {
    $subs = @($seg.subs)
    if ($seg.type -eq 'slide') {
        for ($i = 0; $i -lt $subs.Count; $i++) {
            $start = [double]$subs[$i].at
            $end = if ($i -lt $subs.Count - 1) { [double]$subs[$i + 1].at } else { [double]$seg.seconds }
            # a slide waits for its subtitle: never shorter than the reading time
            $len = [Math]::Max($end - $start, (Get-ReadSeconds $subs[$i].text))
            $png = New-SlideFrame -Segment $seg -Subtitle $subs[$i].text -Name ('{0:00}_{1}_{2}' -f (++$n), $seg.id, $i)
            $clip = Join-Path $clips ('{0:00}.mp4' -f $n)
            Invoke-Ffmpeg @('-loop', '1', '-framerate', '30', '-t', $len.ToString($inv), '-i', $png, '-c:v', 'libx264', '-preset', 'medium', '-crf', '18', '-pix_fmt', 'yuv420p', '-r', '30', $clip)
            [void]$clipList.Add($clip)
            Add-Srt $subs[$i].text $clock ($clock + $len)
            $clock += $len
        }
        continue
    }
    # app segment: a piece of the take
    $a = (Get-Cue $seg.from[0]) + [double]$seg.from[1]
    $b = (Get-Cue $seg.to[0]) + [double]$seg.to[1]
    $real = $b - $a
    $outLen = if ($seg.cut) { [double]$seg.cut.seconds } else { $real }
    $speed = $real / $outLen
    $cutLabel = if ($seg.cut) { '{0}: {1:0} s, shown in {2:0} s' -f $seg.cut.label, $real, $outLen } else { $null }
    for ($i = 0; $i -lt $subs.Count; $i++) {
        $start = [double]$subs[$i].at
        $end = if ($i -lt $subs.Count - 1) { [double]$subs[$i + 1].at } else { $outLen }
        $len = $end - $start
        $need = Get-ReadSeconds $subs[$i].text
        $hold = 0
        if ($len -lt $need) {
            if ($i -lt $subs.Count - 1) { Write-Warning "$($seg.id) sub $($i + 1): $len s for $($subs[$i].text.Length) characters" }
            else { $hold = $need - $len }                              # freeze the last frame to finish reading
        }
        $png = New-AppFrame -Segment $seg -Subtitle $subs[$i].text -CutLabel $cutLabel -Name ('{0:00}_{1}_{2}' -f (++$n), $seg.id, $i)
        $clip = Join-Path $clips ('{0:00}.mp4' -f $n)
        $from = $a + $start * $speed
        $filter = "[1:v]setpts=(PTS-STARTPTS)/$($speed.ToString($inv)),fps=30,scale=1280:800:flags=lanczos"
        if ($hold -gt 0) { $filter += ",tpad=stop_mode=clone:stop_duration=$($hold.ToString($inv))" }
        $filter += "[app];[0:v][app]overlay=0:80:eof_action=pass,format=yuv420p[v]"
        $total = $len + $hold
        Invoke-Ffmpeg @('-loop', '1', '-framerate', '30', '-i', $png, '-ss', $from.ToString($inv), '-t', ($len * $speed).ToString($inv), '-i', $take,
            '-filter_complex', $filter, '-map', '[v]', '-t', $total.ToString($inv), '-c:v', 'libx264', '-preset', 'medium', '-crf', '18', '-r', '30', $clip)
        [void]$clipList.Add($clip)
        Add-Srt $subs[$i].text $clock ($clock + $total)
        $clock += $total
    }
}
#endregion

#region Outputs --------------------------------------------------------------------------------
$list = Join-Path $out 'clips.txt'
[IO.File]::WriteAllLines($list, @($clipList | ForEach-Object { "file '$($_ -replace '\\', '/')'" }))
$video = Join-Path $out 'video.mp4'
Invoke-Ffmpeg @('-f', 'concat', '-safe', '0', '-i', $list, '-c', 'copy', '-movflags', '+faststart', $video)
[IO.File]::WriteAllText((Join-Path $out 'subtitles.en.srt'), ($srt -join "`n"), (New-Object Text.UTF8Encoding $false))

# README copy: 1280x720 under 10 MB
$readme = Join-Path $out 'video-readme.mp4'
foreach ($crf in 24, 27, 30, 33) {
    Invoke-Ffmpeg @('-i', $video, '-vf', 'scale=1280:720:flags=lanczos', '-c:v', 'libx264', '-preset', 'slow', '-crf', [string]$crf, '-pix_fmt', 'yuv420p', '-movflags', '+faststart', $readme)
    if ((Get-Item $readme).Length -lt 9.5MB) { break }
}

# poster: the report row (the take + the panel); social preview 1280x640 from it
$pngReport = Get-ChildItem $frames -Filter '*_report_0.png' | Select-Object -First 1
$poster = Join-Path $out 'poster.png'
$reportIndex = [int]($pngReport.BaseName -split '_')[0]
Invoke-Ffmpeg @('-ss', '3', '-i', (Join-Path $clips ('{0:00}.mp4' -f $reportIndex)), '-frames:v', '1', $poster)
$social = Join-Path $out 'social-preview.png'
Invoke-Ffmpeg @('-i', $poster, '-vf', 'scale=1280:720:flags=lanczos,crop=1280:640:0:0', $social)

$duration = [double](& ffprobe -v error -show_entries format=duration -of csv=p=0 $video)
$info = [ordered]@{
    seconds        = [Math]::Round($duration, 1)
    video_mb       = [Math]::Round((Get-Item $video).Length / 1MB, 1)
    readme_mb      = [Math]::Round((Get-Item $readme).Length / 1MB, 1)
    take_seconds   = [Math]::Round(($cues.cues[-1].ms) / 1000.0, 1)
    tests          = $suites
    clips          = $clipList.Count
}
[IO.File]::WriteAllText((Join-Path $out 'video.json'), ($info | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
Write-Host ("video.mp4 {0:0.0} s ({1} MB), video-readme.mp4 {2} MB, {3} clips" -f $duration, $info.video_mb, $info.readme_mb, $clipList.Count) -ForegroundColor Green

if ($Publish) {
    $show = Join-Path $repo 'docs\showcase'
    Copy-Item $poster, $social, (Join-Path $out 'subtitles.en.srt') $show -Force
    Write-Host "Copied poster.png, social-preview.png, subtitles.en.srt to docs\showcase\" -ForegroundColor Green
}
#endregion
