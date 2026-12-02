# Renders every window with sample data to PNG for design review (no Excel, no project)
# Version: 2.1.0
# History:
# 2026-11-30 v1.2.0 - Initial version (UI renewal checkpoint mockups); all dialogs.
# 2026-11-30 v1.2.0 - [UI-8][UI-9] demo marker and reminders switch.
# 2026-11-30 v2.0.0 - [RS-10] PCBSpec module API (Import-PcbXaml, Set-PcbCardUi).
# 2026-11-30 v2.0.0 - [CO-4][CO-7] consent with preview, report window.
# 2026-12-02 v2.1.0 - [GH-4] sample design name is the demo design, not a real project number.
#
# Usage: .\tests\Render-Mockups.ps1   -> tests\output\mock_*.png

$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $repo 'PCBSpec\PCBSpec.psd1') -Force
$out = Join-Path $PSScriptRoot 'output'
New-Item -ItemType Directory $out -Force | Out-Null
$arrow = [char]0x2192

function Save-WindowPng($window, $name) {
    # show off-screen so SizeToContent / layout run, render, close
    $window.WindowStartupLocation = 'Manual'; $window.Left = -20000; $window.Top = -20000; $window.ShowActivated = $false
    $window.Show(); $window.UpdateLayout()
    $content = $window.Content
    $w = [int]($content.ActualWidth + $content.Margin.Left + $content.Margin.Right)
    $h = [int]($content.ActualHeight + $content.Margin.Top + $content.Margin.Bottom)
    $bmp = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bg = New-Object System.Windows.Media.DrawingVisual
    $dc = $bg.RenderOpen(); $dc.DrawRectangle($window.Background, $null, (New-Object System.Windows.Rect 0, 0, $w, $h)); $dc.Close()
    $bmp.Render($bg); $bmp.Render($content)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create((Join-Path $out "$name.png")); $enc.Save($fs); $fs.Close()
    $window.Close()
    Join-Path $out "$name.png"
}
function New-MockMain([string]$Project = 'DEMO_PCB_CTRL_V01') {
    $ui = Import-PcbXaml -Name 'MainWindow'
    $c = $ui.Controls
    $c.txtProject.Text = $Project
    $c.txtVersion.Text = "v$((Get-Content (Join-Path $repo 'VERSION') -TotalCount 1).Trim())"
    [void](Set-PcbImage -Image $c.imgApp -IconName 'app.png')
    foreach ($card in 'Pcb', 'Flex', 'Overmold') {
        if (Set-PcbImage -Image $c["img$card"] -IconName "$($card.ToLower()).png") { $c["glyph$card"].Visibility = 'Collapsed' }
    }
    $ui
}
$st = { param($e, $p, $t, $skip = $false) New-PcbSheetStatus @{ ProjectExists = $e; ProjectVersion = $p; TemplateVersion = $t; SkipActive = $skip } }

# Main window with statuses
$m = New-MockMain
Set-PcbCardUi -Ui $m -Card 'Pcb' -Pill (Get-PcbCardStatus (& $st $true '2023/01a' '2024/01a'))
Set-PcbCardUi -Ui $m -Card 'Flex' -Pill (Get-PcbCardStatus (& $st $true 'V1.4' 'V1.4'))
Set-PcbCardUi -Ui $m -Card 'Overmold' -Pill (Get-PcbCardStatus (& $st $false $null '2025_ver01'))
Save-WindowPng $m.Window 'mock_01_main'

# Demo design, reminders off, loading
$m = New-MockMain 'DEMO_PCB_CTRL_V01'
Set-PcbCardUi -Ui $m -Card 'Pcb' -Pill (Get-PcbCardStatus (& $st $true '2023/01a' '2024/01a' $true))
foreach ($card in 'Flex', 'Overmold') { Set-PcbCardUi -Ui $m -Card $card -Pill (Get-PcbCardStatus $null) }
$m.Controls.tglReminders.IsChecked = $false; $m.Controls.txtReminders.Text = 'Off'; $m.Controls.bdDemo.Visibility = 'Visible'
Save-WindowPng $m.Window 'mock_02_main_loading_reminders_off'

# Busy overlay
$m = New-MockMain
foreach ($card in 'Pcb', 'Flex', 'Overmold') { Set-PcbCardUi -Ui $m -Card $card -Pill (Get-PcbCardStatus (& $st $true 'V1.4' 'V1.4')) }
$m.Controls.txtBusy.Text = 'Checking TD4PCB...'; $m.Controls.grdBusy.Visibility = 'Visible'
Save-WindowPng $m.Window 'mock_03_main_busy'

# Add to project
$ui = Import-PcbXaml -Name 'AddToProjectDialog'; $c = $ui.Controls
$c.txtTitle.Text = 'Add TD4PCB-Overmold to this project?'
$c.txtBody.Text = "This data sheet isn't in project DEMO_PCB_CTRL_V01 yet. A copy of the current template will be added to the project's PCBSpec folder and opened in Excel."
$c.txtFile.Text = 'TD4PCB-Overmold.xlsx'; $c.txtDetail.Text = 'Template version 2025_ver01'
if (Set-PcbImage -Image $c.imgIcon -IconName 'overmold.png') { $c.glyphIcon.Visibility = 'Collapsed' }
Save-WindowPng $ui.Window 'mock_04_add_to_project'

# Update offer
$ui = Import-PcbXaml -Name 'UpdateDialog'
$ui.Controls.chkDontRemind.Content = "Don't remind me about 2024/01a again"
Save-WindowPng $ui.Window 'mock_05_update'

# Carry-over consent
$ui = Import-PcbXaml -Name 'AutofillConsentDialog'
$ui.Controls.txtVersions.Text = "TD4PCB   2023/01a  $arrow  2024/01a"
Save-WindowPng $ui.Window 'mock_06_autofill_consent'

# Progress
$ui = Import-PcbXaml -Name 'ProgressDialog'
$ui.Controls.txtStep.Text = 'Copying your entries...'; $ui.Controls.pbProgress.Value = 46
Save-WindowPng $ui.Window 'mock_07_progress'

# Carry-over consent with preview
$ui = Import-PcbXaml -Name 'AutofillConsentDialog'
$ui.Controls.txtVersions.Text = "TD4PCB   2023/01a  $arrow  2025/01a"
$ui.Controls.txtPreview.Text = "242 values carried over  $([char]0x00B7)  2 new fields to fill in  $([char]0x00B7)  2 fields no longer in the template"
$ui.Controls.txtPreviewNote.Text = 'About 2 value(s) may not fit the new version. They are not written; the report shows them with the allowed options.'
Save-WindowPng $ui.Window 'mock_06b_consent_preview'

# Report window with sample results
$field = { param($row, $addr, $code, $caption, $value) $f = New-PcbInputField -Row $row -Address $addr -ItemCode $code -Label $caption -Value $value; $f.Caption = $caption; $f }
$results = @(
    New-PcbFieldResult -Status 'NeedsReview' -Old (& $field 33 'G33' 'b2' 'Surface finish:' $null) -New (& $field 34 'G34' 'b2' 'Surface finish:' $null) -OldValue 'Electroless Ni, immersion Au (ENIG)' -NewValue '' -Reason "'Electroless Ni, immersion Au (ENIG)' is not one of the options in the new version. Choose a value from the list." -Options @('OSP', 'Immersion silver (ImAg)', 'Hot air levelling leaded')
    New-PcbFieldResult -Status 'NeedsReview' -Old (& $field 54 'H54' 'b6/b7' 'Array (Panel):' $null) -New (& $field 55 'H55' 'b6/b7' 'Array (Panel):' $null) -OldValue 1 -NewValue '' -Reason '1 is outside the allowed range (allowed: 1000 to 2000).'
    New-PcbFieldResult -Status 'NewField' -New (& $field 21 'G21' 'a1b' 'Data package revision:' $null) -Reason 'New in this version. Please fill it in.'
    New-PcbFieldResult -Status 'Removed' -Old (& $field 137 'H137' 'd6' 'Teardrops:' $null) -OldValue 'Adding not allowed, defined in gerber' -Reason 'This field no longer exists in the new version. Copy the value by hand if it is still needed.'
    New-PcbFieldResult -Status 'Copied' -Old (& $field 22 'G22' '' 'Name of layerfiles:' $null) -New (& $field 23 'G23' '' 'Name of layerfiles:' $null) -OldValue 'DEMO_PCB_CTRL_V01' -NewValue ''
)
$sheet = [PSCustomObject]@{ Name = 'TD4PCB'; TemplateVersion = '2025/01a'; ProjectFile = 'x'; WorkDir = 'x'; Info = (Get-PcbConfig).Templates['TD4PCB.xlsx'] }
$report = New-PcbReportWindow -Sheet $sheet -Run ([PSCustomObject]@{ Result = $results; Backup = 'C:\x\20261130_142501_TD4PCB.xlsx'; ReportFile = 'x.html' })
$report.SizeToContent = 'Height'; $report.Height = [double]::NaN
Save-WindowPng $report 'mock_08_report'
# Message
$msg = New-PcbMessageDialog -Text 'TD4PCB.xlsx is open in Excel. Close it there, then start the update again. Nothing was changed.' -Title 'File in use' -Icon Warning
Save-WindowPng $msg 'mock_09_message'
