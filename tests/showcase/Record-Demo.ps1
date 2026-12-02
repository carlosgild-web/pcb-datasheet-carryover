# Records the README GIF / video take: the UI robot drives the REAL tool on the demo design
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-9] Initial version. One storyboard, two paces (-Pace Gif | Video).
#
# What it does:
#   1. Rebuilds the demo design (tools\New-DemoDesign.ps1 -Reset): what a visitor gets after
#      cloning the repository and double-clicking PCBSpec.bat.
#   2. Opens a plain backdrop window over a fixed area of the primary screen and records that
#      area with ffmpeg gdigrab (mouse pointer included).
#   3. Runs ZPCBSpec_TD4PCB.ps1 without -Project (demo mode, test mode OFF: Excel really opens).
#      The robot glides the real pointer to each control, then clicks it, and waits a fixed
#      hold so a viewer can read each window.
#   4. Writes tests\output\showcase\<pace>\take.mp4, cues.json (when each step happened, ms from
#      the start of the recording) and one PNG per window.
#
# Privacy: every visible text of every window is checked for a local path or user name before
# each step; Excel is placed so its title bar (file name, Office account) is above the area.
#
# Usage (Windows PowerShell 5.1, Excel, ffmpeg on PATH; close Excel first):
#   .\tests\showcase\Record-Demo.ps1 -Pace Gif
#   .\tests\showcase\Record-Demo.ps1 -Pace Video

[CmdletBinding()]
param(
    [ValidateSet('Gif', 'Video')][string]$Pace = 'Gif',
    [switch]$KeepDemo
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
. (Join-Path $repo 'tests\TestHelpers.ps1')
Add-Type -AssemblyName PresentationFramework, System.Windows.Forms

if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Close Excel first: "Show in Excel" would use your running Excel.' }
if (-not (Get-Command ffmpeg -ErrorAction SilentlyContinue)) { throw 'ffmpeg is not on PATH.' }

# --- the recorded area: 1280 x 800 logical pixels, centred on the primary screen -----------------
$screen = [System.Windows.SystemParameters]
$global:ZShow = @{
    Pace   = $Pace
    # holds in seconds: what a viewer needs to read each window
    Hold   = if ($Pace -eq 'Gif') { @{ Main = 2.2; Update = 2.6; Preview = 3.2; Progress = 0.2; Report = 3.0; Excel = 3.0; All = 2.2; Glide = 0.7 } }
             else { @{ Main = 7.0; Update = 7.5; Preview = 12.0; Progress = 0.2; Report = 11.0; Excel = 9.0; All = 7.5; Glide = 0.9 } }
    Left   = [Math]::Round(($screen::PrimaryScreenWidth - 1280) / 2)
    Top    = [Math]::Round(($screen::WorkArea.Height - 800) / 2)
    Width  = 1280
    Height = 800
    Cues   = New-Object System.Collections.ArrayList
    Data   = [ordered]@{}
    Errors = New-Object System.Collections.ArrayList
}
$out = Join-Path $repo "tests\output\showcase\$($Pace.ToLower())"
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory $out -Force | Out-Null
$global:ZTestOutputDir = $out

if (-not ('ShowcaseNative' -as [type])) {
    Add-Type @'
using System; using System.Runtime.InteropServices;
public static class ShowcaseNative {
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
}
'@
}

# --- helpers used inside robot steps (global: they run on the WPF thread) ----------------------
# main window whose background status scan has finished
$global:ZScanDone = { param($w) -not ((Get-UiCardStates $w).Values -contains 'Loading') }

function global:Get-ShowScale {
    # physical pixels per WPF unit (125 % scaling -> 1.25)
    $src = [System.Windows.PresentationSource]::CurrentSources | Select-Object -First 1
    $src.CompositionTarget.TransformToDevice.M11
}

function global:Add-ShowCue([string]$Name) {
    [void]$global:ZShow.Cues.Add([ordered]@{ step = $Name; ms = [int]((Get-Date) - $global:ZShow.T0).TotalMilliseconds })
}

function global:Test-ShowHold([double]$Seconds) {
    ((Get-Date) - $global:ZRobot.StepStart).TotalSeconds -ge $Seconds
}

function global:Move-ShowPointer {
    <# Glides the real pointer to the centre of a control (background thread, eased). #>
    param([Parameter(Mandatory)]$Element)
    $p = $Element.PointToScreen((New-Object System.Windows.Point ($Element.ActualWidth / 2), ($Element.ActualHeight / 2)))
    $from = [System.Windows.Forms.Cursor]::Position
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
            param($x0, $y0, $x1, $y1, $ms)
            $n = [Math]::Max(10, [int]($ms / 15))
            for ($i = 1; $i -le $n; $i++) {
                $t = $i / $n; $e = 1 - [Math]::Pow(1 - $t, 3)
                [void][ShowcaseNative]::SetCursorPos([int]($x0 + ($x1 - $x0) * $e), [int]($y0 + ($y1 - $y0) * $e))
                Start-Sleep -Milliseconds 15
            }
        }).AddArgument($from.X).AddArgument($from.Y).AddArgument([int]$p.X).AddArgument([int]$p.Y).AddArgument([int]($global:ZShow.Hold.Glide * 1000 - 150))
    [void]$ps.BeginInvoke()
}

function global:Assert-ShowPrivate {
    <# Fails the take if any visible text shows a local path or a user name. #>
    param([Parameter(Mandatory)]$Window)
    $texts = @(Find-UiDescendant -Root $Window -Type ([System.Windows.Controls.TextBlock]) | ForEach-Object Text) +
             @(Find-UiDescendant -Root $Window -Type ([System.Windows.Controls.TextBox]) | ForEach-Object Text) + @($Window.Title)
    # this PC's user and machine names are read at run time, never written into the repository
    $private = @('[A-Za-z]:\\', '\\Users\\', [regex]::Escape($env:USERNAME), [regex]::Escape($env:COMPUTERNAME))
    $bad = $texts | Where-Object { $_ -match ($private -join '|') }
    if ($bad) { throw "private text on screen: $($bad -join ' | ')" }
}

function global:Get-ExcelWindow {
    Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero -and $_.MainWindowTitle -match 'TD4PCB' } | Select-Object -First 1
}

function global:Set-ExcelPlacement {
    <# Puts Excel over the recorded area with its title bar (file name, account) just above it. #>
    param([Parameter(Mandatory)]$Process)
    $s = Get-ShowScale
    $caption = [int](44 * $s)
    $x = [int]($global:ZShow.Left * $s); $y = [int]($global:ZShow.Top * $s) - $caption
    $w = [int]($global:ZShow.Width * $s); $h = [int]($global:ZShow.Height * $s) + $caption
    [void][ShowcaseNative]::ShowWindow($Process.MainWindowHandle, 9)          # restore (not maximized)
    [void][ShowcaseNative]::SetWindowPos($Process.MainWindowHandle, [IntPtr]::new(-1), $x, $y, $w, $h, 0x0040)   # HWND_TOPMOST
    [void][ShowcaseNative]::SetForegroundWindow($Process.MainWindowHandle)
}

function global:Close-ShowExcel {
    try {
        $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
        $app.DisplayAlerts = $false
        foreach ($wb in @($app.Workbooks)) { $wb.Close($false) }
        $app.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
    catch { [void]$global:ZShow.Errors.Add("closing Excel: $($_.Exception.Message)") }
}

# --- 1. fresh demo design ---------------------------------------------------------------------
Write-Host 'Rebuilding the demo design ...' -ForegroundColor DarkGray
Remove-Item Env:ZPCBSPEC_ROOT, Env:ZPCBSPEC_TEST_MODE -ErrorAction SilentlyContinue
$env:ZPCBSPEC_ICONS = Join-Path $repo 'PCBSpec\ui\icons'
$demo = New-PcbDemoDesign -Reset
Write-Host "Demo design: $(Split-Path $demo.Project -Leaf)" -ForegroundColor DarkGray

# --- 2. backdrop + recorder -------------------------------------------------------------------
$backdrop = New-Object System.Windows.Window -Property @{
    WindowStyle = 'None'; ResizeMode = 'NoResize'; ShowInTaskbar = $false; ShowActivated = $false
    Left = $global:ZShow.Left; Top = $global:ZShow.Top; Width = $global:ZShow.Width; Height = $global:ZShow.Height
    Background = (New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromRgb(0xE9, 0xED, 0xF1)))
}
# Every window stays above anything else on the screen while recording: the backdrop and, as
# soon as they load, the tool's own windows (a window of another program must never show).
$global:ZShow.Backdrop = $backdrop
[System.Windows.EventManager]::RegisterClassHandler([System.Windows.Window], [System.Windows.FrameworkElement]::LoadedEvent,
    [System.Windows.RoutedEventHandler] { param($sender, $e) if ($global:ZShow.Recording) { $sender.Topmost = $true } })
$global:ZShow.Recording = $true
$backdrop.Topmost = $true
$backdrop.Show()
[System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([action] { }, [System.Windows.Threading.DispatcherPriority]::Background)   # render it now
$scale = Get-ShowScale
$area = @{ X = [int]($global:ZShow.Left * $scale); Y = [int]($global:ZShow.Top * $scale); W = [int]($global:ZShow.Width * $scale); H = [int]($global:ZShow.Height * $scale) }
$area.W -= $area.W % 2; $area.H -= $area.H % 2
[void][ShowcaseNative]::SetCursorPos($area.X + $area.W - 40, $area.Y + $area.H - 40)

$take = Join-Path $out 'take.mp4'
$psi = New-Object System.Diagnostics.ProcessStartInfo 'ffmpeg'
$psi.Arguments = "-y -loglevel error -f gdigrab -framerate 30 -draw_mouse 1 -offset_x $($area.X) -offset_y $($area.Y) -video_size $($area.W)x$($area.H) -i desktop -c:v libx264 -preset veryfast -crf 16 -pix_fmt yuv420p `"$take`""
$psi.UseShellExecute = $false; $psi.RedirectStandardInput = $true; $psi.CreateNoWindow = $true
$ffmpeg = [System.Diagnostics.Process]::Start($psi)
Start-Sleep -Milliseconds 800                                  # gdigrab is running
$global:ZShow.T0 = Get-Date

# --- 3. the storyboard ------------------------------------------------------------------------
$H = $global:ZShow.Hold
$steps = @(
    @{ Name = 'main'; Kind = 'Main'; When = $global:ZScanDone; Do = {
            param($w)
            Assert-ShowPrivate $w; Add-ShowCue 'main'; Save-UiScreenshot $w '01_main'
            $global:ZShow.Data.cards = [ordered]@{}
            foreach ($card in 'Pcb', 'Flex', 'Overmold') {
                $texts = @(Find-UiDescendant -Root $w.FindName("pill$card") -Type ([System.Windows.Controls.TextBlock]) | ForEach-Object Text | Where-Object { $_ -match '\w' })
                $global:ZShow.Data.cards[$card] = $texts -join ' '
            }
        }
    },
    @{ Name = 'point PCB card'; Kind = 'Main'; When = { Test-ShowHold $global:ZShow.Hold.Main }; Do = { param($w) Move-ShowPointer $w.FindName('cardPcb') } },
    @{ Name = 'click PCB card'; Kind = 'Main'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = { param($w) Add-ShowCue 'click_pcb'; Invoke-UiClick $w 'cardPcb' } },
    @{ Name = 'update dialog'; Kind = 'UpdateDialog'; Do = {
            param($w)
            Assert-ShowPrivate $w; Add-ShowCue 'update'; Save-UiScreenshot $w '02_update'
            $global:ZShow.Data.versions = [ordered]@{ project = $w.FindName('txtVerOld').Text; template = $w.FindName('txtVerNew').Text }
        }
    },
    @{ Name = 'point carry over'; Kind = 'UpdateDialog'; When = { Test-ShowHold $global:ZShow.Hold.Update }; Do = { param($w) Move-ShowPointer $w.FindName('btnCarryOver') } },
    @{ Name = 'click carry over'; Kind = 'UpdateDialog'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = { param($w) Add-ShowCue 'click_carry_over'; Invoke-UiClick $w 'btnCarryOver' } },
    @{ Name = 'preview'; Kind = 'AutofillConsent'; Do = {
            param($w)
            Assert-ShowPrivate $w; Add-ShowCue 'preview'; Save-UiScreenshot $w '03_preview'
            $global:ZShow.Data.preview = [ordered]@{ text = $w.FindName('txtPreview').Text; note = $w.FindName('txtPreviewNote').Text }
        }
    },
    @{ Name = 'point agree'; Kind = 'AutofillConsent'; When = { Test-ShowHold $global:ZShow.Hold.Preview }; Do = { param($w) Move-ShowPointer $w.FindName('chkAgree') } },
    @{ Name = 'agree'; Kind = 'AutofillConsent'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = { param($w) $w.FindName('chkAgree').IsChecked = $true } },
    @{ Name = 'point start'; Kind = 'AutofillConsent'; When = { Test-ShowHold 0.6 }; Do = { param($w) Move-ShowPointer $w.FindName('btnStart') } },
    @{ Name = 'click start'; Kind = 'AutofillConsent'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = { param($w) Add-ShowCue 'start'; Invoke-UiClick $w 'btnStart' } },
    @{ Name = 'report'; Kind = 'Report'; Do = {
            param($w)
            Assert-ShowPrivate $w; Add-ShowCue 'report'; Save-UiScreenshot $w '04_report'
            # the real carry-over result of this take, for the video's "Under the hood" panel
            $result = @($w.Resources['PcbContext'].Run.Result | Where-Object { $_ })
            $pick = { param($r) [ordered]@{ status = $r.Status; field = $r.Caption; key = $r.Key; item_code = $r.ItemCode; old_cell = $r.OldAddress; new_cell = $r.NewAddress; old_value = $r.OldValue; reason = $r.Reason; options = @($r.Options) } }
            $global:ZShow.Data.summary = Get-PcbCarryOverSummary -Result $result
            $global:ZShow.Data.needs_review = @($result | Where-Object Status -eq 'NeedsReview' | ForEach-Object { & $pick $_ })
            $global:ZShow.Data.moved = @($result | Where-Object { $_.Status -eq 'Copied' -and $_.OldAddress -ne $_.NewAddress } | Select-Object -First 3 | ForEach-Object { & $pick $_ })
            $global:ZShow.Data.new_fields = @($result | Where-Object Status -eq 'NewField' | ForEach-Object { & $pick $_ })
            $global:ZShow.Data.removed = @($result | Where-Object Status -eq 'Removed' | ForEach-Object { & $pick $_ })
            $global:ZShow.Data.backup = Split-Path $w.Resources['PcbContext'].Run.Backup -Leaf
        }
    },
    @{ Name = 'point show in Excel'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.Report }; Do = {
            param($w)
            # the value the new version refused: the most telling field to show in Excel
            $buttons = @(Find-UiDescendant -Root $w.FindName('lstFields') -Type ([System.Windows.Controls.Button]) | Where-Object { $_.Tag })
            $global:ZShow.ShowButton = @($buttons | Where-Object { "$($_.DataContext.FieldText)" -match '^Surface finish' }) + $buttons | Select-Object -First 1
            Move-ShowPointer $global:ZShow.ShowButton
        }
    },
    @{ Name = 'click show in Excel'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = {
            param($w)
            Add-ShowCue 'click_show_in_excel'
            $global:ZShow.ShowButton.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        }
    },
    @{ Name = 'excel'; Kind = 'Report'; When = { [bool](Get-ExcelWindow) }; Do = {
            param($w)
            $xl = Get-ExcelWindow
            if ($xl.MainWindowTitle -match '[A-Za-z]:\\') { throw "Excel title shows a path: $($xl.MainWindowTitle)" }
            Set-ExcelPlacement $xl
            Add-ShowCue 'excel'
        }
    },
    @{ Name = 'close Excel'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.Excel }; Do = {
            param($w)
            Close-ShowExcel
            $w.Activate() | Out-Null
            Add-ShowCue 'excel_closed'
        }
    },
    @{ Name = 'point all changes'; Kind = 'Report'; When = { Test-ShowHold 1.2 }; Do = { param($w) Move-ShowPointer $w.FindName('rbAll') } },
    @{ Name = 'all changes'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = {
            param($w)
            $w.FindName('rbAll').IsChecked = $true
            Add-ShowCue 'all_changes'
        }
    },
    @{ Name = 'shot all'; Kind = 'Report'; When = { Test-ShowHold 0.5 }; Do = { param($w) Assert-ShowPrivate $w; Save-UiScreenshot $w '05_report_all' } },
    @{ Name = 'point done'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.All }; Do = { param($w) Move-ShowPointer $w.FindName('btnDone') } },
    # after the update the tool hands the files to Excel and exits: Done ends the take
    @{ Name = 'click done'; Kind = 'Report'; When = { Test-ShowHold $global:ZShow.Hold.Glide }; Do = { param($w) Add-ShowCue 'done'; Invoke-UiClick $w 'btnDone' } }
)

try {
    $robot = Invoke-Tool -Steps $steps
}
finally {
    Start-Sleep -Milliseconds 300
    $ffmpeg.StandardInput.Write('q'); $ffmpeg.StandardInput.Close()
    $global:ZShow.Recording = $false
    if (-not $ffmpeg.WaitForExit(20000)) { $ffmpeg.Kill() }
    $backdrop.Close()
    if (Get-ExcelWindow) { Close-ShowExcel }
}

# --- 4. results --------------------------------------------------------------------------------
$errors = @($robot.Errors) + @($global:ZShow.Errors)
$info = [ordered]@{
    pace   = $Pace
    area   = $area
    scale  = $scale
    steps  = $robot.Done.Count
    errors = $errors
    cues   = $global:ZShow.Cues
    data   = $global:ZShow.Data
}
[IO.File]::WriteAllText((Join-Path $out 'cues.json'), ($info | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
if ($errors) { Write-Host "Take FAILED:`n  $($errors -join "`n  ")" -ForegroundColor Red; exit 1 }
Write-Host "Take OK: $take ($($robot.Done.Count) steps, $([int]($global:ZShow.Cues[-1].ms / 1000)) s)" -ForegroundColor Green
if (-not $KeepDemo) { New-PcbDemoDesign -Reset | Out-Null }    # leave the demo at its start scenario
