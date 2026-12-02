# Test helpers for the PCB Spec tool (dot-sourced by the *.Tests.ps1 files)
# Version: 2.0.0
# History:
# 2026-11-30 v1.1.0 - Initial version: sandbox, old-version fixture, UI robot, screenshots.
# 2026-11-30 v1.2.0 - [UI-8] fixtures from tools\New-PcbDemoDesign.ps1; Invoke-Tool without -Project = demo mode.
# 2026-11-30 v1.2.0 - [UI] windows identified by Tag, UI Automation invoke, card states, client-area screenshots, exit watchdog.
# 2026-11-30 v2.0.0 - [RS-10] imports the PCBSpec module; fixtures are module functions (New-PcbDemoProjectFile,
#                     Set-PcbWorkbookValue); card controls renamed (pillPcb ...).

$script:RepoRoot = Split-Path $PSScriptRoot -Parent
$global:ZTestOutputDir = Join-Path $PSScriptRoot 'output'
Import-Module (Join-Path $script:RepoRoot 'PCBSpec\PCBSpec.psd1') -Force

function New-TestSandbox {
    <#
    .SYNOPSIS
    Creates an isolated Userware folder (copies of the 3 templates) and an empty project,
    and points the tool at them through ZPCBSPEC_ROOT / ZPCBSPEC_ICONS / ZPCBSPEC_TEST_MODE.
    #>
    param([Parameter(Mandatory)][string]$Root, [string]$ProjectName = 'TESTPRJ')
    $userware = Join-Path $Root 'Userware\ZPCBSpec'
    $project = Join-Path $Root "Prj\$ProjectName"
    $specDir = Join-Path $project 'job\SV\App\PCBSpec'
    New-Item -ItemType Directory -Path $userware, $specDir -Force | Out-Null
    foreach ($t in 'TD4PCB.xlsx', 'TD4FPC.xlsx', 'TD4PCB-Overmold.xlsx') {
        Copy-Item (Join-Path $script:RepoRoot $t) $userware
    }
    $env:ZPCBSPEC_ROOT = $userware
    $env:ZPCBSPEC_ICONS = Join-Path $Root 'no-icons'   # icons missing on purpose
    $env:ZPCBSPEC_TEST_MODE = '1'
    $global:ZPCBSpecTestLog = New-Object System.Collections.ArrayList
    [PSCustomObject]@{
        Root     = $Root
        Userware = $userware
        Project  = $project
        SpecDir  = $specDir
        Log      = Join-Path $specDir 'ZPCBSpec_TD4PCB.xml'
    }
}

function Remove-TestSandboxEnv {
    Remove-Item Env:ZPCBSPEC_ROOT, Env:ZPCBSPEC_ICONS, Env:ZPCBSPEC_TEST_MODE -ErrorAction SilentlyContinue
}

function New-OldTD4PCB {
    <# .SYNOPSIS Old-version TD4PCB fixture (2023/01a + sample entries). See New-PcbDemoProjectFile. #>
    param([Parameter(Mandatory)][string]$Template, [Parameter(Mandatory)][string]$Destination)
    New-PcbDemoProjectFile -Template $Template -Destination $Destination
}

function Get-CellInfo {
    <#
    .SYNOPSIS
    Reads cells of the first sheet (value, formula flag) plus the version cell.
    #>
    param([Parameter(Mandatory)][string]$Path, [string[]]$Cells)
    $xl = New-PcbExcel
    try {
        $wb = $xl.App.Workbooks.Open($Path, 0, $true)
        $ws = $wb.Sheets.Item(1)
        $info = @{
            Version   = [string]$wb.Sheets.Item('Hilfen').Range('B1').Value2
            Protected = [bool]$ws.ProtectContents
        }
        foreach ($c in $Cells) {
            $r = $ws.Range($c)
            $info[$c] = [PSCustomObject]@{ Value = $r.Value2; HasFormula = [bool]$r.HasFormula; Formula = [string]$r.Formula }
        }
        $wb.Close($false)
        return $info
    }
    finally { Close-PcbExcel $xl }
}

function Get-ExcelPids { @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id) }

function Set-TestVersion {
    <# .SYNOPSIS Writes a version string into a workbook cell. See Set-PcbWorkbookValue. #>
    param([Parameter(Mandatory)][string]$Path, [string]$Sheet, [string]$Cell, [string]$Value)
    Set-PcbWorkbookValue -Path $Path -Sheet $Sheet -Cell $Cell -Value $Value
}

function Invoke-Tool {
    <#
    .SYNOPSIS
    Runs the real tool (ZPCBSpec_TD4PCB.ps1) for a project while the robot drives it.
    .OUTPUTS
    The robot state (Done, Errors, Shots).
    #>
    param([string]$Project, [Parameter(Mandatory)][object[]]$Steps)
    $repo = Split-Path $PSScriptRoot -Parent
    Start-UiRobot -Steps $Steps
    # no -Project = demo mode ([UI-8])
    try { if ($Project) { & "$repo\ZPCBSpec_TD4PCB.ps1" -Project $Project } else { & "$repo\ZPCBSpec_TD4PCB.ps1" } }
    finally { Stop-UiRobot }
    return $global:ZRobot
}

#region UI robot ---------------------------------------------------------------
# Drives the REAL windows of the tool: a DispatcherTimer runs on the WPF thread while
# the tool's ShowDialog loops are active, finds the visible windows, takes screenshots
# and raises clicks. Actions are posted with BeginInvoke so the timer keeps ticking
# while the action opens a modal window.

function global:Get-UiWindows {
    $wins = foreach ($src in [System.Windows.PresentationSource]::CurrentSources) {
        if ($src.RootVisual -is [System.Windows.Window] -and $src.RootVisual.IsVisible) { $src.RootVisual }
    }
    @($wins)
}

function global:Get-UiWindowKind {
    # every window declares its kind in Tag (Main, AddToProject, UpdateDialog,
    # AutofillConsent, Progress, Result / Report, Message)
    param($Window)
    if ($Window.Tag) { return [string]$Window.Tag }
    return 'Unknown'
}

function global:Invoke-UiAutomation {
    <#
    .SYNOPSIS
    Activates a button through UI Automation (the path used by keyboard and screen readers).
    #>
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)][string]$Name)
    $el = $Window.FindName($Name)
    if (-not $el.Focusable -or -not $el.IsTabStop) { throw "'$Name' cannot be reached with the keyboard" }
    $peer = [System.Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($el)
    $peer.GetPattern([System.Windows.Automation.Peers.PatternInterface]::Invoke).Invoke()
}

function global:Invoke-UiToggle {
    <#
    .SYNOPSIS
    Flips a toggle (CheckBox / switch) through UI Automation, as Space or a screen reader does.
    #>
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)][string]$Name)
    $el = $Window.FindName($Name)
    if (-not $el.Focusable -or -not $el.IsTabStop) { throw "'$Name' cannot be reached with the keyboard" }
    $peer = [System.Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($el)
    $peer.GetPattern([System.Windows.Automation.Peers.PatternInterface]::Toggle).Toggle()
}

function global:Find-UiDescendant {
    <#
    .SYNOPSIS
    All elements of a type below a WPF element (visual tree), e.g. the buttons of a list.
    #>
    param([Parameter(Mandatory)]$Root, [Parameter(Mandatory)][type]$Type)
    $count = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root)
    for ($i = 0; $i -lt $count; $i++) {
        $child = [System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)
        if ($child -is $Type) { $child }
        Find-UiDescendant -Root $child -Type $Type
    }
}

function global:Get-UiCardStates {
    # pill state of every data sheet card (Loading, Current, Outdated, Missing, ...)
    param($Window)
    $h = @{}; foreach ($c in 'Pcb', 'Flex', 'Overmold') { $h[$c.ToLower()] = [string]$Window.FindName("pill$c").Tag }; $h
}

function global:Find-UiWindow {
    param([string]$Kind)
    Get-UiWindows | Where-Object { (Get-UiWindowKind $_) -eq $Kind } | Select-Object -First 1
}

function global:Save-UiScreenshot {
    <#
    .SYNOPSIS
    Renders a WPF window to PNG (no screen capture needed).
    #>
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)][string]$Name)
    if (-not (Test-Path $global:ZTestOutputDir)) { New-Item -ItemType Directory $global:ZTestOutputDir | Out-Null }
    $Window.UpdateLayout()
    # render the client area (content + its margin) on the window background
    $c = $Window.Content
    $w = [int][Math]::Max(1, $c.ActualWidth + $c.Margin.Left + $c.Margin.Right)
    $h = [int][Math]::Max(1, $c.ActualHeight + $c.Margin.Top + $c.Margin.Bottom)
    $bmp = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bg = New-Object System.Windows.Media.DrawingVisual
    $dc = $bg.RenderOpen(); $dc.DrawRectangle($Window.Background, $null, (New-Object System.Windows.Rect 0, 0, $w, $h)); $dc.Close()
    $bmp.Render($bg); $bmp.Render($c)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $path = Join-Path $global:ZTestOutputDir "$Name.png"
    $fs = [IO.File]::Create($path)
    try { $enc.Save($fs) } finally { $fs.Close() }
    [void]$global:ZRobot.Shots.Add($path)
}

function global:Invoke-UiClick {
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)][string]$Name)
    $el = $Window.FindName($Name)
    if (-not $el) { throw "Control '$Name' not found" }
    if ($el -is [System.Windows.Controls.Primitives.ButtonBase]) {
        if (-not $el.IsEnabled) { throw "Button '$Name' is disabled" }
        $el.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
    }
    else {
        # StackPanel "buttons" of the main window react to MouseLeftButtonUp
        $e = New-Object System.Windows.Input.MouseButtonEventArgs ([System.Windows.Input.Mouse]::PrimaryDevice, 0, [System.Windows.Input.MouseButton]::Left)
        $e.RoutedEvent = [System.Windows.UIElement]::MouseLeftButtonUpEvent
        $el.RaiseEvent($e)
    }
}

function global:Start-UiRobot {
    <#
    .SYNOPSIS
    Starts the robot with a list of steps @{ Name; Kind; Do = { param($win) ... } }.
    A step waits until a visible window of that Kind exists, then runs Do on it.
    #>
    param([Parameter(Mandatory)][object[]]$Steps, [int]$IntervalMs = 400, [int]$StepTimeoutSec = 120)
    $global:ZRobot = @{
        Steps = $Steps; Index = 0; StepStart = Get-Date; Timeout = $StepTimeoutSec
        Errors = New-Object System.Collections.ArrayList
        Shots = New-Object System.Collections.ArrayList
        Done = New-Object System.Collections.ArrayList
        Pending = $null
    }
    $t = New-Object System.Windows.Threading.DispatcherTimer
    $t.Interval = [TimeSpan]::FromMilliseconds($IntervalMs)
    $t.Add_Tick({ Invoke-UiRobotTick })
    $global:ZRobot.Timer = $t
    $t.Start()
}

function global:Invoke-UiRobotTick {
    $r = $global:ZRobot
    if ($r.Pending) { return }
    if ($r.Index -ge $r.Steps.Count) {
        # watchdog: the tool must exit after the last step; a stuck modal loop (hidden
        # dialog) would otherwise hang the test run forever
        if (-not $r.DoneAt) { $r.DoneAt = Get-Date }
        elseif (((Get-Date) - $r.DoneAt).TotalSeconds -gt 60) {
            [void]$r.Errors.Add('Tool did not exit within 60 s after the last step (modal loop still running)')
            $r.Timer.Stop()
            [System.Windows.Threading.Dispatcher]::ExitAllFrames()
        }
        return
    }
    $step = $r.Steps[$r.Index]
    $win = Find-UiWindow -Kind $step.Kind
    # optional extra condition, e.g. "main window, but only once the dialog is gone"
    if ($win -and $step.When -and -not (& $step.When $win)) { $win = $null }
    if (-not $win) {
        if (((Get-Date) - $r.StepStart).TotalSeconds -gt $r.Timeout) {
            [void]$r.Errors.Add("Timeout waiting for '$($step.Kind)' window at step '$($step.Name)'")
            $r.Index = $r.Steps.Count
            Stop-UiAll
        }
        return
    }
    $r.Index++
    $r.StepStart = Get-Date
    $r.Pending = @{ Step = $step; Win = $win }
    [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [System.Windows.Threading.DispatcherPriority]::Normal,
        [action] {
            $p = $global:ZRobot.Pending
            $global:ZRobot.Pending = $null
            try {
                & $p.Step.Do $p.Win
                [void]$global:ZRobot.Done.Add($p.Step.Name)
            }
            catch {
                [void]$global:ZRobot.Errors.Add("Step '$($p.Step.Name)': $($_.Exception.Message)")
                Stop-UiAll
            }
        })
}

function global:Stop-UiAll {
    # Emergency stop: hide every window so all ShowDialog calls return
    foreach ($w in Get-UiWindows) { try { $w.Visibility = 'Hidden' } catch { } }
}

function global:Stop-UiRobot {
    if ($global:ZRobot -and $global:ZRobot.Timer) { $global:ZRobot.Timer.Stop() }
}
#endregion
