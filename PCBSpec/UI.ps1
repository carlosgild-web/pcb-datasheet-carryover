# PCB Spec module - user interface
# Description: XAML loader, message dialog, main window, dialogs and the action
#              orchestrator. Dialogs only ask (they return the user's choice);
#              Invoke-PcbDataSheet and Invoke-PcbCarryOver perform the actions.
# Version: 2.1.0
# History:
##########################################################
#
# 2025-Feb-07 Carlos Gildardo Velazquez Hurtado
# - Initial version (ZPCBSpec_TD4PCB.ps1, ZPCBSpec_ValidateFileVersion.ps1,
#   ConfirmWindow.ps1, CopyFromPreviousExcel_Basic.ps1).
#
# 2026-11-30 v1.1.0 / v1.2.0
# - Bug sweep (H1-H6, M1-M10, L1-L4) and UI renewal (UI-1 .. UI-9).
#
# 2026-11-30 v2.0.0
# - [RS-5] The four GUI scripts become functions of this file. No more dot-sourced
#   scripts sharing $PCBSpecData / $zPCB_Spec / var_* variables.
# - [RS-6] Import-PcbXaml returns { Window; Controls } (no generated var_* variables).
# - [RS-7] Dialogs return the user's choice; one orchestrator acts. The consent dialog
#   is created fresh for each use, which removes the hidden-modal-loop workaround
#   (v1.2.0) and the double-handler risk of H5 by design.
# - [RS-8] Handlers keep their data on their own window (Resources) or timer (Tag)
#   instead of depending on variables of the function that created them.
# - [RS-9] The window icon is loaded into memory (OnLoad) - v1.2.0 kept app.ico locked
#   while the tool was open.
# - [CO-4] Consent dialog shows the preview; [CO-7] report window (New-PcbReportWindow) with
#   To check / All changes and Show in Excel replaces the result dialog; [CO-8] HTML report.
#
# 2026-12-02 v2.1.0
# - [GH-4] Example design name is the demo design, not a real project number.
#
##########################################################

# Module state of the main window (one main window per process)
$script:MainUi = $null          # { Window; Controls } of the main window
$script:Project = $null         # design folder
$script:Scan = $null            # running / last background status scan
$script:SheetStatus = $null     # results of the last finished scan
$script:RescanPending = $false
$script:SyncingToggle = $false
$script:ScanTimer = $null

#region XAML and common UI helpers -----------------------------------------------------------

function Import-PcbXaml {
    <#
    .SYNOPSIS
    Loads a window from PCBSpec\ui\<Name>.xaml, themed and with its icon.
    .DESCRIPTION
    [RS-6] Returns @{ Window = <Window>; Controls = @{ <x:Name> = <control> } }.
    [UI-1] Theme.xaml is merged into the window (windows use DynamicResource).
    [RS-9] The window icon is decoded into memory, so app.ico is not kept open.
    .EXAMPLE
    $ui = Import-PcbXaml -Name 'UpdateDialog'; $ui.Controls.btnClose.Content
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, $Config = (Get-PcbConfig))
    $path = Join-Path $Config.UiDir "$Name.xaml"
    $text = Get-Content -LiteralPath $path -Raw
    # x:Class / mc:Ignorable are designer-only attributes that XamlReader cannot load
    $text = $text -replace '\s+x:Class="[^"]*"', '' -replace '\s+mc:Ignorable="[^"]*"', ''
    $window = [Windows.Markup.XamlReader]::Parse($text)

    if (Test-Path -LiteralPath $Config.ThemePath) {
        [void]$window.Resources.MergedDictionaries.Add([Windows.Markup.XamlReader]::Parse((Get-Content -LiteralPath $Config.ThemePath -Raw)))
    }
    $icon = New-PcbBitmap -Path ($Config.IconDir + 'app.ico')
    if ($icon) { $window.Icon = $icon }

    $controls = @{}
    foreach ($match in [regex]::Matches($text, 'x:Name="([A-Za-z][A-Za-z0-9]*)"')) {
        $controlName = $match.Groups[1].Value
        if ($controlName -like 'PART_*') { continue }
        $control = $window.FindName($controlName)
        if ($control) { $controls[$controlName] = $control }
    }
    [PSCustomObject]@{ Window = $window; Controls = $controls }
}

function New-PcbBitmap {
    <#
    .SYNOPSIS
    Loads an image file fully into memory (the file is not kept locked). $null if missing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $bitmap = New-Object System.Windows.Media.Imaging.BitmapImage
    $bitmap.BeginInit()
    $bitmap.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    $bitmap.UriSource = [Uri]$Path
    $bitmap.EndInit()
    $bitmap.Freeze()
    return $bitmap
}

function Set-PcbImage {
    <#
    .SYNOPSIS
    Shows an icon of the icon folder in an Image control. Returns $true when it exists.
    .DESCRIPTION
    [UI-3] The caller hides its fallback glyph when this returns $true.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Image, [Parameter(Mandatory)][string]$IconName, $Config = (Get-PcbConfig))
    $bitmap = New-PcbBitmap -Path ($Config.IconDir + $IconName)
    if (-not $bitmap) { return $false }
    $Image.Source = $bitmap
    return $true
}

function Complete-PcbDialog {
    <#
    .SYNOPSIS
    Button handler helper: stores a result on the button's window and closes it.
    .DESCRIPTION
    [RS-8] The result is read back with Get-PcbDialogResult after ShowDialog returns.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Source, $Value)
    $window = [System.Windows.Window]::GetWindow($Source)
    $window.Resources['PcbResult'] = $Value
    $window.Close()
}

function Get-PcbDialogResult {
    <#
    .SYNOPSIS
    The value stored by Complete-PcbDialog, or $null (closed with X / Cancel).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window)
    if ($Window.Resources.Contains('PcbResult')) { return $Window.Resources['PcbResult'] }
    return $null
}

function Set-PcbDialogOwner {
    <#
    .SYNOPSIS
    Centers a dialog on the main window when it is open.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, $Owner)
    if (-not $Owner -and $script:MainUi -and $script:MainUi.Window.IsVisible) { $Owner = $script:MainUi.Window }
    if ($Owner) { $Window.Owner = $Owner; $Window.WindowStartupLocation = 'CenterOwner' }
    else { $Window.WindowStartupLocation = 'CenterScreen' }
}

#endregion

#region Messages ----------------------------------------------------------------------------

function New-PcbMessageDialog {
    <#
    .SYNOPSIS
    Builds (does not show) the themed message dialog.
    .DESCRIPTION
    [UI-6] Replaces System.Windows.MessageBox. After ShowDialog, Get-PcbDialogResult
    returns the MessageBoxResult; the default (X) is the No/Cancel answer, or OK.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Text,
        [string]$Title = 'PCB Spec',
        [System.Windows.MessageBoxButton]$Buttons = 'OK',
        [System.Windows.MessageBoxImage]$Icon = 'Information'
    )
    $ui = Import-PcbXaml -Name 'MessageDialog'
    $c = $ui.Controls
    $ui.Window.Title = $Title
    $c.txtTitle.Text = $Title
    $c.txtMessage.Text = $Text
    $look = @{
        'Error'       = @(0xEA39, 'ErrorBrush', 'ErrorBgBrush')
        'Hand'        = @(0xEA39, 'ErrorBrush', 'ErrorBgBrush')
        'Stop'        = @(0xEA39, 'ErrorBrush', 'ErrorBgBrush')
        'Warning'     = @(0xE7BA, 'WarningBrush', 'WarningBgBrush')
        'Exclamation' = @(0xE7BA, 'WarningBrush', 'WarningBgBrush')
        'Question'    = @(0xE9CE, 'AccentBrush', 'AccentSubtleBrush')
    }[[string]$Icon]
    if (-not $look) { $look = @(0xE946, 'AccentBrush', 'AccentSubtleBrush') }
    $c.glyphIcon.Text = [string][char]$look[0]
    $c.glyphIcon.Foreground = $ui.Window.TryFindResource($look[1])
    $c.bdIcon.Background = $ui.Window.TryFindResource($look[2])

    switch ([string]$Buttons) {
        'YesNo' { $primary = 'Yes'; $secondary = 'No' }
        'YesNoCancel' { $primary = 'Yes'; $secondary = 'No' }
        'OKCancel' { $primary = 'OK'; $secondary = 'Cancel' }
        default { $primary = 'OK'; $secondary = $null }
    }
    $c.btnPrimary.Content = $primary
    $c.btnPrimary.Tag = [System.Windows.MessageBoxResult]$primary
    $ui.Window.Resources['PcbResult'] = if ($secondary) { [System.Windows.MessageBoxResult]$secondary } else { [System.Windows.MessageBoxResult]$primary }
    if ($secondary) {
        $c.btnSecondary.Content = $secondary
        $c.btnSecondary.Tag = [System.Windows.MessageBoxResult]$secondary
        $c.btnSecondary.Visibility = 'Visible'
        $c.btnSecondary.IsCancel = $true
    }
    else { $c.btnPrimary.IsCancel = $true }
    $answer = { param($source) Complete-PcbDialog -Source $source -Value $source.Tag }
    $c.btnPrimary.Add_Click($answer)
    $c.btnSecondary.Add_Click($answer)
    return $ui.Window
}

function Show-PcbMessage {
    <#
    .SYNOPSIS
    Shows a themed message (recorded instead in test mode). Returns the MessageBoxResult.
    .DESCRIPTION
    [L3] The only way the tool reports something to the user.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Text,
        [string]$Title = 'PCB Spec',
        [System.Windows.MessageBoxButton]$Buttons = 'OK',
        [System.Windows.MessageBoxImage]$Icon = 'Information',
        [System.Windows.MessageBoxResult]$TestAnswer = 'OK'
    )
    if (Test-PcbTestMode) {
        Add-PcbTestLog -Kind 'Message' -Data "$Title | $Text"
        return $TestAnswer
    }
    try { $window = New-PcbMessageDialog -Text $Text -Title $Title -Buttons $Buttons -Icon $Icon }
    catch { return [System.Windows.MessageBox]::Show($Text, $Title, $Buttons, $Icon) }
    [void]$window.ShowDialog()
    return Get-PcbDialogResult -Window $window
}

#endregion

#region Main window -------------------------------------------------------------------------

function Start-PcbSpec {
    <#
    .SYNOPSIS
    Shows the PCB Spec main window for a design (blocks until it is closed).
    .DESCRIPTION
    [UI-8] Without -Project the demo design (sandbox\) opens, with its own template folder.
    .EXAMPLE
    Start-PcbSpec -Project 'C:\CAx\Prj\Zuken\DEMO_PCB_CTRL_V01'
    #>
    [CmdletBinding()]
    param([string]$Project)
    $demoMode = [string]::IsNullOrWhiteSpace($Project)
    if ($demoMode) {
        $demo = New-PcbDemoDesign
        $Project = $demo.Project
        if (-not $env:ZPCBSPEC_ROOT) { $env:ZPCBSPEC_ROOT = $demo.Userware }   # this process only
    }
    $config = Get-PcbConfig
    $script:Project = $Project
    $script:MainUi = Import-PcbXaml -Name 'MainWindow' -Config $config
    $window = $script:MainUi.Window
    $c = $script:MainUi.Controls

    $window.Title = "PCB Spec v$script:ToolVersion"
    $c.txtVersion.Text = "v$script:ToolVersion"
    $c.txtProject.Text = Split-Path $Project -Leaf
    if ($demoMode) { $c.bdDemo.Visibility = 'Visible' }

    # [UI-3] icons, glyph as fallback
    [void](Set-PcbImage -Image $c.imgApp -IconName 'app.png' -Config $config)
    foreach ($info in $config.Templates.Values) {
        if (Set-PcbImage -Image $c["img$($info.Card)"] -IconName $info.Icon -Config $config) { $c["glyph$($info.Card)"].Visibility = 'Collapsed' }
    }

    $projectExists = Test-Path -LiteralPath $Project
    if (-not $projectExists) {
        # [UI-8] say so instead of misleading card states; cards would create folders
        $c.txtWarning.Text = "Design folder not found: $Project`nCheck the -Project path. Data sheets can't be added to a design that doesn't exist."
        $c.bdWarning.Visibility = 'Visible'
        foreach ($info in $config.Templates.Values) { $c["card$($info.Card)"].IsEnabled = $false }
        $c.tglReminders.IsEnabled = $false
    }

    # Handlers only call module functions (state is in $script:MainUi / $script:Project)
    $c.btnOpenFolder.Add_Click({ Open-PcbWorkFolder })
    $c.tglReminders.Add_Checked({ Set-PcbReminder -On $true })
    $c.tglReminders.Add_Unchecked({ Set-PcbReminder -On $false })
    foreach ($dataSheet in $config.Templates.Keys) {
        $card = $c["card$($config.Templates[$dataSheet].Card)"]
        $card.Tag = $dataSheet
        $card.Add_Click({ param($source) Invoke-PcbCard -DataSheet $source.Tag })
    }
    Update-PcbReminderState

    $script:ScanTimer = New-Object System.Windows.Threading.DispatcherTimer
    $script:ScanTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:ScanTimer.Add_Tick({ Receive-PcbProjectScan })
    if ($projectExists) { $window.Add_ContentRendered({ Start-PcbProjectScan }) }
    else {
        $noDesign = New-PcbPill 'NoDesign' 'Design folder not found' 0xE7BA 'WarningBrush' 'WarningBgBrush'
        foreach ($info in $config.Templates.Values) { Set-PcbCardUi -Card $info.Card -Pill $noDesign }
    }

    [void]$window.ShowDialog()

    # let a running scan finish (its hidden Excel must quit cleanly), then release it
    $script:ScanTimer.Stop()
    if ($script:Scan -and -not $script:Scan.Done) { [void](Wait-PcbStatusScan -Scan $script:Scan -TimeoutSec 60) }
    Stop-PcbStatusScan $script:Scan
    $script:Scan = $null
    $script:MainUi = $null
}

function Get-PcbMainLogFile {
    <#
    .SYNOPSIS
    The XML log of the open design.
    #>
    [CmdletBinding()]
    param()
    $config = Get-PcbConfig
    return $script:Project.TrimEnd('\') + '\' + $config.ProjectSubDir + $config.LogFileName
}

function Open-PcbWorkFolder {
    <#
    .SYNOPSIS
    Opens the design's PCBSpec folder in Explorer (or says it doesn't exist yet).
    #>
    [CmdletBinding()]
    param([string]$Folder = (Split-Path (Get-PcbMainLogFile) -Parent))
    if (Test-PcbTestMode) { Add-PcbTestLog -Kind 'OpenFolder' -Data $Folder; return }
    if (Test-Path -LiteralPath $Folder) { Start-Process explorer.exe -ArgumentList $Folder }
    else {
        Show-PcbMessage -Title 'No working folder' -Text "There is no working folder yet:`n$Folder`n`nIt is created when the first data sheet is added." | Out-Null
    }
}

function Set-PcbCardUi {
    <#
    .SYNOPSIS
    Shows a status pill (New-PcbPill / Get-PcbCardStatus) on a main window card.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Card, [Parameter(Mandatory)]$Pill, $Ui = $script:MainUi)
    $c = $Ui.Controls
    $foreground = $Ui.Window.TryFindResource($Pill.Foreground)
    $background = $Ui.Window.TryFindResource($Pill.Background)
    if ($background) { $c["pill$Card"].Background = $background }
    if ($foreground) { $c["pillGlyph$Card"].Foreground = $foreground; $c["pillText$Card"].Foreground = $foreground }
    $c["pillGlyph$Card"].Text = $Pill.Glyph
    $c["pillText$Card"].Text = $Pill.Text
    $c["pill$Card"].Tag = $Pill.State
    [System.Windows.Automation.AutomationProperties]::SetHelpText($c["card$Card"], $Pill.Text)
}

function Update-PcbReminderState {
    <#
    .SYNOPSIS
    Shows the update reminders state (read from the log every time, see M5).
    .DESCRIPTION
    [UI-9] On = all checked; Partial = On, but a sheet has "Don't remind me"; Off = off.
    #>
    [CmdletBinding()]
    param()
    $c = $script:MainUi.Controls
    $logFile = Get-PcbMainLogFile
    $state = Get-PcbReminderState -Path $logFile
    $script:SyncingToggle = $true          # setting IsChecked must not trigger Set-PcbReminder
    try { $c.tglReminders.IsChecked = ($state -ne 'Off') } finally { $script:SyncingToggle = $false }
    switch ($state) {
        'Off' { $c.txtReminders.Text = 'Off' }
        'Partial' {
            $count = Get-PcbSkipCount -Path $logFile
            $plural = if ($count -ne 1) { 's' } else { '' }
            $c.txtReminders.Text = "On  $([char]0x00B7)  off for $count data sheet$plural"   # 0x00B7 = middle dot
        }
        default { $c.txtReminders.Text = 'On' }
    }
    [System.Windows.Automation.AutomationProperties]::SetHelpText($c.tglReminders, "Update reminders: $($c.txtReminders.Text)")
}

function Set-PcbReminder {
    <#
    .SYNOPSIS
    Switch handler: update reminders On/Off for the open design.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][bool]$On)
    if ($script:SyncingToggle) { return }
    try { Set-PcbVersionCheck -Path (Get-PcbMainLogFile) -ProjectName (Split-Path $script:Project -Leaf) -On $On }
    catch {
        Show-PcbMessage -Title "Couldn't change update reminders" -Icon Error -Text "The setting could not be saved.`n`n$($_.Exception.Message)" | Out-Null
    }
    Update-PcbReminderState
    Start-PcbProjectScan
    if ($On) {
        Show-PcbMessage -Title 'Update reminders on' -Text 'Every data sheet is checked again. When a newer template is available, you will be asked whether to update.' | Out-Null
    }
    else {
        Show-PcbMessage -Title 'Update reminders off' -Text 'Data sheets now open directly, without checking for newer templates. Turn reminders back on at any time.' | Out-Null
    }
}

function Start-PcbProjectScan {
    <#
    .SYNOPSIS
    Starts the background status scan; a request during a scan is queued.
    #>
    [CmdletBinding()]
    param()
    if ($script:Scan -and -not $script:Scan.Done) { $script:RescanPending = $true; return }
    $script:RescanPending = $false
    Stop-PcbStatusScan $script:Scan
    $script:SheetStatus = $null
    Show-PcbCardStatus
    $script:Scan = Start-PcbStatusScan -Project $script:Project
    $script:ScanTimer.Start()
}

function Receive-PcbProjectScan {
    <#
    .SYNOPSIS
    Timer tick: shows the scan result on the cards when it is done.
    #>
    [CmdletBinding()]
    param()
    if (-not $script:Scan -or -not $script:Scan.Done) { return }
    $script:ScanTimer.Stop()
    if ($script:RescanPending) { Start-PcbProjectScan; return }
    $script:SheetStatus = $script:Scan.Results
    Show-PcbCardStatus
}

function Show-PcbCardStatus {
    <#
    .SYNOPSIS
    Updates every card from the last scan result ("Checking..." while scanning).
    #>
    [CmdletBinding()]
    param()
    $config = Get-PcbConfig
    foreach ($dataSheet in $config.Templates.Keys) {
        $status = if ($script:SheetStatus) { $script:SheetStatus[$dataSheet] } else { $null }
        Set-PcbCardUi -Card $config.Templates[$dataSheet].Card -Pill (Get-PcbCardStatus -Status $status)
    }
}

function Set-PcbMainBusy {
    <#
    .SYNOPSIS
    Shows ("Checking TD4PCB...") or hides (empty text) the main window busy overlay.
    #>
    [CmdletBinding()]
    param([string]$Text)
    if (-not $script:MainUi) { return }
    $c = $script:MainUi.Controls
    if ($Text) {
        $c.txtBusy.Text = $Text
        $c.grdBusy.Visibility = 'Visible'
        # paint the overlay before the (blocking) work starts
        [void]$script:MainUi.Window.Dispatcher.Invoke([action] {}, [System.Windows.Threading.DispatcherPriority]::Render)
    }
    else { $c.grdBusy.Visibility = 'Collapsed' }
}

function Close-PcbMainWindow {
    <#
    .SYNOPSIS
    Closes the main window (after an action that opened Excel for the user).
    #>
    [CmdletBinding()]
    param()
    if ($script:MainUi) { $script:MainUi.Window.Close() }
}

function Invoke-PcbCard {
    <#
    .SYNOPSIS
    Card handler: busy overlay, reuse the scan, run the data sheet action, refresh.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$DataSheet)
    Set-PcbMainBusy "Checking $((Get-PcbConfig).Templates[$DataSheet].Name)..."
    try {
        if ($script:Scan -and -not $script:Scan.Done) { [void](Wait-PcbStatusScan -Scan $script:Scan) }
        $cached = $null
        if ($script:Scan -and $script:Scan.Done -and $script:Scan.Results) { $cached = $script:Scan.Results[$DataSheet] }
        Invoke-PcbDataSheet -Project $script:Project -DataSheet $DataSheet -CachedStatus $cached
    }
    finally { Set-PcbMainBusy '' }
    # back in the main window (Cancel / Close / Keep): refresh what may have changed
    if ($script:MainUi -and $script:MainUi.Window.IsVisible) {
        Update-PcbReminderState
        Start-PcbProjectScan
    }
}

#endregion

#region Orchestrator: what happens when a data sheet is opened --------------------------------

function Invoke-PcbDataSheet {
    <#
    .SYNOPSIS
    Opens one data sheet of a design: decides (Get-PcbAction), asks (dialogs), acts.
    .DESCRIPTION
    [RS-7] Replaces ZPCBSpec_ValidateFileVersion.ps1 + ConfirmWindow.ps1.
    [UI-4] -CachedStatus (from the status scan) is reused when the project file has not
    changed since, so Excel is not read a second time.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Project, [Parameter(Mandatory)][string]$DataSheet, $CachedStatus)
    try {
        $sheet = New-PcbSheetContext -Project $Project -DataSheet $DataSheet
        $projectExists = Test-Path -LiteralPath $sheet.ProjectFile
        $templateExists = Test-Path -LiteralPath $sheet.TemplateFile
        $writeTime = if ($projectExists) { (Get-Item -LiteralPath $sheet.ProjectFile).LastWriteTimeUtc } else { $null }
        $cacheValid = $CachedStatus -and -not $CachedStatus.Error -and $CachedStatus.TemplateVersion -and
        ($CachedStatus.ProjectExists -eq $projectExists) -and ($CachedStatus.ProjectWriteTime -eq $writeTime)
        if ($cacheValid) {
            $sheet.ProjectVersion = $CachedStatus.ProjectVersion
            $sheet.TemplateVersion = $CachedStatus.TemplateVersion
            Add-PcbTestLog -Kind 'CacheUsed' -Data $DataSheet
        }
        else {
            $versions = Get-PcbFileVersion -Items @(
                [PSCustomObject]@{ Path = $sheet.ProjectFile; Info = $sheet.Info },
                [PSCustomObject]@{ Path = $sheet.TemplateFile; Info = $sheet.Info })
            $sheet.ProjectVersion = $versions[$sheet.ProjectFile]
            $sheet.TemplateVersion = $versions[$sheet.TemplateFile]
        }

        # creates the log / <Document> entry on first use (format unchanged since v1.0.0)
        [void](Get-PcbLog -Path $sheet.LogFile -ProjectName $sheet.ProjectName -DocumentId $DataSheet -TemplateVersion $sheet.TemplateVersion)
        $skipActive = Test-PcbSkipActive -LogFile $sheet.LogFile -DataSheet $DataSheet -TemplateVersion $sheet.TemplateVersion
        $action = Get-PcbAction -ProjectFileExists $projectExists -TemplateExists $templateExists `
            -ProjectVersion $sheet.ProjectVersion -TemplateVersion $sheet.TemplateVersion -SkipActive $skipActive
        Add-PcbTestLog -Kind 'Action' -Data $action
        Set-PcbMainBusy ''      # [UI-7] the dialog replaces the "Checking..." overlay

        switch ($action) {
            'TemplateMissing' {
                Show-PcbMessage -Title 'Template missing' -Icon Warning -Text "The template $($sheet.TemplateFile) was not found.`nPlease contact the tool administrator." | Out-Null
            }
            'CopyMissing' {
                if ((Show-PcbAddToProjectDialog -Sheet $sheet) -eq 'Add') {
                    Add-PcbDataSheet -Sheet $sheet
                    Close-PcbMainWindow
                }
            }
            'OfferUpdate' {
                $choice = Show-PcbUpdateDialog -Sheet $sheet
                switch ($choice.Choice) {
                    'CarryOver' { Close-PcbMainWindow; Invoke-PcbCarryOver -Sheet $sheet }
                    'NewOnly' { if (Update-PcbToNewTemplate -Sheet $sheet) { Close-PcbMainWindow } }
                    'Keep' {
                        # [H2] remember WHICH template version the user chose to skip
                        if ($choice.DontRemind) { Set-PcbSkip -Path $sheet.LogFile -DocumentId $DataSheet -Version $sheet.TemplateVersion }
                        Open-PcbWorkbook -Path $sheet.ProjectFile
                        Close-PcbMainWindow
                    }
                }
            }
            'OpenExisting' {
                Open-PcbWorkbook -Path $sheet.ProjectFile
                Close-PcbMainWindow
            }
        }
    }
    catch {
        Set-PcbMainBusy ''
        Show-PcbMessage -Title 'PCB Spec - error' -Icon Error -Text "Something went wrong:`n$($_.Exception.Message)" | Out-Null
    }
}

function Add-PcbDataSheet {
    <#
    .SYNOPSIS
    Copies the template into the design (creates the folder) and opens it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet)
    if (-not (Test-Path -LiteralPath $Sheet.WorkDir)) { New-Item -ItemType Directory -Path $Sheet.WorkDir -Force | Out-Null }
    Copy-Item -LiteralPath $Sheet.TemplateFile -Destination $Sheet.ProjectFile
    Add-PcbTestLog -Kind 'Copied' -Data $Sheet.ProjectFile
    Open-PcbWorkbook -Path $Sheet.ProjectFile
}

function Update-PcbToNewTemplate {
    <#
    .SYNOPSIS
    "Update, I'll fill it in myself": back up the file, install the template, open both.
    .DESCRIPTION
    [H1] Refuses (with a message) when the file is open in Excel; [H4] unique backup.
    .OUTPUTS
    [bool] $true when updated.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet)
    if (Test-PcbFileLocked -Path $Sheet.ProjectFile) {
        Show-PcbMessage -Title 'File in use' -Icon Warning -Text "$($Sheet.DataSheet) is open in Excel. Close it there, then try again." | Out-Null
        return $false
    }
    $backup = New-PcbBackupPath -Directory $Sheet.WorkDir -FileName $Sheet.DataSheet
    Copy-Item -LiteralPath $Sheet.ProjectFile -Destination $backup
    if (-not (Test-Path -LiteralPath $backup)) { throw "Backup $backup was not created. Your file was not changed." }
    Add-PcbTestLog -Kind 'Backup' -Data $backup
    Copy-Item -LiteralPath $Sheet.TemplateFile -Destination $Sheet.ProjectFile -Force
    Open-PcbWorkbook -Path @($Sheet.ProjectFile, $backup)
    return $true
}

#endregion

#region Dialogs (they only ask) ----------------------------------------------------------------

function Show-PcbAddToProjectDialog {
    <#
    .SYNOPSIS
    "Add TD4PCB to this project?" Returns 'Add' or $null.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet)
    $ui = Import-PcbXaml -Name 'AddToProjectDialog'
    $c = $ui.Controls
    Set-PcbDialogOwner -Window $ui.Window
    $c.txtTitle.Text = "Add $($Sheet.Name) to this project?"
    $c.txtBody.Text = "This data sheet isn't in project $($Sheet.ProjectName) yet. A copy of the current template will be added to the project's PCBSpec folder and opened in Excel."
    $c.txtFile.Text = $Sheet.DataSheet
    $c.txtDetail.Text = "Template version $($Sheet.TemplateVersion)"
    if (Set-PcbImage -Image $c.imgIcon -IconName $Sheet.Info.Icon) { $c.glyphIcon.Visibility = 'Collapsed' }
    $c.btnAdd.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value 'Add' })
    $c.btnCancel.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value $null })   # [M7] back to the main window
    [void]$ui.Window.ShowDialog()
    return Get-PcbDialogResult -Window $ui.Window
}

function Show-PcbUpdateDialog {
    <#
    .SYNOPSIS
    "A newer template is available": returns @{ Choice = CarryOver|NewOnly|Keep|$null; DontRemind }.
    .DESCRIPTION
    [UI-5] "Update and carry over my data" asks for consent first (its own dialog);
    only a confirmed consent returns 'CarryOver'.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet)
    $ui = Import-PcbXaml -Name 'UpdateDialog'
    $c = $ui.Controls
    Set-PcbDialogOwner -Window $ui.Window
    $ui.Window.Resources['PcbSheet'] = $Sheet
    $c.txtTitle.Text = "A newer $($Sheet.Name) template is available"
    $c.txtVerOld.Text = [string]$Sheet.ProjectVersion
    $c.txtVerNew.Text = [string]$Sheet.TemplateVersion
    $c.chkDontRemind.Content = "Don't remind me about $($Sheet.TemplateVersion) again"
    # [M2] carry-over only for TD4PCB from 2019 on
    if (-not (Test-PcbCarryOverAvailable -Info $Sheet.Info -ProjectVersion $Sheet.ProjectVersion)) { $c.btnCarryOver.Visibility = 'Collapsed' }

    $c.btnCarryOver.Add_Click({
            param($source)
            $window = [System.Windows.Window]::GetWindow($source)
            $sheet = $window.Resources['PcbSheet']
            # [CO-4] preview first (reads the files, no Excel, a few seconds)
            [System.Windows.Input.Mouse]::OverrideCursor = [System.Windows.Input.Cursors]::Wait
            try { $plan = Get-PcbCarryOverPlan -OldFile $sheet.ProjectFile -TemplateFile $sheet.TemplateFile -Info $sheet.Info }
            catch { $plan = $null; Write-Verbose "Preview not available: $_" }
            finally { [System.Windows.Input.Mouse]::OverrideCursor = $null }
            if (Show-PcbConsentDialog -Sheet $sheet -Owner $window -Plan $plan) { Complete-PcbDialog -Source $source -Value 'CarryOver' }
        })
    $c.btnNewOnly.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value 'NewOnly' })
    $c.btnKeep.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value 'Keep' })
    $c.btnClose.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value $null })
    # "Don't remind me" only makes sense with "Keep my current file"
    $toggleUpdates = {
        param($source)
        $window = [System.Windows.Window]::GetWindow($source)
        $enabled = -not $source.IsChecked
        $window.FindName('btnNewOnly').IsEnabled = $enabled
        $window.FindName('btnCarryOver').IsEnabled = $enabled
    }
    $c.chkDontRemind.Add_Checked($toggleUpdates)
    $c.chkDontRemind.Add_Unchecked($toggleUpdates)

    [void]$ui.Window.ShowDialog()
    [PSCustomObject]@{ Choice = Get-PcbDialogResult -Window $ui.Window; DontRemind = [bool]$c.chkDontRemind.IsChecked }
}

function Show-PcbConsentDialog {
    <#
    .SYNOPSIS
    "Update and carry over your data": three steps + review checkbox. Returns $true on Start.
    .DESCRIPTION
    [M10] Cancel is always enabled; Start needs the checkbox. [RS-7] A new dialog each time.
    [CO-4] -Plan (Get-PcbCarryOverPlan) is shown as "What will happen" before anything is written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, $Owner, $Plan)
    $ui = Import-PcbXaml -Name 'AutofillConsentDialog'
    $c = $ui.Controls
    Set-PcbDialogOwner -Window $ui.Window -Owner $Owner
    $c.txtVersions.Text = "$($Sheet.Name)   $($Sheet.ProjectVersion)  $([char]0x2192)  $($Sheet.TemplateVersion)"
    $c.txtStep1.Text = "Saved as yyyyMMdd_HHmmss_$($Sheet.DataSheet) in the working folder."
    if ($Plan) {
        $s = $Plan.Summary
        $dot = "  $([char]0x00B7)  "
        $c.txtPreview.Text = "$($s.Copied) values carried over$dot$($s.NewField) new fields to fill in$dot$($s.Removed) fields no longer in the template"
        $c.txtPreviewNote.Text = if ($Plan.LikelyIssues -gt 0) {
            "About $($Plan.LikelyIssues) value(s) may not fit the new version. They are not written; the report shows them with the allowed options."
        }
        else { "$($s.Unchanged) field(s) already have the same value. Every change is listed in a report afterwards." }
        Add-PcbTestLog -Kind 'Preview' -Data $s
    }
    else { $c.bdPreview.Visibility = 'Collapsed' }
    $c.chkAgree.Add_Checked({ param($source) [System.Windows.Window]::GetWindow($source).FindName('btnStart').IsEnabled = $true })
    $c.chkAgree.Add_Unchecked({ param($source) [System.Windows.Window]::GetWindow($source).FindName('btnStart').IsEnabled = $false })
    $c.btnStart.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value $true })
    $c.btnCancel.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value $false })
    [void]$ui.Window.ShowDialog()
    return [bool](Get-PcbDialogResult -Window $ui.Window)
}

#endregion

#region Carry-over run (progress + result) ------------------------------------------------------

function Invoke-PcbCarryOver {
    <#
    .SYNOPSIS
    Runs the carry-over with a progress window, then shows the result.
    .DESCRIPTION
    [RS-5] Replaces CopyFromPreviousExcel_Basic.ps1.
    [H1] Refuses (message) when the project file is open in Excel - never kills Excel.
    [H6] The timer stops first and errors are caught (no re-run loop).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet)
    if (Test-PcbFileLocked -Path $Sheet.ProjectFile) {
        Show-PcbMessage -Title 'File in use' -Icon Warning -Text "$($Sheet.DataSheet) is open in Excel. Close it there, then start the update again. Nothing was changed." | Out-Null
        return
    }
    $ui = Import-PcbXaml -Name 'ProgressDialog'
    $ui.Controls.txtTitle.Text = "Updating $($Sheet.Name)"
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Tag = @{ Ui = $ui; Sheet = $Sheet }
    $timer.Add_Tick({
            param($source)
            $source.Stop()                  # [H6] stop first: an error must not re-run the copy
            $context = $source.Tag
            try {
                $run = Invoke-PcbCarryOverWork -Sheet $context.Sheet -Ui $context.Ui
                $context.Ui.Window.Close()
                Show-PcbReportDialog -Sheet $context.Sheet -Run $run
            }
            catch {
                $context.Ui.Window.Close()
                Show-PcbMessage -Title "Couldn't update $($context.Sheet.Name)" -Icon Error -Text "The automatic update stopped: $($_.Exception.Message)`n`nYour original file is unchanged unless a new backup is listed in the working folder." | Out-Null
            }
        })
    $timer.Start()
    [void]$ui.Window.ShowDialog()
}

function Write-PcbProgress {
    <#
    .SYNOPSIS
    Updates the progress window (step text, log line, percent) and repaints it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ui, [string]$Step, [string]$Message, $Percent)
    $c = $Ui.Controls
    if ($Step) { $c.txtStep.Text = $Step }
    if ($Message) { $c.txtLog.AppendText("$Message`n"); $c.txtLog.ScrollToEnd() }
    if ($null -ne $Percent) { $c.pbProgress.Value = $Percent }
    [void]$Ui.Window.Dispatcher.Invoke([action] {}, [System.Windows.Threading.DispatcherPriority]::Render)
}

function Invoke-PcbCarryOverWork {
    <#
    .SYNOPSIS
    The file work of a carry-over: new version copy, carry values, backup, swap, report, open.
    .DESCRIPTION
    [CO-3] Values are carried over by field (Copy-PcbInputValue). The user's file is
    replaced only after the backup is verified [H4]. [CO-8] The HTML report is saved next
    to the backup: yyyyMMdd_HHmmss_<sheet>_update_report.html.
    .OUTPUTS
    PSCustomObject Result (New-PcbFieldResult list), Backup, ReportFile
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)]$Ui)
    Write-PcbProgress -Ui $Ui -Step 'Preparing the new version...' -Percent 2
    $preview = $Sheet.WorkDir + 'previewNewVersion_' + $Sheet.DataSheet
    Copy-Item -LiteralPath $Sheet.TemplateFile -Destination $preview -Force

    Write-PcbProgress -Ui $Ui -Step 'Carrying over your entries...' -Percent 5
    $result = Copy-PcbInputValue -OldFile $Sheet.ProjectFile -TargetFile $preview -Info $Sheet.Info `
        -OnProgress { param($message, $percent) Write-PcbProgress -Ui $Ui -Message $message -Percent ([Math]::Max(5, [Math]::Min(90, $percent))) }
    Add-PcbTestLog -Kind 'Autofill' -Data $result

    Write-PcbProgress -Ui $Ui -Step 'Backing up your file...' -Percent 93
    $backup = New-PcbBackupPath -Directory $Sheet.WorkDir -FileName $Sheet.DataSheet
    Copy-Item -LiteralPath $Sheet.ProjectFile -Destination $backup
    if (-not (Test-Path -LiteralPath $backup) -or (Get-Item -LiteralPath $backup).Length -ne (Get-Item -LiteralPath $Sheet.ProjectFile).Length) {
        throw "Unable to create backup file $backup - your file was not changed."
    }
    Add-PcbTestLog -Kind 'Backup' -Data $backup
    Remove-Item -LiteralPath $Sheet.ProjectFile -Force
    Rename-Item -LiteralPath $preview -NewName $Sheet.DataSheet

    Write-PcbProgress -Ui $Ui -Step 'Writing the report...' -Percent 95
    $reportFile = [IO.Path]::ChangeExtension($backup, $null).TrimEnd('.') + '_update_report.html'
    $html = ConvertTo-PcbReportHtml -Result $result -Title "$($Sheet.Name) updated from $($Sheet.ProjectVersion) to $($Sheet.TemplateVersion)" `
        -OldFile $backup -NewFile $Sheet.ProjectFile -Backup $backup
    [IO.File]::WriteAllText($reportFile, $html, (New-Object Text.UTF8Encoding($true)))
    Add-PcbTestLog -Kind 'Report' -Data $reportFile

    Write-PcbProgress -Ui $Ui -Step 'Opening both files in Excel...' -Percent 97
    Open-PcbWorkbook -Path @($backup, $Sheet.ProjectFile)
    $summary = Get-PcbCarryOverSummary -Result $result
    Write-PcbProgress -Ui $Ui -Message "Done: $($summary.Copied) carried over, $($summary.NeedsReview) to check, $($summary.NewField) new, $($summary.Removed) removed." -Percent 100
    [PSCustomObject]@{ Result = $result; Backup = $backup; ReportFile = $reportFile }
}

function ConvertTo-PcbReportItem {
    <#
    .SYNOPSIS
    Prepares one carry-over result for the report window (display texts and pill brushes).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [Parameter(Mandatory)]$Window)
    $colors = @{
        Copied      = @('SuccessBrush', 'SuccessBgBrush')
        NeedsReview = @('WarningBrush', 'WarningBgBrush')
        NewField    = @('AccentBrush', 'AccentSubtleBrush')
        Removed     = @('ErrorBrush', 'ErrorBgBrush')
    }[$Result.Status]
    if (-not $colors) { $colors = @('TextSecondaryBrush', 'NeutralBgBrush') }
    $arrow = [char]0x2192
    $where = if ($Result.OldAddress -and $Result.NewAddress -and $Result.OldAddress -ne $Result.NewAddress) { "$($Result.OldAddress) $arrow $($Result.NewAddress)" }
    elseif ($Result.NewAddress) { $Result.NewAddress } else { "was $($Result.OldAddress)" }
    if ($Result.ItemCode) { $where = "$($Result.ItemCode)  $([char]0x00B7)  $where" }
    $detail = $Result.Reason
    if (@($Result.Options).Count) { $detail += "  Options: " + (@($Result.Options | Select-Object -First 12) -join '  |  ') }
    $field = $Result.Caption
    [PSCustomObject]@{
        FieldText        = $field
        WhereText        = $where
        OldText          = if (Test-PcbValueEmpty $Result.OldValue) { '-' } else { [string]$Result.OldValue }
        NewText          = if (Test-PcbValueEmpty $Result.NewValue) { '-' } else { [string]$Result.NewValue }
        StatusText       = Get-PcbStatusText $Result.Status
        StatusForeground = $Window.TryFindResource($colors[0])
        StatusBackground = $Window.TryFindResource($colors[1])
        DetailText       = $detail
        DetailVisibility = if ($detail) { 'Visible' } else { 'Collapsed' }
        ShowVisibility   = if ($Result.NewAddress) { 'Visible' } else { 'Collapsed' }
        NewAddress       = $Result.NewAddress
        NeedsAttention   = Test-PcbNeedsAttention $Result
    }
}

function New-PcbReportWindow {
    <#
    .SYNOPSIS
    Builds (does not show) the carry-over report window: counters, "To check" / "All changes", Show in Excel.
    .DESCRIPTION
    [CO-7] Replaces the v1.2.0 result dialog. Values that were not carried over are listed
    with the reason and (for dropdowns) the allowed options; "Show in Excel" selects the
    field in the new file. The same content is saved as HTML (see Invoke-PcbCarryOverWork).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)]$Run)
    $ui = Import-PcbXaml -Name 'ReportDialog'
    $c = $ui.Controls
    $window = $ui.Window
    $summary = Get-PcbCarryOverSummary -Result $Run.Result
    $attention = $summary.NeedsReview + $summary.NewField + $summary.Removed

    $c.txtTitle.Text = "$($Sheet.Name) updated to $($Sheet.TemplateVersion)"
    $c.txtSubtitle.Text = if ($attention) { "Excel has opened the new file and your backup. $attention field(s) need you - see 'To check'." }
    else { 'Excel has opened the new file and your backup. Every value was carried over.' }
    if ($attention) {
        $c.bdHeaderIcon.Background = $window.TryFindResource('WarningBgBrush')
        $c.glyphHeader.Foreground = $window.TryFindResource('WarningBrush')
        $c.glyphHeader.Text = [string][char]0xE7BA
    }
    $c.txtCopied.Text = [string]$summary.Copied
    $c.txtReview.Text = [string]$summary.NeedsReview
    $c.txtNew.Text = [string]$summary.NewField
    $c.txtRemoved.Text = [string]$summary.Removed
    $c.txtBackup.Text = "Backup: $(Split-Path $Run.Backup -Leaf)"

    $items = @($Run.Result | Where-Object { $_ -and $_.Status -in 'Copied', 'NeedsReview', 'NewField', 'Removed' } |
            Sort-Object @{ Expression = { if (Test-PcbNeedsAttention $_) { 0 } else { 1 } } }, Row |
            ForEach-Object { ConvertTo-PcbReportItem -Result $_ -Window $window })
    $c.rbToCheck.Content = "To check ($attention)"
    $c.rbAll.Content = "All changes ($($items.Count))"
    $window.Resources['PcbItems'] = $items
    $window.Resources['PcbContext'] = @{ Sheet = $Sheet; Run = $Run }
    $applyFilter = {
        param($source)
        $w = [System.Windows.Window]::GetWindow($source)
        $all = $w.Resources['PcbItems']
        $showAll = [bool]$w.FindName('rbAll').IsChecked
        $visible = @(if ($showAll) { $all } else { $all | Where-Object { $_.NeedsAttention } })
        $w.FindName('lstFields').ItemsSource = $visible
        $w.FindName('txtEmpty').Visibility = if ($visible.Count) { 'Collapsed' } else { 'Visible' }
    }
    $c.rbToCheck.Add_Checked($applyFilter)
    $c.rbAll.Add_Checked($applyFilter)
    & $applyFilter $c.rbToCheck

    # one handler for every "Show in Excel" button of the list
    $c.lstFields.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler] {
            param($source, $e)
            $button = $e.OriginalSource
            if (-not $button.Tag) { return }
            $context = [System.Windows.Window]::GetWindow($source).Resources['PcbContext']
            try { Show-PcbCellInExcel -File $context.Sheet.ProjectFile -Sheet $context.Sheet.Info.InputSheet -Address $button.Tag }
            catch { Show-PcbMessage -Title "Couldn't show the cell" -Icon Warning -Text "Excel could not select $($button.Tag): $($_.Exception.Message)" | Out-Null }
        })
    $c.btnOpenReport.Add_Click({
            param($source)
            $file = [System.Windows.Window]::GetWindow($source).Resources['PcbContext'].Run.ReportFile
            if (Test-PcbTestMode) { Add-PcbTestLog -Kind 'OpenReport' -Data $file } else { Start-Process $file }
        })
    $c.btnOpenFolder.Add_Click({ param($source) Open-PcbWorkFolder -Folder ([System.Windows.Window]::GetWindow($source).Resources['PcbContext'].Sheet.WorkDir) })
    $c.btnDone.Add_Click({ param($source) Complete-PcbDialog -Source $source -Value 'Done' })
    return $window
}

function Show-PcbReportDialog {
    <#
    .SYNOPSIS
    Shows the carry-over report window (New-PcbReportWindow) until the user closes it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)]$Run)
    [void](New-PcbReportWindow -Sheet $Sheet -Run $Run).ShowDialog()
}

#endregion
