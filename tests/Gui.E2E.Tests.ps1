# End-to-end tests: the REAL tool windows driven by the UI robot (tags: GUI, Excel)
# Version: 2.0.0
# History:
# 2026-11-30 v1.1.0 - Initial version.
# 2026-11-30 v1.2.0 - [UI] New windows (identified by Tag), status cards after the
# 2026-11-30 v2.0.0 - [RS-10] PCBSpec module API and camelCase control names.
# 2026-11-30 v2.0.0 - [CO] carry-over report window, preview in the consent dialog, changed-version scenario; fast outdated fixture.
#                     background scan, keyboard/UI Automation activation, scan reuse.
#
# Each test builds a sandbox project, starts ZPCBSpec_TD4PCB.ps1 and lets the robot
# click through the windows. Excel is used hidden for reading/copying; opening files
# "for the user" and message boxes are recorded instead (ZPCBSPEC_TEST_MODE=1).
# Screenshots of every window are written to tests\output\.

BeforeAll {
    $repo = Split-Path $PSScriptRoot -Parent
    . "$PSScriptRoot\TestHelpers.ps1"
    $global:ZExpectedVersion = (Get-Content "$repo\VERSION" -TotalCount 1).Trim()

    function New-Case([string]$Name) {
        $sb = New-TestSandbox -Root (Join-Path $TestDrive $Name) -ProjectName $Name
        # v1.2.0 icons are bundled with the tool: use them (the sandbox default points to a missing folder)
        $env:ZPCBSPEC_ICONS = Join-Path $repo 'PCBSpec\ui\icons'
        $sb | Add-Member -NotePropertyName Pcb -NotePropertyValue (Join-Path $sb.SpecDir 'TD4PCB.xlsx') -PassThru
    }
    # one item per log entry (an entry's Data may itself be a list, e.g. the carry-over result)
    function Get-Log([string]$Kind) { , @(foreach ($entry in $global:ZPCBSpecTestLog) { if ($entry.Kind -eq $Kind) { , $entry.Data } }) }
    # outdated TD4PCB without filling every field (fast; for tests that don't look at the values)
    function New-OutdatedPcb($sb) {
        Copy-Item (Join-Path $sb.Userware 'TD4PCB.xlsx') $sb.Pcb -Force
        Set-TestVersion -Path $sb.Pcb -Sheet 'Hilfen' -Cell 'B1' -Value '2023/01a'
    }
    function Assert-Robot($r, [int]$Steps) {
        $r.Errors | Should -BeNullOrEmpty
        $r.Done.Count | Should -Be $Steps
    }
    function Get-Backups($sb) { @(Get-ChildItem $sb.SpecDir -Filter '*_TD4PCB*.xlsx' | Where-Object Name -match '^\d{8}_\d{6}_') }
    # robot condition: main window whose background scan has finished
    $global:ZScanDone = { param($w) -not ((Get-UiCardStates $w).Values -contains 'Loading') }
}

AfterAll { Remove-TestSandboxEnv }

Describe 'Main window' -Tag 'GUI', 'Excel' {
    It 'opens instantly, then shows the status of every data sheet from the background scan [UI-4]' {
        $sb = New-Case 'main'
        New-OutdatedPcb $sb
        Copy-Item (Join-Path $sb.Userware 'TD4FPC.xlsx') $sb.SpecDir
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'loading'; Kind = 'Main'; Do = {
                    param($w)
                    if ($w.Title -ne "PCB Spec v$global:ZExpectedVersion") { throw "Title is '$($w.Title)'" }
                    if ($w.FindName('txtProject').Text -ne 'main') { throw 'project name not shown' }
                    Save-UiScreenshot $w '01_main_loading'
                }
            },
            @{ Name = 'scanned'; Kind = 'Main'; When = $global:ZScanDone; Do = {
                    param($w)
                    Save-UiScreenshot $w '02_main_status'
                    $s = Get-UiCardStates $w
                    if ($s.pcb -ne 'Outdated') { throw "pcb card: $($s.pcb)" }
                    if ($s.flex -ne 'Current') { throw "flex card: $($s.flex)" }
                    if ($s.overmold -ne 'Missing') { throw "overmold card: $($s.overmold)" }
                    if ($w.FindName('pillTextPcb').Text -notmatch '2023/01a.*2024/01a') { throw 'pcb pill text' }
                    if ($w.FindName('txtReminders').Text -ne 'On' -or -not $w.FindName('tglReminders').IsChecked) { throw 'reminders should be On' }
                    if ($w.FindName('bdWarning').Visibility -eq 'Visible') { throw 'no warning for an existing design' }
                    if ($w.FindName('bdDemo').Visibility -eq 'Visible') { throw 'not a demo design' }
                    if (-not $w.FindName('imgPcb').Source) { throw 'card icon missing' }
                    if (-not $w.Icon) { throw 'window icon missing' }
                    $w.Close()
                }
            }
        )
        Assert-Robot $r 2
    }
}

Describe 'Data sheet missing in the project' -Tag 'GUI', 'Excel' {
    It 'Add to project copies the template and opens it; the card works from the keyboard [UI-2]' {
        $sb = New-Case 'missing_confirm'
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            # UI Automation Invoke = what Enter/Space and screen readers use
            @{ Name = 'activate PCB card'; Kind = 'Main'; When = $global:ZScanDone; Do = { param($w) Invoke-UiAutomation $w 'cardPcb' } },
            @{ Name = 'add'; Kind = 'AddToProject'; Do = {
                    param($w)
                    Save-UiScreenshot $w '03_add_to_project'
                    if ($w.FindName('txtTitle').Text -ne 'Add TD4PCB to this project?') { throw 'title' }
                    if ($w.Owner -eq $null) { throw 'dialog should be owned by the main window' }
                    Invoke-UiClick $w 'btnAdd'
                }
            }
        )
        Assert-Robot $r 2
        Test-Path $sb.Pcb | Should -BeTrue
        Get-Log 'Action' | Should -Be 'CopyMissing'
        Get-Log 'Open' | Should -Be $sb.Pcb
    }

    It 'Cancel returns to the main window, which refreshes its status [M7]' {
        $sb = New-Case 'missing_cancel'
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'cancel'; Kind = 'AddToProject'; Do = { param($w) Invoke-UiClick $w 'btnCancel' } },
            @{ Name = 'back in main'; Kind = 'Main'; When = { param($w) -not (Find-UiWindow 'AddToProject') -and (& $global:ZScanDone $w) }; Do = {
                    param($w)
                    if ($w.FindName('grdBusy').Visibility -eq 'Visible') { throw 'busy overlay still visible' }
                    $w.Close()
                }
            }
        )
        Assert-Robot $r 3
        Test-Path $sb.Pcb | Should -BeFalse
    }
}

Describe 'Outdated TD4PCB: automatic fill' -Tag 'GUI', 'Excel' {
    It 'runs the autofill exactly once even after Cancel + retry [H5], keeps formulas [H3], one backup [H4]' {
        $sb = New-Case 'autofill'
        $written = New-OldTD4PCB -Template (Join-Path $sb.Userware 'TD4PCB.xlsx') -Destination $sb.Pcb
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; When = $global:ZScanDone; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'update offered'; Kind = 'UpdateDialog'; Do = {
                    param($w)
                    Save-UiScreenshot $w '04_update_offered'
                    if ($w.FindName('txtVerOld').Text -ne '2023/01a' -or $w.FindName('txtVerNew').Text -ne '2024/01a') { throw 'versions' }
                    if ($w.FindName('btnCarryOver').Visibility -ne 'Visible') { throw 'autofill should be offered for TD4PCB 2023' }
                    Invoke-UiClick $w 'btnCarryOver'
                }
            },
            @{ Name = 'consent 1 - cancel'; Kind = 'AutofillConsent'; Do = {
                    param($w)
                    Save-UiScreenshot $w '05_autofill_consent'
                    if ($w.FindName('btnStart').IsEnabled) { throw 'Start must need the review checkbox' }
                    if (-not $w.FindName('btnCancel').IsEnabled) { throw 'Cancel must always be enabled [M10]' }
                    Invoke-UiClick $w 'btnCancel'
                }
            },
            @{ Name = 'autofill again'; Kind = 'UpdateDialog'; When = { -not (Find-UiWindow 'AutofillConsent') }; Do = { param($w) Invoke-UiClick $w 'btnCarryOver' } },
            @{ Name = 'consent 2 - agree + start'; Kind = 'AutofillConsent'; Do = {
                    param($w)
                    if ($w.FindName('chkAgree').IsChecked) { throw 'checkbox must be reset when reopened' }
                    $w.FindName('chkAgree').IsChecked = $true
                    Invoke-UiClick $w 'btnStart'
                }
            },
            @{ Name = 'report'; Kind = 'Report'; Do = {
                    param($w)
                    Save-UiScreenshot $w '06_carry_over_report'
                    if ([int]$w.FindName('txtCopied').Text -lt 200) { throw "carried over: $($w.FindName('txtCopied').Text)" }
                    Invoke-UiClick $w 'btnDone'
                }
            }
        )
        Assert-Robot $r 6
        @(Get-Log 'Autofill').Count | Should -Be 1          # [H5] v1.0.0 ran it twice here
        Get-Log 'CacheUsed' | Should -Be 'TD4PCB.xlsx'      # [UI-4] no second Excel read
        (Get-Log 'Preview')[0].Copied | Should -BeGreaterThan 200     # [CO-4] preview shown in the consent dialog
        @(Get-Backups $sb).Count | Should -Be 1
        Test-Path (Join-Path $sb.SpecDir 'previewNewVersion_TD4PCB.xlsx') | Should -BeFalse
        Test-Path (Get-Log 'Report') | Should -BeTrue      # [CO-8] HTML report next to the backup

        # every carried-over value is in the new file, formulas and protection kept [H3][M9]
        $info = (Get-PcbConfig).Templates['TD4PCB.xlsx']
        $now = @{}; foreach ($f in (Get-PcbInputField -Path $sb.Pcb -Sheet $info.InputSheet -Area $info.InputArea)) { $now[$f.Address] = $f.Value }
        foreach ($item in ((Get-Log 'Autofill')[0] | Where-Object Status -eq 'Copied')) {
            Test-PcbValueEqual $now[$item.NewAddress] $item.OldValue | Should -BeTrue -Because $item.NewAddress
        }
        $new = Get-CellInfo -Path $sb.Pcb -Cells 'P39'
        $new.Version | Should -Be '2024/01a'
        $new['P39'].HasFormula | Should -BeTrue
        $new.Protected | Should -BeTrue
        (Get-CellInfo -Path (Get-Backups $sb)[0].FullName).Version | Should -Be '2023/01a'
        (Get-Log 'Open').Count | Should -Be 2
    }

    It 'changed template version: the report shows what needs attention, Show in Excel, HTML report [CO-7][CO-8]' {
        $sb = New-Case 'nextversion'
        $template = Join-Path $sb.Userware 'TD4PCB.xlsx'
        $next = Join-Path $sb.Root 'next.xlsx'
        $changes = New-PcbNextTemplate -Template $template -Destination $next
        Copy-Item $next $template -Force                       # Userware now has 2025/01a
        New-OldTD4PCB -Template (Join-Path $repo 'TD4PCB.xlsx') -Destination $sb.Pcb | Out-Null
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; When = $global:ZScanDone; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'carry over'; Kind = 'UpdateDialog'; Do = {
                    param($w)
                    if ($w.FindName('txtVerNew').Text -ne '2025/01a') { throw 'new version' }
                    Invoke-UiClick $w 'btnCarryOver'
                }
            },
            @{ Name = 'preview'; Kind = 'AutofillConsent'; Do = {
                    param($w)
                    Save-UiScreenshot $w '06a_consent_with_preview'
                    if ($w.FindName('txtPreview').Text -notmatch '2 new fields to fill in.*2 fields no longer') { throw "preview: $($w.FindName('txtPreview').Text)" }
                    if ($w.FindName('txtPreviewNote').Text -notmatch 'About 2 value') { throw "note: $($w.FindName('txtPreviewNote').Text)" }
                    $w.FindName('chkAgree').IsChecked = $true
                    Invoke-UiClick $w 'btnStart'
                }
            },
            @{ Name = 'report'; Kind = 'Report'; Do = {
                    param($w)
                    Save-UiScreenshot $w '06b_report_to_check'
                    if ([int]$w.FindName('txtReview').Text -lt 2) { throw 'at least the 2 rejected values' }
                    if ($w.FindName('txtNew').Text -ne '2' -or $w.FindName('txtRemoved').Text -ne '2') { throw 'new / removed counts' }
                    $toCheck = @($w.FindName('lstFields').ItemsSource).Count
                    if ($toCheck -ne [int]$w.FindName('txtReview').Text + 4) { throw "'To check' should list review + new + removed, got $toCheck" }
                    # "Show in Excel" on the first listed field
                    $button = Find-UiDescendant -Root $w.FindName('lstFields') -Type ([System.Windows.Controls.Button]) | Where-Object { $_.Tag } | Select-Object -First 1
                    $button.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
                    $w.FindName('rbAll').IsChecked = $true
                    if (@($w.FindName('lstFields').ItemsSource).Count -le $toCheck) { throw 'All changes should list more' }
                    Save-UiScreenshot $w '06c_report_all_changes'
                    Invoke-UiClick $w 'btnOpenReport'
                    Invoke-UiClick $w 'btnDone'
                }
            }
        )
        Assert-Robot $r 4
        Get-Log 'ShowCell' | Should -Match '^INPUT_Mask![A-Z]+\d+$'
        Get-Log 'OpenReport' | Should -Be (Get-Log 'Report')
        $html = Get-Content (Get-Log 'Report') -Raw
        $html | Should -Match ([regex]::Escape($changes.OptionsRemovedFor))
        $html | Should -Match ([regex]::Escape($changes.RemovedLabel))
        $html | Should -Match 'Data package revision'
    }

    It 'does not kill Excel when the file is open; asks to close it and changes nothing [H1]' {
        $sb = New-Case 'locked'
        New-OutdatedPcb $sb
        $bystander = New-PcbExcel          # stands for the user's other Excel work
        $fs = [IO.File]::Open($sb.Pcb, 'Open', 'ReadWrite', 'Read')   # "open in Excel"
        try {
            $r = Invoke-Tool -Project $sb.Project -Steps @(
                @{ Name = 'click PCB'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
                @{ Name = 'autofill'; Kind = 'UpdateDialog'; Do = { param($w) Invoke-UiClick $w 'btnCarryOver' } },
                @{ Name = 'agree'; Kind = 'AutofillConsent'; Do = {
                        param($w)
                        $w.FindName('chkAgree').IsChecked = $true
                        Invoke-UiClick $w 'btnStart'
                    }
                }
            )
            Assert-Robot $r 3
            Get-Process -Id $bystander.ProcessId -ErrorAction SilentlyContinue | Should -Not -BeNullOrEmpty
            (Get-Log 'Message') -join ' ' | Should -Match 'File in use'
        }
        finally { $fs.Close(); Close-PcbExcel $bystander }
        @(Get-Backups $sb).Count | Should -Be 0
        (Get-CellInfo -Path $sb.Pcb).Version | Should -Be '2023/01a'
    }
}

Describe 'Outdated TD4PCB: other choices' -Tag 'GUI', 'Excel' {
    It "Update, I'll fill it in myself: backs up the old file and installs the template [H4]" {
        $sb = New-Case 'onlyfile'
        New-OutdatedPcb $sb
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'new only'; Kind = 'UpdateDialog'; Do = { param($w) Invoke-UiClick $w 'btnNewOnly' } }
        )
        Assert-Robot $r 2
        (Get-CellInfo -Path $sb.Pcb).Version | Should -Be '2024/01a'
        $b = @(Get-Backups $sb)
        $b.Count | Should -Be 1
        (Get-CellInfo -Path $b[0].FullName).Version | Should -Be '2023/01a'
        (Get-Log 'Open').Count | Should -Be 2
    }

    It "Don't remind me: skips only this template version; the switch turns reminders back on [H2][M5][UI-9]" {
        $sb = New-Case 'skip'
        New-OutdatedPcb $sb

        # 1st run: tick "Don't remind me" and keep the current file
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'dont remind'; Kind = 'UpdateDialog'; Do = {
                    param($w)
                    $w.FindName('chkDontRemind').IsChecked = $true
                    if ($w.FindName('btnNewOnly').IsEnabled -or $w.FindName('btnCarryOver').IsEnabled) { throw 'update options must be disabled' }
                    Save-UiScreenshot $w '07_dont_remind'
                    Invoke-UiClick $w 'btnKeep'
                }
            }
        )
        Assert-Robot $r 2
        $n = (Get-PcbLogDocument -Xml ([xml](Get-Content $sb.Log)) -DocumentId 'TD4PCB.xlsx')
        $n.SkipVersionValidation | Should -Be 'True'
        $n.SkippedVersion | Should -Be '2024/01a'

        # 2nd run: same template version -> card says reminders off, file opens directly
        $global:ZPCBSpecTestLog.Clear()
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'state off'; Kind = 'Main'; When = $global:ZScanDone; Do = {
                    param($w)
                    Save-UiScreenshot $w '08_main_reminders_off'
                    if ((Get-UiCardStates $w).pcb -ne 'ReminderOff') { throw "pcb card: $((Get-UiCardStates $w).pcb)" }
                    if ($w.FindName('txtReminders').Text -notlike 'On*off for 1 data sheet') { throw "label: $($w.FindName('txtReminders').Text)" }
                    Invoke-UiClick $w 'cardPcb'
                }
            }
        )
        Assert-Robot $r 1
        Get-Log 'Action' | Should -Be 'OpenExisting'

        # 3rd run: the skipped version is older than the template -> asked again (v1.0.0 never asked again)
        $xml = [xml](Get-Content $sb.Log)
        (Get-PcbLogDocument -Xml $xml -DocumentId 'TD4PCB.xlsx').SetAttribute('SkippedVersion', '2023/06a')
        $xml.Save($sb.Log)
        $global:ZPCBSpecTestLog.Clear()
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click PCB'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'asked again - close'; Kind = 'UpdateDialog'; Do = { param($w) Invoke-UiClick $w 'btnClose' } },
            @{ Name = 'off then on'; Kind = 'Main'; When = { -not (Find-UiWindow 'UpdateDialog') }; Do = {
                    param($w)
                    # partial (one sheet skipped) shows the switch On; Off then On clears everything
                    if (-not $w.FindName('tglReminders').IsChecked) { throw 'switch should be On while partial' }
                    Invoke-UiToggle $w 'tglReminders'
                    if ($w.FindName('txtReminders').Text -ne 'Off') { throw 'should show Off' }
                    Invoke-UiToggle $w 'tglReminders'
                    if ($w.FindName('txtReminders').Text -ne 'On') { throw "should show On after switching on: $($w.FindName('txtReminders').Text)" }
                    $w.Close()
                }
            }
        )
        Assert-Robot $r 3
        Get-Log 'Action' | Should -Be 'OfferUpdate'
        (Get-PcbLogDocument -Xml ([xml](Get-Content $sb.Log)) -DocumentId 'TD4PCB.xlsx').SkipVersionValidation | Should -Be 'False'
    }
}

Describe 'Update reminders switch [UI-9]' -Tag 'GUI', 'Excel' {
    It 'Off: the outdated TD4PCB opens directly; On again: the update is offered' {
        $sb = New-Case 'switch'
        New-OutdatedPcb $sb

        # 1st run: switch Off -> card shows "Reminders off" -> click opens the file directly
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'switch off'; Kind = 'Main'; When = $global:ZScanDone; Do = {
                    param($w)
                    if ((Get-UiCardStates $w).pcb -ne 'Outdated') { throw 'should start outdated' }
                    Invoke-UiToggle $w 'tglReminders'
                }
            },
            @{ Name = 'rescanned'; Kind = 'Main'; When = { param($w) (& $global:ZScanDone $w) -and (Get-UiCardStates $w).pcb -eq 'ReminderOff' }; Do = {
                    param($w)
                    Save-UiScreenshot $w '10_main_reminders_switched_off'
                    if ((Get-UiCardStates $w).flex -ne 'Missing') { throw 'other cards keep their state' }
                    Invoke-UiClick $w 'cardPcb'
                }
            }
        )
        Assert-Robot $r 2
        Get-Log 'Action' | Should -Be 'OpenExisting'
        Get-Log 'Open' | Should -Be $sb.Pcb
        (Get-Log 'Message') -join ' ' | Should -Match 'Update reminders off'
        Get-PcbVersionCheck -Path $sb.Log | Should -BeFalse

        # 2nd run: still Off on start; switch On -> click offers the update again
        $global:ZPCBSpecTestLog.Clear()
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'switch on'; Kind = 'Main'; When = $global:ZScanDone; Do = {
                    param($w)
                    if ($w.FindName('tglReminders').IsChecked -or $w.FindName('txtReminders').Text -ne 'Off') { throw 'should start Off' }
                    Invoke-UiToggle $w 'tglReminders'
                }
            },
            @{ Name = 'click'; Kind = 'Main'; When = { param($w) (& $global:ZScanDone $w) -and (Get-UiCardStates $w).pcb -eq 'Outdated' }; Do = { param($w) Invoke-UiClick $w 'cardPcb' } },
            @{ Name = 'offered'; Kind = 'UpdateDialog'; Do = { param($w) Invoke-UiClick $w 'btnClose' } },
            @{ Name = 'close'; Kind = 'Main'; When = { -not (Find-UiWindow 'UpdateDialog') }; Do = { param($w) $w.Close() } }
        )
        Assert-Robot $r 4
        Get-Log 'Action' | Should -Be 'OfferUpdate'
        Get-PcbVersionCheck -Path $sb.Log | Should -BeTrue
    }
}

Describe 'Demo design and design folder [UI-8]' -Tag 'GUI', 'Excel' {
    It 'without -Project the demo design opens with its three scenarios' {
        Remove-TestSandboxEnv                       # demo mode sets its own template folder
        $env:ZPCBSPEC_TEST_MODE = '1'
        $env:ZPCBSPEC_ICONS = Join-Path $repo 'PCBSpec\ui\icons'
        $global:ZPCBSpecTestLog = New-Object System.Collections.ArrayList
        $r = Invoke-Tool -Steps @(
            @{ Name = 'demo'; Kind = 'Main'; When = $global:ZScanDone; Do = {
                    param($w)
                    Save-UiScreenshot $w '11_demo_design'
                    if ($w.FindName('txtProject').Text -ne 'DEMO_PCB_CTRL_V01') { throw 'demo project name' }
                    if ($w.FindName('bdDemo').Visibility -ne 'Visible') { throw 'demo marker' }
                    $s = Get-UiCardStates $w
                    # the demo may have been used manually: only require real states, not "Template missing"
                    foreach ($k in $s.Keys) { if ($s[$k] -in 'TemplateMissing', 'Error', 'Loading') { throw "$k card: $($s[$k])" } }
                    $w.Close()
                }
            }
        )
        Assert-Robot $r 1
        $env:ZPCBSPEC_ROOT | Should -Match 'sandbox\\Userware'
    }

    It 'a -Project that does not exist shows a warning instead of misleading card states' {
        $sb = New-Case 'nofolder'
        $r = Invoke-Tool -Project (Join-Path $sb.Root 'Prj\DOES_NOT_EXIST') -Steps @(
            @{ Name = 'warning'; Kind = 'Main'; Do = {
                    param($w)
                    Save-UiScreenshot $w '12_design_folder_missing'
                    if ($w.FindName('bdWarning').Visibility -ne 'Visible') { throw 'warning not shown' }
                    if ($w.FindName('txtWarning').Text -notmatch 'DOES_NOT_EXIST') { throw 'path not in warning' }
                    if ($w.FindName('cardPcb').IsEnabled) { throw 'cards must be disabled without a design folder' }
                    if ((Get-UiCardStates $w).pcb -ne 'NoDesign') { throw "pcb card: $((Get-UiCardStates $w).pcb)" }
                    $w.Close()
                }
            }
        )
        Assert-Robot $r 1
    }
}

Describe 'Outdated TD4FPC (version V1.x)' -Tag 'GUI', 'Excel' {
    It 'offers the update without the autofill option and without errors [M2]' {
        $sb = New-Case 'fpc'
        $fpc = Join-Path $sb.SpecDir 'TD4FPC.xlsx'
        Copy-Item (Join-Path $sb.Userware 'TD4FPC.xlsx') $fpc
        Set-TestVersion -Path $fpc -Sheet 'Datenblatt' -Cell 'Q66' -Value 'V1.3'
        $r = Invoke-Tool -Project $sb.Project -Steps @(
            @{ Name = 'click FPC'; Kind = 'Main'; Do = { param($w) Invoke-UiClick $w 'cardFlex' } },
            @{ Name = 'no autofill'; Kind = 'UpdateDialog'; Do = {
                    param($w)
                    Save-UiScreenshot $w '09_fpc_update_no_autofill'
                    if ($w.FindName('btnCarryOver').Visibility -eq 'Visible') { throw 'no autofill for TD4FPC' }
                    if ($w.FindName('txtTitle').Text -notlike '*TD4FPC*') { throw 'title' }
                    Invoke-UiClick $w 'btnClose'
                }
            },
            @{ Name = 'close'; Kind = 'Main'; When = { -not (Find-UiWindow 'UpdateDialog') }; Do = { param($w) $w.Close() } }
        )
        Assert-Robot $r 3
        Get-Log 'Action' | Should -Be 'OfferUpdate'
        (Get-Log 'Message') | Should -BeNullOrEmpty    # no error popup
    }
}
