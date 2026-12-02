# Unit tests for the PCBSpec module (no Excel needed)
# Version: 2.1.0
# History:
# 2026-11-30 v1.1.0 - Initial version.
# 2026-11-30 v1.2.0 - [UI-9] update reminders switch (On/Off/Partial, log compatibility); [UI-8] main window markers.
# 2026-11-30 v1.2.0 - [UI] theme/XAML loading of all dialogs, keyboard-accessible cards, WCAG contrast, card status, message dialog, bundled icons.
# 2026-11-30 v2.0.0 - [CO] carry-over matching (keys, insert/delete/rename, value compare) and HTML report; Report dialog.
# 2026-11-30 v2.0.0 - [RS-10] module API (Verb-PcbNoun, sheet context, Import-PcbXaml { Window; Controls }); version/manifest and analyzer tests.
# 2026-12-02 v2.1.0 - [GH-3] the shipped templates contain no private data (comments, links, labels, people, paths).
# 2026-12-02 v2.1.0 - [GH-10] every code excerpt of the README video (video\storyboard.json) still resolves.

BeforeAll {
    $repo = Split-Path $PSScriptRoot -Parent
    . "$PSScriptRoot\TestHelpers.ps1"
}

Describe 'Versions [M2][M3]' {
    It 'parses <Text>' -TestCases @(
        @{ Text = '2024/01a'; Numbers = '2024,1'; Suffix = 'a'; YearBased = $true }
        @{ Text = '2025_ver01'; Numbers = '2025,1'; Suffix = ''; YearBased = $true }
        @{ Text = 'V1.4'; Numbers = '1,4'; Suffix = ''; YearBased = $false }
        @{ Text = '2019/10a'; Numbers = '2019,10'; Suffix = 'a'; YearBased = $true }
    ) {
        $v = ConvertTo-PcbVersion $Text
        ($v.Numbers -join ',') | Should -Be $Numbers
        $v.Suffix | Should -Be $Suffix
        $v.YearBased | Should -Be $YearBased
    }

    It 'returns $null for empty / non-numeric versions' {
        ConvertTo-PcbVersion $null | Should -BeNullOrEmpty
        ConvertTo-PcbVersion '' | Should -BeNullOrEmpty
        ConvertTo-PcbVersion 'abc' | Should -BeNullOrEmpty
    }

    It 'compares <A> vs <B> = <Expected>' -TestCases @(
        @{ A = '2024/01a'; B = '2019/10a'; Expected = 1 }
        @{ A = '2019/10a'; B = '2024/01a'; Expected = -1 }
        @{ A = '2024/01a'; B = '2024/01a'; Expected = 0 }
        @{ A = '2024/01b'; B = '2024/01a'; Expected = 1 }
        @{ A = '2025_ver02'; B = '2025_ver01'; Expected = 1 }
        @{ A = 'V1.4'; B = 'V1.10'; Expected = -1 }
        @{ A = 'V2'; B = 'V1.9'; Expected = 1 }
    ) {
        Compare-PcbVersion $A $B | Should -Be $Expected
    }

    It 'cannot order different schemes or empty values' {
        Compare-PcbVersion '2024/01a' 'V1.4' | Should -BeNullOrEmpty
        Compare-PcbVersion '2024/01a' $null | Should -BeNullOrEmpty
    }

    It 'year: <Text> -> <Year>  (v1.0.0 Substring/[int] threw for V1.4, numbers, empty)' -TestCases @(
        @{ Text = '2024/01a'; Year = 2024 }
        @{ Text = '2025_ver01'; Year = 2025 }
        @{ Text = 'V1.4'; Year = $null }
        @{ Text = ''; Year = $null }
        @{ Text = 2018.5; Year = 2018 }
    ) {
        Get-PcbVersionYear $Text | Should -Be $Year
    }

    It 'autofill offered only for TD4PCB with project version >= 2019' {
        $cfg = Get-PcbConfig
        Test-PcbCarryOverAvailable -Info $cfg.Templates['TD4PCB.xlsx'] -ProjectVersion '2023/01a' | Should -BeTrue
        Test-PcbCarryOverAvailable -Info $cfg.Templates['TD4PCB.xlsx'] -ProjectVersion '2018/02a' | Should -BeFalse
        Test-PcbCarryOverAvailable -Info $cfg.Templates['TD4PCB.xlsx'] -ProjectVersion '' | Should -BeFalse
        Test-PcbCarryOverAvailable -Info $cfg.Templates['TD4FPC.xlsx'] -ProjectVersion 'V1.3' | Should -BeFalse
        Test-PcbCarryOverAvailable -Info $cfg.Templates['TD4PCB-Overmold.xlsx'] -ProjectVersion '2025_ver01' | Should -BeFalse
    }
}

Describe 'Decision Get-PcbAction [M3]' {
    It '<Case> -> <Expected>' -TestCases @(
        @{ Case = 'file missing'; Exists = $false; Tpl = $true; P = $null; T = '2024/01a'; Skip = $false; Expected = 'CopyMissing' }
        @{ Case = 'file and template missing'; Exists = $false; Tpl = $false; P = $null; T = $null; Skip = $false; Expected = 'TemplateMissing' }
        @{ Case = 'same version'; Exists = $true; Tpl = $true; P = '2024/01a'; T = '2024/01a'; Skip = $false; Expected = 'OpenExisting' }
        @{ Case = 'template newer'; Exists = $true; Tpl = $true; P = '2023/01a'; T = '2024/01a'; Skip = $false; Expected = 'OfferUpdate' }
        @{ Case = 'project NEWER than template'; Exists = $true; Tpl = $true; P = '2025/01a'; T = '2024/01a'; Skip = $false; Expected = 'OpenExisting' }
        @{ Case = 'skip active'; Exists = $true; Tpl = $true; P = '2023/01a'; T = '2024/01a'; Skip = $true; Expected = 'OpenExisting' }
        @{ Case = 'template version unreadable'; Exists = $true; Tpl = $true; P = '2023/01a'; T = $null; Skip = $false; Expected = 'OpenExisting' }
        @{ Case = 'unorderable but different'; Exists = $true; Tpl = $true; P = 'old'; T = 'V1.4'; Skip = $false; Expected = 'OfferUpdate' }
        @{ Case = 'TD4FPC newer'; Exists = $true; Tpl = $true; P = 'V1.3'; T = 'V1.4'; Skip = $false; Expected = 'OfferUpdate' }
    ) {
        Get-PcbAction -ProjectFileExists $Exists -TemplateExists $Tpl -ProjectVersion $P -TemplateVersion $T -SkipActive $Skip |
            Should -Be $Expected
    }
}

Describe 'XML log [H2][M5]' {
    BeforeEach {
        $log = Join-Path $TestDrive "log_$(Get-Random)\ZPCBSpec_TD4PCB.xml"
    }

    It 'creates the log and the Document node in the v1.0.0 format' {
        $xml = Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a'
        Test-Path $log | Should -BeTrue
        $xml.Project.Project.Name | Should -Be 'P1'
        $n = Get-PcbLogDocument -Xml $xml -DocumentId 'TD4PCB.xlsx'
        $n.GetAttribute('SkipVersionValidation') | Should -Be 'False'
        $n.GetAttribute('SkippedVersion') | Should -Be '2024/01a'
    }

    It 'adds a second Document without touching the first' {
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a' | Out-Null
        $xml = Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4FPC.xlsx' -TemplateVersion 'V1.4'
        $xml.SelectNodes('//Document').Count | Should -Be 2
    }

    It 'skip applies only to the skipped template version (v1.0.0 skipped forever)' {
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a' | Out-Null
        Set-PcbSkip -Path $log -DocumentId 'TD4PCB.xlsx' -Version '2024/01a'
        $xml = [xml](Get-Content $log)
        $n = Get-PcbLogDocument -Xml $xml -DocumentId 'TD4PCB.xlsx'
        Test-PcbSkip -Node $n -TemplateVersion '2024/01a' | Should -BeTrue
        Test-PcbSkip -Node $n -TemplateVersion '2025/01a' | Should -BeFalse
    }

    It 'honours an existing v1.0.0 log entry while the template version is unchanged' {
        New-Item -ItemType Directory (Split-Path $log) -Force | Out-Null
        @'
<?xml version="1.0" encoding="UTF-8"?>
<Project>
  <Project Name="OLD">
    <Document ID="TD4PCB.xlsx" SkipVersionValidation="True" SkippedVersion="2024/01a" LoggedDateTime="2025/02/07 10:00 +01:00" />
  </Project>
</Project>
'@ | Set-Content $log -Encoding UTF8
        $xml = Get-PcbLog -Path $log -ProjectName 'OLD' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a'
        $n = Get-PcbLogDocument -Xml $xml -DocumentId 'TD4PCB.xlsx'
        Test-PcbSkip -Node $n -TemplateVersion '2024/01a' | Should -BeTrue
        Test-PcbSkip -Node $n -TemplateVersion '2024/02a' | Should -BeFalse
    }

    It 'Reset re-reads the file, so Documents added after startup are kept (v1.0.0 dropped them)' {
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a' | Out-Null
        Set-PcbSkip -Path $log -DocumentId 'TD4PCB.xlsx' -Version '2024/01a'
        # "main window" state captured here; later another data sheet is added
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4FPC.xlsx' -TemplateVersion 'V1.4' | Out-Null
        (Get-PcbSkipCount -Path $log) | Should -BeGreaterThan 0
        Reset-PcbSkip -Path $log | Should -Be 1
        $xml = [xml](Get-Content $log)
        $xml.SelectNodes('//Document').Count | Should -Be 2
        (Get-PcbSkipCount -Path $log) | Should -Be 0
    }

    It 'Reset on a missing log does nothing' {
        Reset-PcbSkip -Path (Join-Path $TestDrive 'nope.xml') | Should -Be 0
    }
}

Describe 'Update reminders switch [UI-9]' {
    BeforeEach { $log = Join-Path $TestDrive "rem_$(Get-Random)\ZPCBSpec_TD4PCB.xml" }

    It 'is On when there is no log, and for a log written before 1.2.0 (no attribute)' {
        Get-PcbVersionCheck -Path $log | Should -BeTrue
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a' | Out-Null
        Get-PcbVersionCheck -Path $log | Should -BeTrue
        Get-PcbReminderState -Path $log | Should -Be 'On'
    }

    It 'Off creates the log if needed and keeps the v1.0.0 structure' {
        Set-PcbVersionCheck -Path $log -ProjectName 'P1' -On $false
        Get-PcbVersionCheck -Path $log | Should -BeFalse
        Get-PcbReminderState -Path $log | Should -Be 'Off'
        $xml = [xml](Get-Content $log)
        $xml.Project.Project.Name | Should -Be 'P1'
        # Get-PcbLog still adds Documents to it
        $xml = Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4FPC.xlsx' -TemplateVersion 'V1.4'
        $xml.SelectNodes('//Document').Count | Should -Be 1
        Get-PcbVersionCheck -Path $log | Should -BeFalse
    }

    It 'Off skips every data sheet, even when a newer template is released' {
        Set-PcbVersionCheck -Path $log -ProjectName 'P1' -On $false
        foreach ($tpl in '2024/01a', '2030/01a') {
            $skip = (-not (Get-PcbVersionCheck -Path $log))
            Get-PcbAction -ProjectFileExists $true -ProjectVersion '2023/01a' -TemplateVersion $tpl -SkipActive $skip | Should -Be 'OpenExisting'
        }
    }

    It 'On clears every per-sheet "Don''t remind me" (like the original Reset)' {
        Get-PcbLog -Path $log -ProjectName 'P1' -DocumentId 'TD4PCB.xlsx' -TemplateVersion '2024/01a' | Out-Null
        Set-PcbSkip -Path $log -DocumentId 'TD4PCB.xlsx' -Version '2024/01a'
        Get-PcbReminderState -Path $log | Should -Be 'Partial'
        Set-PcbVersionCheck -Path $log -ProjectName 'P1' -On $false
        Get-PcbReminderState -Path $log | Should -Be 'Off'
        Set-PcbVersionCheck -Path $log -ProjectName 'P1' -On $true
        Get-PcbReminderState -Path $log | Should -Be 'On'
        (Get-PcbSkipCount -Path $log) | Should -Be 0
    }
}

Describe 'Backups [H4]' {
    It 'never reuses an existing backup name (v1.0.0 overwrote same-day backups)' {
        $dir = Join-Path $TestDrive 'bkp'; New-Item -ItemType Directory $dir -Force | Out-Null
        $now = Get-Date '2026-11-30 14:25:01'
        $p1 = New-PcbBackupPath -Directory $dir -FileName 'TD4PCB.xlsx' -Now $now
        Split-Path $p1 -Leaf | Should -Be '20261130_142501_TD4PCB.xlsx'
        Set-Content $p1 'first'
        $p2 = New-PcbBackupPath -Directory $dir -FileName 'TD4PCB.xlsx' -Now $now
        $p2 | Should -Not -Be $p1
        Split-Path $p2 -Leaf | Should -Be '20261130_142501_TD4PCB_2.xlsx'
    }

    It 'backup names are ignored by git like the v1.0.0 ones' {
        Push-Location (Split-Path $PSScriptRoot -Parent)
        try {
            git check-ignore -q '20261130_142501_TD4PCB.xlsx'; $LASTEXITCODE | Should -Be 0
            git check-ignore -q '20261130_142501_TD4PCB_2.xlsx'; $LASTEXITCODE | Should -Be 0
        }
        finally { Pop-Location }
    }
}

Describe 'Carry-over matching (pure) [CO-1][CO-2]' {
    BeforeAll {
        # build a field list like Get-PcbInputField does: rows of (label, code, values per input)
        function New-Form([object[]]$Rows) {
            $fields = foreach ($r in $Rows) {
                $col = 7
                foreach ($v in $r.Values) {
                    New-PcbInputField -Row $r.Row -Column $col -Address "$(ConvertTo-PcbColumnName $col)$($r.Row)" -ItemCode $r.Code -Label $r.Label -Value $v
                    $col += 4
                }
            }
            $list = @($fields); Set-PcbFieldKey -Field $list; $list
        }
        $oldRows = @(
            @{ Row = 20; Code = 'a1'; Label = 'Data package:'; Values = @('PKG-1') }
            @{ Row = 39; Code = ''; Label = 'Layertype:'; Values = @('Core', 'Prepreg') }
            @{ Row = 40; Code = ''; Label = ''; Values = @('1 oz') }              # continues 'Layertype'
            @{ Row = 137; Code = 'd6'; Label = 'Teardrops:'; Values = @('Yes') }
            @{ Row = 140; Code = 'd9'; Label = 'Empty field:'; Values = @($null) }
        )
    }

    It 'normalizes labels and drops version numbers (title row changes every release)' {
        ConvertTo-PcbLabelKey 'Cu layer thickness:' | Should -Be 'culayerthickness'
        ConvertTo-PcbLabelKey 'Technical Data Sheet Version 2024/01a' | Should -Be (ConvertTo-PcbLabelKey 'Technical Data Sheet Version 2025/02b')
        ConvertTo-PcbLabelKey 'Line e3' | Should -Be 'linee3'
    }

    It 'column names' {
        (ConvertTo-PcbColumnName 1), (ConvertTo-PcbColumnName 19), (ConvertTo-PcbColumnName 28), (ConvertTo-PcbColumnName 702) | Should -Be 'A', 'S', 'AB', 'ZZ'
    }

    It 'keys: label|code#ordinal, unlabeled rows continue the row above, duplicates get ~n' {
        $f = New-Form @(
            @{ Row = 39; Code = ''; Label = 'Layertype:'; Values = @('a', 'b') }
            @{ Row = 40; Code = ''; Label = ''; Values = @('c') }
            @{ Row = 41; Code = ''; Label = ''; Values = @('d') }
            @{ Row = 50; Code = ''; Label = 'Layertype:'; Values = @('e') })
        ($f | ForEach-Object Key) | Should -Be 'layertype|#1', 'layertype|#2', 'layertype|+1#1', 'layertype|+2#1', 'layertype|~2#1'
    }

    It 'same layout: copies changed values, skips equal and empty ones' {
        $old = New-Form $oldRows
        $new = New-Form ($oldRows | ForEach-Object { $r = $_.Clone(); $r.Values = @($r.Values | ForEach-Object { if ($_ -eq 'PKG-1') { 'PKG-1' } else { $null } }); $r })
        $result = Compare-PcbInputField -OldField $old -NewField $new
        ($result | Where-Object Key -eq 'datapackage|a1#1').Status | Should -Be 'Unchanged'
        ($result | Where-Object Key -eq 'layertype|+1#1').Status | Should -Be 'Copy'
        @($result | Where-Object Status -eq 'Empty').Count | Should -Be 1
        (Get-PcbCarryOverSummary -Result $result).Copied | Should -Be 4
    }

    It 'inserted row: every field below keeps its meaning at its new address' {
        $old = New-Form $oldRows
        $newRows = @($oldRows | ForEach-Object { $r = $_.Clone(); if ($r.Row -gt 20) { $r.Row++ }; $r.Values = @($null) * $r.Values.Count; $r }) +
        @(@{ Row = 21; Code = 'a1b'; Label = 'Data package revision:'; Values = @($null) })
        $result = Compare-PcbInputField -OldField $old -NewField (New-Form $newRows)
        $layer = $result | Where-Object Key -eq 'layertype|+1#1'
        $layer.OldAddress, $layer.NewAddress | Should -Be 'G40', 'G41'
        ($result | Where-Object Status -eq 'NewField').Label | Should -Be 'Data package revision:'
    }

    It 'removed row is reported with its old value; empty removed fields are not' {
        $old = New-Form $oldRows
        $new = New-Form @($oldRows | Where-Object { $_.Code -notin 'd6', 'd9' })
        $removed = @(Compare-PcbInputField -OldField $old -NewField $new | Where-Object Status -eq 'Removed')
        $removed.Count | Should -Be 1
        $removed[0].Label | Should -Be 'Teardrops:'
        $removed[0].OldValue | Should -Be 'Yes'
    }

    It 'renumbered item code (same label) and reworded label (same code) still match' {
        $old = New-Form @(@{ Row = 20; Code = 'a1'; Label = 'Data package:'; Values = @('X') }, @{ Row = 30; Code = 'b2'; Label = 'Surface finish:'; Values = @('ENIG') })
        $new = New-Form @(@{ Row = 20; Code = 'a2'; Label = 'Data package:'; Values = @($null) }, @{ Row = 30; Code = 'b2'; Label = 'Surface finish / plating:'; Values = @($null) })
        $result = Compare-PcbInputField -OldField $old -NewField $new
        @($result | Where-Object Status -eq 'Copy').Count | Should -Be 2
    }

    It 'value comparison: numbers numerically, text exactly, empty equals empty' {
        Test-PcbValueEqual 42.0 42 | Should -BeTrue
        Test-PcbValueEqual 'ENIG' 'enig' | Should -BeFalse
        Test-PcbValueEqual $null '  ' | Should -BeTrue
        Test-PcbValueEqual $true 'True' | Should -BeFalse
    }

    It 'HTML report: counters, attention first, values encoded' {
        $results = @(
            New-PcbFieldResult -Status 'Copied' -Old (New-PcbInputField -Row 5 -Address 'G5' -Label 'A') -New (New-PcbInputField -Row 5 -Address 'G5' -Label 'A') -OldValue 'x'
            New-PcbFieldResult -Status 'NeedsReview' -Old (New-PcbInputField -Row 9 -Address 'G9' -Label 'Surface <finish>') -New (New-PcbInputField -Row 9 -Address 'G9') -OldValue 'ENIG' -Reason 'not an option' -Options @('OSP', 'ImAg')
        )
        $html = ConvertTo-PcbReportHtml -Result $results -Title 'TD4PCB updated'
        $html | Should -Match '<b>1</b>carried over'
        $html | Should -Match '<b>1</b>need your attention'
        $html | Should -Match 'Surface &lt;finish&gt;'
        $html.IndexOf('Surface') | Should -BeLessThan $html.IndexOf("<td>A</td>")
        $html | Should -Match 'Options: OSP \| ImAg'
    }
}

Describe 'File lock detection [H1]' {
    It 'detects a file held open by another program' {
        $f = Join-Path $TestDrive 'locked.xlsx'; Set-Content $f 'x'
        Test-PcbFileLocked -Path $f | Should -BeFalse
        $fs = [IO.File]::Open($f, 'Open', 'ReadWrite', 'Read')   # how Excel holds a workbook
        try { Test-PcbFileLocked -Path $f | Should -BeTrue } finally { $fs.Close() }
        Test-PcbFileLocked -Path $f | Should -BeFalse
    }
}

Describe 'Configuration [M1][L4]' {
    AfterEach { Remove-TestSandboxEnv }
    It 'uses the production defaults' {
        Remove-TestSandboxEnv
        $cfg = Get-PcbConfig
        $cfg.RootDir | Should -Be 'C:\CAx\App\Userware\ZPCBSpec\'
        $cfg.Templates.Keys.Count | Should -Be 3
    }
    It 'honours ZPCBSPEC_ROOT and builds full template paths' {
        $env:ZPCBSPEC_ROOT = 'D:\X\Userware'
        $cfg = Get-PcbConfig
        $cfg.RootDir | Should -Be 'D:\X\Userware\'
        $d = New-PcbSheetContext -Project 'C:\Prj\P1' -DataSheet 'TD4PCB.xlsx' -Config $cfg
        $d.TemplateFile | Should -Be 'D:\X\Userware\TD4PCB.xlsx'
        $d.DataSheet | Should -Be 'TD4PCB.xlsx'
        $d.Name | Should -Be 'TD4PCB'
        $d.ProjectFile | Should -Be 'C:\Prj\P1\job\SV\App\PCBSpec\TD4PCB.xlsx'
        $d.LogFile | Should -Be 'C:\Prj\P1\job\SV\App\PCBSpec\ZPCBSpec_TD4PCB.xml'
    }
}

Describe 'XAML loading' {
    BeforeAll { $env:ZPCBSPEC_ICONS = Join-Path $TestDrive 'no-icons' }
    AfterAll { Remove-TestSandboxEnv }

    It 'loads <File> (kind <Kind>) without icons, themed, with all named controls [UI-1][RS-6]' -TestCases @(
        @{ File = 'MainWindow.xaml'; Kind = 'Main'; Controls = @('cardPcb', 'cardFlex', 'cardOvermold', 'pillPcb', 'pillTextFlex', 'imgApp', 'txtProject', 'btnOpenFolder', 'tglReminders', 'txtReminders', 'grdBusy', 'txtBusy', 'bdDemo', 'bdWarning', 'txtWarning') }
        @{ File = 'AddToProjectDialog.xaml'; Kind = 'AddToProject'; Controls = @('txtTitle', 'txtBody', 'txtFile', 'txtDetail', 'btnAdd', 'btnCancel') }
        @{ File = 'UpdateDialog.xaml'; Kind = 'UpdateDialog'; Controls = @('txtTitle', 'txtVerOld', 'txtVerNew', 'btnCarryOver', 'btnNewOnly', 'btnKeep', 'chkDontRemind', 'btnClose') }
        @{ File = 'AutofillConsentDialog.xaml'; Kind = 'AutofillConsent'; Controls = @('txtVersions', 'txtPreview', 'txtPreviewNote', 'bdPreview', 'txtStep1', 'txtStep2', 'chkAgree', 'btnStart', 'btnCancel') }
        @{ File = 'ProgressDialog.xaml'; Kind = 'Progress'; Controls = @('txtTitle', 'txtStep', 'pbProgress', 'expDetails', 'txtLog') }
        @{ File = 'ReportDialog.xaml'; Kind = 'Report'; Controls = @('txtTitle', 'txtSubtitle', 'txtCopied', 'txtReview', 'txtNew', 'txtRemoved', 'rbToCheck', 'rbAll', 'lstFields', 'txtEmpty', 'btnOpenReport', 'btnOpenFolder', 'btnDone') }
        @{ File = 'MessageDialog.xaml'; Kind = 'Message'; Controls = @('txtTitle', 'txtMessage', 'glyphIcon', 'btnPrimary', 'btnSecondary') }
    ) {
        $ui = Import-PcbXaml -Name ([IO.Path]::GetFileNameWithoutExtension($File))
        $ui.Window | Should -BeOfType [System.Windows.Window]
        $ui.Window.Tag | Should -Be $Kind
        $ui.Window.TryFindResource('PrimaryButton') | Should -BeOfType [System.Windows.Style]
        foreach ($c in $Controls) { $ui.Controls[$c] | Should -Not -BeNullOrEmpty -Because $c }
    }

    It 'MainWindow has no leftover off-screen controls [L1]' {
        $repo = Split-Path $PSScriptRoot -Parent
        $text = Get-Content "$repo\PCBSpec\ui\MainWindow.xaml" -Raw
        $text | Should -Not -Match 'btn_create_design|grd_testmode|txt_user_sap_server'
    }

    It 'data sheet cards are real buttons (keyboard and screen reader) with names [UI-2]' {
        $ui = Import-PcbXaml -Name 'MainWindow'
        foreach ($c in $ui.Controls.cardPcb, $ui.Controls.cardFlex, $ui.Controls.cardOvermold) {
            $c | Should -BeOfType [System.Windows.Controls.Button]
            $c.IsTabStop | Should -BeTrue
            [System.Windows.Automation.AutomationProperties]::GetName($c) | Should -Not -BeNullOrEmpty
        }
    }

    It 'theme text colors meet WCAG AA contrast (4.5:1) on their backgrounds [UI-1]' {
        $repo = Split-Path $PSScriptRoot -Parent
        $theme = [Windows.Markup.XamlReader]::Parse((Get-Content "$repo\PCBSpec\ui\Theme.xaml" -Raw))
        function L($b) { $c = $b.Color; $f = { param($v) $s = $v / 255; if ($s -le 0.03928) { $s / 12.92 } else { [Math]::Pow(($s + 0.055) / 1.055, 2.4) } }
            0.2126 * (& $f $c.R) + 0.7152 * (& $f $c.G) + 0.0722 * (& $f $c.B) }
        function Ratio($a, $b) { $x = L $theme[$a]; $y = L $theme[$b]; ([Math]::Max($x, $y) + 0.05) / ([Math]::Min($x, $y) + 0.05) }
        foreach ($pair in @(
                @('TextPrimaryBrush', 'PageBrush'), @('TextSecondaryBrush', 'SurfaceBrush'), @('TextSecondaryBrush', 'PageBrush'),
                @('AccentBrush', 'SurfaceBrush'), @('AccentBrush', 'AccentSubtleBrush'), @('TextOnAccentBrush', 'AccentBrush'),
                @('SuccessBrush', 'SuccessBgBrush'), @('WarningBrush', 'WarningBgBrush'), @('ErrorBrush', 'ErrorBgBrush'),
                @('TextSecondaryBrush', 'NeutralBgBrush'))) {
            Ratio $pair[0] $pair[1] | Should -BeGreaterOrEqual 4.5 -Because "$($pair[0]) on $($pair[1])"
        }
        # WCAG 1.4.11 non-text contrast: checkbox outline must be >= 3:1
        Ratio 'ControlBorderBrush' 'SurfaceBrush' | Should -BeGreaterOrEqual 3.0
        Ratio 'ControlBorderBrush' 'WarningBgBrush' | Should -BeGreaterOrEqual 3.0
    }
}

Describe 'Status cards Get-PcbCardStatus [UI-4]' {
    It '<Case> -> <State>' -TestCases @(
        @{ Case = 'scan running'; S = $null; State = 'Loading'; Text = 'Checking...' }
        @{ Case = 'not in project'; S = @{ ProjectExists = $false; TemplateExists = $true; ProjectVersion = $null; TemplateVersion = '2024/01a' }; State = 'Missing'; Text = 'Not in this project yet' }
        @{ Case = 'template missing'; S = @{ ProjectExists = $false; TemplateExists = $false }; State = 'TemplateMissing'; Text = 'Template missing*' }
        @{ Case = 'outdated'; S = @{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = '2023/01a'; TemplateVersion = '2024/01a' }; State = 'Outdated'; Text = 'Update available  2023/01a*2024/01a' }
        @{ Case = 'current'; S = @{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = 'V1.4'; TemplateVersion = 'V1.4' }; State = 'Current'; Text = 'Up to date  V1.4' }
        @{ Case = 'project newer'; S = @{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = '2025/01a'; TemplateVersion = '2024/01a' }; State = 'Current'; Text = 'Up to date  2025/01a' }
        @{ Case = 'reminder off'; S = @{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = '2023/01a'; TemplateVersion = '2024/01a'; SkipActive = $true }; State = 'ReminderOff'; Text = 'Reminders off  2023/01a, newer 2024/01a*' }
        @{ Case = 'reminders off, file current'; S = @{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = '2024/01a'; TemplateVersion = '2024/01a'; SkipActive = $true }; State = 'Current'; Text = 'Up to date  2024/01a' }
        @{ Case = 'unreadable file'; S = @{ ProjectExists = $true; TemplateExists = $true; Error = $true }; State = 'Error'; Text = 'Could not read*' }
    ) {
        $status = if ($S) { [PSCustomObject]$S } else { $null }
        $r = Get-PcbCardStatus -Status $status
        $r.State | Should -Be $State
        $r.Text | Should -BeLike $Text
        $r.Glyph.Length | Should -Be 1
    }

    It 'every status uses brushes that exist in the theme' {
        $repo = Split-Path $PSScriptRoot -Parent
        $theme = [Windows.Markup.XamlReader]::Parse((Get-Content "$repo\PCBSpec\ui\Theme.xaml" -Raw))
        $all = @($null) + @(
            [PSCustomObject]@{ ProjectExists = $false; TemplateExists = $true; TemplateVersion = 'x' },
            [PSCustomObject]@{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = '2023/01a'; TemplateVersion = '2024/01a' },
            [PSCustomObject]@{ ProjectExists = $true; TemplateExists = $true; ProjectVersion = 'V1'; TemplateVersion = 'V1' })
        foreach ($s in $all) {
            $r = Get-PcbCardStatus -Status $s
            $theme.Contains($r.Foreground) | Should -BeTrue
            $theme.Contains($r.Background) | Should -BeTrue
        }
    }
}

Describe 'Message dialog [UI-6]' {
    It 'maps <Buttons>/<Icon> to buttons and default answer' -TestCases @(
        @{ Buttons = 'OK'; Icon = 'Information'; Primary = 'OK'; Secondary = $false; Default = 'OK' }
        @{ Buttons = 'YesNo'; Icon = 'Question'; Primary = 'Yes'; Secondary = $true; Default = 'No' }
        @{ Buttons = 'OK'; Icon = 'Error'; Primary = 'OK'; Secondary = $false; Default = 'OK' }
    ) {
        $d = New-PcbMessageDialog -Text 'Body' -Title 'Head' -Buttons $Buttons -Icon $Icon
        $d.Tag | Should -Be 'Message'
        $d.FindName('txtTitle').Text | Should -Be 'Head'
        $d.FindName('btnPrimary').Content | Should -Be $Primary
        ($d.FindName('btnSecondary').Visibility -eq 'Visible') | Should -Be $Secondary
        [string](Get-PcbDialogResult -Window $d) | Should -Be $Default
    }
}

Describe 'Bundled icons [UI-3]' {
    BeforeAll { $iconDir = Join-Path (Split-Path $PSScriptRoot -Parent) 'PCBSpec\ui\icons' }

    It '<Name> exists in every size' -TestCases @(@{ Name = 'app' }, @{ Name = 'pcb' }, @{ Name = 'flex' }) {
        foreach ($f in "$Name.png", "$($Name)_96.png", "$($Name)_64.png", "$($Name)_48.png", "$($Name)_32.png") {
            Test-Path (Join-Path $iconDir $f) | Should -BeTrue -Because $f
        }
        $img = [System.Drawing.Image]::FromFile((Join-Path $iconDir "$Name.png"))
        try { $img.Width | Should -Be 256; $img.Height | Should -Be 256; [System.Drawing.Image]::IsAlphaPixelFormat($img.PixelFormat) | Should -BeTrue }
        finally { $img.Dispose() }
    }

    It 'app.ico is a valid icon with 6 sizes' {
        $bytes = [IO.File]::ReadAllBytes((Join-Path $iconDir 'app.ico'))
        [BitConverter]::ToUInt16($bytes, 2) | Should -Be 1      # type = icon
        [BitConverter]::ToUInt16($bytes, 4) | Should -Be 6      # image count
        $frame = [System.Windows.Media.Imaging.BitmapDecoder]::Create([Uri](Join-Path $iconDir 'app.ico'), 'None', 'OnLoad')
        $frame.Frames.Count | Should -Be 6
    }

    It 'every data sheet in the config has an icon file or a glyph fallback' {
        foreach ($t in (Get-PcbConfig).Templates.Values) {
            $t.Card | Should -BeIn 'Pcb', 'Flex', 'Overmold'
            $t.Icon | Should -Match '\.png$'
        }
    }
}

Describe 'Module and coding standard [RS]' {
    It 'module version equals the VERSION file' {
        $repo = Split-Path $PSScriptRoot -Parent
        $manifest = Import-PowerShellDataFile (Join-Path $repo 'PCBSpec\PCBSpec.psd1')
        $manifest.ModuleVersion | Should -Be (Get-Content (Join-Path $repo 'VERSION') -TotalCount 1).Trim()
    }

    It 'exports only Verb-Pcb* functions with approved verbs and help' {
        $approved = (Get-Verb).Verb
        foreach ($cmd in Get-Command -Module PCBSpec) {
            $cmd.Name | Should -Match '^[A-Z][a-z]+-Pcb[A-Z]'
            $cmd.Verb | Should -BeIn $approved -Because $cmd.Name
            (Get-Help $cmd.Name).Synopsis | Should -Not -Match "^\s*$([regex]::Escape($cmd.Name))" -Because "$($cmd.Name) needs a .SYNOPSIS"
        }
    }

    It 'the manifest export list matches the module functions' {
        $repo = Split-Path $PSScriptRoot -Parent
        $listed = (Import-PowerShellDataFile (Join-Path $repo 'PCBSpec\PCBSpec.psd1')).FunctionsToExport | Sort-Object
        $defined = foreach ($f in Get-ChildItem (Join-Path $repo 'PCBSpec') -Filter *.ps1) { [regex]::Matches([IO.File]::ReadAllText($f.FullName), '(?m)^function ([A-Za-z]+-Pcb[A-Za-z]+)') | ForEach-Object { $_.Groups[1].Value } }
        ($defined | Sort-Object) -join ',' | Should -Be ($listed -join ',')
    }

    It 'code follows the analyzer rules (PSScriptAnalyzerSettings.psd1)' {
        $repo = Split-Path $PSScriptRoot -Parent
        Import-Module PSScriptAnalyzer -MinimumVersion 1.24
        $files = @(Get-ChildItem (Join-Path $repo 'PCBSpec') -Filter *.ps*1) + @(Get-Item (Join-Path $repo 'ZPCBSpec_TD4PCB.ps1')) + @(Get-ChildItem (Join-Path $repo 'tools') -Filter *.ps1)
        $issues = foreach ($f in $files) { Invoke-ScriptAnalyzer -Path $f.FullName -Settings (Join-Path $repo 'PSScriptAnalyzerSettings.psd1') }
        ($issues | ForEach-Object { "$(Split-Path $_.ScriptPath -Leaf):$($_.Line) $($_.RuleName) $($_.Message)" }) -join "`n" | Should -BeNullOrEmpty
    }

    It 'no non-ASCII characters in .ps1 files (PowerShell 5.1 reads them as ANSI)' {
        $repo = Split-Path $PSScriptRoot -Parent
        $files = Get-ChildItem $repo -Recurse -Filter *.ps1 | Where-Object FullName -notmatch '\\(sandbox|output)\\'
        foreach ($f in $files) { [IO.File]::ReadAllText($f.FullName) | Should -Not -Match '[^\x00-\x7F]' -Because $f.Name }
    }
}

Describe 'Shipped templates contain no private data [GH-3]' {
    # [GH-3] the repository ships synthetic templates (tools\New-SampleTemplates.ps1); company
    # templates carry comments with names, links to internal sites, sensitivity labels ...
    It '<Name> has no comments, links, images, custom properties or save path, and names no person' -TestCases @(
        @{ Name = 'TD4PCB.xlsx' }, @{ Name = 'TD4PCB-Overmold.xlsx' }, @{ Name = 'TD4FPC.xlsx' }
    ) {
        $archive = Open-PcbXlsx -Path (Join-Path (Split-Path $PSScriptRoot -Parent) $Name)
        try {
            $parts = @($archive.Entries | ForEach-Object FullName)
            @($parts | Where-Object { $_ -match '^(xl/comments|xl/externalLinks/|xl/media/|xl/threadedComments/|xl/persons/|customXml/|docProps/custom\.xml)' }) | Should -BeNullOrEmpty
            $core = Read-PcbXlsxPart -Archive $archive -Name 'docProps/core.xml'
            $core.coreProperties.creator | Should -Be 'PCB Spec sample template'
            $core.coreProperties.lastModifiedBy | Should -Be 'PCB Spec sample template'
            (Read-PcbXlsxPart -Archive $archive -Name 'docProps/app.xml').OuterXml | Should -Not -Match '<Company>[^<]'
            (Read-PcbXlsxPart -Archive $archive -Name 'xl/workbook.xml').OuterXml | Should -Not -Match 'absPath'
        }
        finally { $archive.Dispose() }
    }
}

Describe 'README video storyboard [GH-10]' {
    # the video's "Under the hood" panel quotes code by file + function + regex, never by line
    # number: a refactor that breaks a callout fails here, not in the next recording
    It 'every callout resolves to lines of its function' {
        $root = Split-Path $PSScriptRoot -Parent
        . (Join-Path $root 'video\CodeExcerpt.ps1')
        $board = Get-Content (Join-Path $root 'video\storyboard.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        $callouts = @($board.segments | ForEach-Object { $_.panel.callouts } | Where-Object { $_ })
        $callouts.Count | Should -BeGreaterThan 5
        foreach ($callout in $callouts) {
            $excerpt = Get-PcbCodeExcerpt -Root $root -File $callout.file -Function $callout.function -Match $callout.match
            @($excerpt.Lines | Where-Object Hot).Count | Should -BeGreaterOrEqual @($callout.match).Count -Because "$($callout.function)"
        }
    }
}