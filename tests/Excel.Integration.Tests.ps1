# Integration tests with real Excel and the sample templates (tag: Excel)
# Version: 2.1.0
# History:
# 2026-11-30 v1.1.0 - Initial version.
# 2026-11-30 v1.2.0 - [UI-4] project status scan (direct and background runspace).
# 2026-11-30 v2.0.0 - [RS-10] PCBSpec module API and camelCase control names.
# 2026-11-30 v2.0.0 - [CO] xlsx reader and carry-over to a changed version (replaces the fixed-range copy tests).
# 2026-12-02 v2.1.0 - [GH-3] field counts of the synthetic sample template (287 fields); checks its dependent dropdown.

BeforeAll {
    $repo = Split-Path $PSScriptRoot -Parent
    . "$PSScriptRoot\TestHelpers.ps1"
    $sb = New-TestSandbox -Root (Join-Path $TestDrive 'sb')
    $cfg = Get-PcbConfig
    $excelBefore = Get-ExcelPids
}

AfterAll { Remove-TestSandboxEnv }

Describe 'Reading template versions [M8]' -Tag 'Excel' {
    It 'reads all three templates with one hidden Excel' {
        $items = foreach ($t in 'TD4PCB.xlsx', 'TD4FPC.xlsx', 'TD4PCB-Overmold.xlsx') {
            [PSCustomObject]@{ Path = Join-Path $sb.Userware $t; Info = $cfg.Templates[$t] }
        }
        $v = Get-PcbFileVersion -Items $items
        $v[(Join-Path $sb.Userware 'TD4PCB.xlsx')] | Should -Be '2024/01a'
        $v[(Join-Path $sb.Userware 'TD4FPC.xlsx')] | Should -Be 'V1.4'
        $v[(Join-Path $sb.Userware 'TD4PCB-Overmold.xlsx')] | Should -Be '2025_ver01'
    }

    It 'returns $null for a missing file without failing' {
        $p = Join-Path $sb.Userware 'missing.xlsx'
        $v = Get-PcbFileVersion -Items @([PSCustomObject]@{ Path = $p; Info = $cfg.Templates['TD4PCB.xlsx'] })
        $v[$p] | Should -BeNullOrEmpty
    }

    It 'still reads a file the user has open in Excel (no hidden "file in use" prompt)' {
        $p = Join-Path $sb.Userware 'TD4PCB.xlsx'
        $fs = [IO.File]::Open($p, 'Open', 'ReadWrite', 'Read')
        try {
            $v = Get-PcbFileVersion -Items @([PSCustomObject]@{ Path = $p; Info = $cfg.Templates['TD4PCB.xlsx'] })
            $v[$p] | Should -Be '2024/01a'
        }
        finally { $fs.Close() }
    }
}

Describe 'Reading .xlsx without Excel [CO-6]' -Tag 'Excel' {
    # [GH-3] counts of the sample template (tools\New-SampleTemplates.ps1)
    It 'finds the 287 input fields of TD4PCB 2024/01a, with their dropdowns, in a few seconds' {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $fields = Get-PcbInputField -Path (Join-Path $sb.Userware 'TD4PCB.xlsx') -Sheet 'INPUT_Mask' -Area 'A1:S200'
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 10
        $fields.Count | Should -Be 287
        @($fields | Where-Object ValidationType -eq 3).Count | Should -BeGreaterThan 150
        ($fields | Where-Object Address -eq 'G29').ValidationFormula | Should -Be '=INDIRECT($G$28)'   # dependent dropdown
        ($fields | Where-Object Address -eq 'G41').Label | Should -Be 'Cu layer thickness:'
        ($fields | Where-Object Address -eq 'G39').Label | Should -Be ''               # formula label: not used in keys
        ($fields | Where-Object Address -eq 'G39').Caption | Should -Be 'Layertype:'     # ... but shown to the user
        ($fields | Where-Object Address -eq 'R7').ValidationFormula | Should -Be '=Responsible'
        @($fields | Where-Object Key -match '20\d\d').Count | Should -Be 0     # no version in any key
    }

    It 'reads a file that is open in Excel' {
        $path = Join-Path $sb.Userware 'TD4PCB.xlsx'
        $fs = [IO.File]::Open($path, 'Open', 'ReadWrite', 'Read')
        try { @(Get-PcbInputField -Path $path -Sheet 'INPUT_Mask' -Area 'A1:S200').Count | Should -Be 287 }
        finally { $fs.Close() }
    }
}

Describe 'Carry-over to a changed template version [CO-2][CO-3][CO-4]' -Tag 'Excel' {
    BeforeAll {
        $info = $cfg.Templates['TD4PCB.xlsx']
        $next = Join-Path $sb.SpecDir 'next_TD4PCB.xlsx'
        $old = Join-Path $sb.SpecDir 'old_TD4PCB.xlsx'
        $target = Join-Path $sb.SpecDir 'target_TD4PCB.xlsx'
        $changes = New-PcbNextTemplate -Template (Join-Path $sb.Userware 'TD4PCB.xlsx') -Destination $next
        $written = New-OldTD4PCB -Template (Join-Path $sb.Userware 'TD4PCB.xlsx') -Destination $old
        $plan = Get-PcbCarryOverPlan -OldFile $old -TemplateFile $next -Info $info
        Copy-Item $next $target
        $result = Copy-PcbInputValue -OldFile $old -TargetFile $target -Info $info
        $after = @{}
        foreach ($f in (Get-PcbInputField -Path $target -Sheet $info.InputSheet -Area $info.InputArea)) { $after[$f.Address] = $f }
        $summary = Get-PcbCarryOverSummary -Result $result
    }

    It 'the fixture is a realistic, filled-in old file (more than 200 fields)' {
        $written.Count | Should -BeGreaterThan 200
    }

    It 'preview: 2 new fields, 2 removed, and predicts the 2 values the new version rejects' {
        $plan.Summary.NewField | Should -Be 2
        $plan.Summary.Removed | Should -Be 2
        $plan.LikelyIssues | Should -Be 2
    }

    It 'a field moved by the inserted row is carried to its NEW address' {
        $moved = $result | Where-Object { $_.Label -eq 'Cu layer thickness:' -and $_.Status -eq 'Copied' } | Select-Object -First 1
        $moved.NewAddress | Should -Not -Be $moved.OldAddress
        [int]($moved.NewAddress -replace '\D') | Should -Be ([int]($moved.OldAddress -replace '\D') + 1)
        Test-PcbValueEqual $after[$moved.NewAddress].Value $moved.OldValue | Should -BeTrue
    }

    It 'every carried-over value is in the new file' {
        foreach ($item in ($result | Where-Object Status -eq 'Copied')) {
            Test-PcbValueEqual $after[$item.NewAddress].Value $item.OldValue | Should -BeTrue -Because "$($item.Label) $($item.NewAddress)"
        }
        $summary.Copied | Should -BeGreaterThan 200
    }

    It 'new field and removed field are reported' {
        ($result | Where-Object Status -eq 'NewField' | Select-Object -First 1).Label | Should -Be $changes.NewFieldLabel
        $removed = @($result | Where-Object Status -eq 'Removed')
        $removed.Count | Should -Be 2
        $removed[0].Label | Should -Be $changes.RemovedLabel
    }

    It 'a value no longer in the dropdown is NOT written, and the options are listed' {
        $item = $result | Where-Object { $_.Label -eq $changes.OptionsRemovedFor -and $_.Status -eq 'NeedsReview' } | Select-Object -First 1
        $item | Should -Not -BeNullOrEmpty
        $item.Reason | Should -Match 'not one of the options'
        @($item.Options).Count | Should -BeGreaterThan 0
        Test-PcbValueEqual $after[$item.NewAddress].Value $item.OldValue | Should -BeFalse
    }

    It 'a number outside the new range is NOT written, and the range is explained' {
        $item = $result | Where-Object { $_.Label -eq $changes.RangeChangedFor -and $_.Status -eq 'NeedsReview' } | Select-Object -First 1
        $item.Reason | Should -Match 'outside the allowed range.*1000.*2000'
    }

    It 'Excel accepts every input of the result (no broken dropdown values), formulas and protection intact' {
        $xl = New-PcbExcel
        try {
            $wb = $xl.App.Workbooks.Open($target, 0, $true)
            $ws = $wb.Sheets.Item($info.InputSheet)
            # fields reported for review keep the template value, which may itself not fit a changed rule
            $review = @($result | Where-Object Status -eq 'NeedsReview' | ForEach-Object NewAddress)
            $invalid = @(foreach ($f in $after.Values) { if ($f.Address -notin $review -and -not $ws.Range($f.Address).Validation.Value) { $f.Address } })
            $invalid | Should -BeNullOrEmpty
            $ws.ProtectContents | Should -BeTrue
            $wb.Sheets.Item($info.VersionSheet).Cells.Item($info.VersionRow, $info.VersionCol).Value2 | Should -Be '2025/01a'
            $wb.Close($false)
        }
        finally { Close-PcbExcel $xl }
        $formulas = { param($file) $d = Read-PcbXlsxSheet -Path $file -Sheet $info.InputSheet; @($d.Cells.Values | Where-Object HasFormula).Count }
        & $formulas $target | Should -Be (& $formulas $next)
    }

    It 'returns the result list (no stray output) even when the progress callback writes output' {
        $target2 = Join-Path $sb.SpecDir 'target2_TD4PCB.xlsx'
        Copy-Item (Join-Path $sb.Userware 'TD4PCB.xlsx') $target2
        $r2 = @(Copy-PcbInputValue -OldFile $old -TargetFile $target2 -Info $info -OnProgress { param($m, $p) 'noise'; $null })
        @($r2 | Where-Object { $_ -isnot [PSCustomObject] -or -not $_.PSObject.Properties['Status'] }).Count | Should -Be 0
        # same layout: the only values to check are the ones already invalid in the old file
        foreach ($item in ($r2 | Where-Object Status -eq 'NeedsReview')) { $item.Reason | Should -Match '^Already not valid in your old file' }
    }
}
Describe 'Project status scan [UI-4]' -Tag 'Excel' {
    BeforeAll {
        $prj = Join-Path $TestDrive 'scan\Prj\SCAN'
        $dir = Join-Path $prj 'job\SV\App\PCBSpec'
        New-Item -ItemType Directory $dir -Force | Out-Null
        New-OldTD4PCB -Template (Join-Path $sb.Userware 'TD4PCB.xlsx') -Destination (Join-Path $dir 'TD4PCB.xlsx') | Out-Null
        Copy-Item (Join-Path $sb.Userware 'TD4FPC.xlsx') $dir
    }

    It 'reads every data sheet of a project in one pass' {
        $s = Get-PcbProjectStatus -Project $prj
        $s['TD4PCB.xlsx'].ProjectVersion | Should -Be '2023/01a'
        $s['TD4PCB.xlsx'].TemplateVersion | Should -Be '2024/01a'
        $s['TD4FPC.xlsx'].ProjectVersion | Should -Be 'V1.4'
        $s['TD4PCB-Overmold.xlsx'].ProjectExists | Should -BeFalse
        $s['TD4PCB-Overmold.xlsx'].TemplateVersion | Should -Be '2025_ver01'
        (Get-PcbCardStatus $s['TD4PCB.xlsx']).State | Should -Be 'Outdated'
        (Get-PcbCardStatus $s['TD4FPC.xlsx']).State | Should -Be 'Current'
        (Get-PcbCardStatus $s['TD4PCB-Overmold.xlsx']).State | Should -Be 'Missing'
        Test-Path (Join-Path $dir 'ZPCBSpec_TD4PCB.xml') | Should -BeFalse   # the scan never writes
    }

    It 'gives the same result in a background runspace without blocking the caller' {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $scan = Start-PcbStatusScan -Project $prj
        $sw.ElapsedMilliseconds | Should -BeLessThan 1500       # returns immediately
        Wait-PcbStatusScan -Scan $scan -TimeoutSec 120 | Should -BeTrue
        $scan.Error | Should -BeNullOrEmpty
        $scan.Results['TD4PCB.xlsx'].ProjectVersion | Should -Be '2023/01a'
        Stop-PcbStatusScan $scan
    }
}

Describe 'Demo design [UI-8]' -Tag 'Excel' {
    It 'New-PcbDemoDesign builds the three scenarios (outdated, current, missing)' {
        $demo = New-PcbDemoDesign -Root (Join-Path $TestDrive 'demo')
        $demo.Project | Should -Match 'DEMO_PCB_CTRL_V01$'
        $saved = $env:ZPCBSPEC_ROOT
        try {
            $env:ZPCBSPEC_ROOT = $demo.Userware
            $s = Get-PcbProjectStatus -Project $demo.Project
            (Get-PcbCardStatus $s['TD4PCB.xlsx']).State | Should -Be 'Outdated'
            (Get-PcbCardStatus $s['TD4FPC.xlsx']).State | Should -Be 'Current'
            (Get-PcbCardStatus $s['TD4PCB-Overmold.xlsx']).State | Should -Be 'Missing'
        }
        finally { $env:ZPCBSPEC_ROOT = $saved }
        # second call keeps the existing (possibly modified) design; -Reset rebuilds it
        Set-Content (Join-Path $demo.SpecDir 'marker.txt') 'x'
        New-PcbDemoDesign -Root (Join-Path $TestDrive 'demo') | Out-Null
        Test-Path (Join-Path $demo.SpecDir 'marker.txt') | Should -BeTrue
        New-PcbDemoDesign -Root (Join-Path $TestDrive 'demo') -Reset | Out-Null
        Test-Path (Join-Path $demo.SpecDir 'marker.txt') | Should -BeFalse
    }
}

Describe 'Excel process hygiene [H1][L2]' -Tag 'Excel' {
    It 'leaves no hidden Excel processes behind and never stops pre-existing ones' {
        Start-Sleep -Seconds 2
        $now = Get-ExcelPids
        @($now | Where-Object { $_ -notin $excelBefore }) | Should -BeNullOrEmpty
        @($excelBefore | Where-Object { $_ -notin $now }) | Should -BeNullOrEmpty
    }
}
