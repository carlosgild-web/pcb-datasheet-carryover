# The v1.2.0 fixed-range copy vs the 2.x carry-over, on the sample templates (tag: Excel)
# Version: 2.1.0
# History:
# 2026-12-02 v2.1.0 - [GH-7] Initial version: runs tests\Compare-Versions.ps1 and checks that 2.x
#                     beats the old copy on every measure and matches docs\comparison\results.json.

BeforeAll {
    $repo = Split-Path $PSScriptRoot -Parent
    $run = & (Join-Path $PSScriptRoot 'Compare-Versions.ps1') -PassThru 6>$null
    $published = Get-Content (Join-Path $repo 'docs\comparison\results.json') -Raw | ConvertFrom-Json
}

Describe 'Old copy vs carry-over [GH-7]' -Tag 'Excel' {
    It 'puts more values in the right field' {
        $run.carryover.right_field | Should -BeGreaterThan $run.legacy.right_field
    }
    It 'leaves no input that Excel rejects' {
        $run.carryover.rejected_by_excel | Should -Be 0
        $run.legacy.rejected_by_excel | Should -BeGreaterThan 0
    }
    It 'keeps every template formula' {
        $run.carryover.formulas | Should -Be $run.template_formulas
    }
    It 'accounts for every value: carried over or reported to the user' {
        $reported = @($run.fields_to_check | Where-Object { $_.old_cell }).Count
        ($run.carryover.right_field + $reported) | Should -BeGreaterOrEqual $run.expected_values
    }
    It 'gives the numbers published in docs\comparison\results.json' {
        foreach ($side in 'legacy', 'carryover') {
            foreach ($k in 'right_field', 'rejected_by_excel', 'formulas', 'cells_written') {
                $run.$side.$k | Should -Be $published.$side.$k -Because "$side.$k"
            }
        }
        $run.expected_values | Should -Be $published.expected_values
    }
}
