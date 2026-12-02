# Before/after evidence: the v1.2.0 fixed-range copy vs the 2.0 carry-over, on the sample templates
# Version: 2.1.0
# History:
# 2026-11-30 v1.1.0 - Initial version (Compare-V100.ps1: v1.0.0 vs v1.1.0 bug fixes).
# 2026-11-30 v2.0.0 - [CO-9] Replaces Compare-V100.ps1: compares the COPY on a changed template
#                     version (synthetic 2025/01a) - correct placement, valid dropdowns, formulas,
#                     and what the user is told.
# 2026-12-02 v2.1.0 - [GH-7] Runs on the synthetic sample TD4PCB.xlsx and takes the v1.2.0 copy
#                     from tests\legacy\LegacyCopy.ps1 (no git tag needed). -Report writes
#                     docs\comparison\results.json and the table in docs\comparison.md.
#
# Usage: .\tests\Compare-Versions.ps1 [-Report] [-PassThru]   (needs Excel, about 1-2 minutes)
# Work happens in a temp folder; only -Report writes into docs\.

[CmdletBinding()]
param(
    [switch]$Report,
    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $repo 'PCBSpec\PCBSpec.psd1') -Force
. (Join-Path $PSScriptRoot 'legacy\LegacyCopy.ps1')
$info = (Get-PcbConfig).Templates['TD4PCB.xlsx']
$tmp = Join-Path $env:TEMP "pcbspec_compare_$(Get-Random)"
New-Item -ItemType Directory $tmp | Out-Null

function Measure-Result([string]$File, [object[]]$Expected) {
    # Expected: carry-over plan items (old value + the address it SHOULD land on)
    $now = @{}
    foreach ($f in (Get-PcbInputField -Path $File -Sheet $info.InputSheet -Area $info.InputArea)) { $now[$f.Address] = $f }
    $correct = @($Expected | Where-Object { $now.ContainsKey($_.NewAddress) -and (Test-PcbValueEqual $now[$_.NewAddress].Value $_.OldValue) }).Count
    $invalid = 0
    $excel = New-PcbExcel
    try {
        $book = $excel.App.Workbooks.Open($File, 0, $true)
        $sheet = $book.Sheets.Item($info.InputSheet)
        foreach ($f in $now.Values) { if (-not $sheet.Range($f.Address).Validation.Value) { $invalid++ } }
        $book.Close($false)
    }
    finally { Close-PcbExcel $excel }
    $formulas = @((Read-PcbXlsxSheet -Path $File -Sheet $info.InputSheet).Cells.Values | Where-Object HasFormula).Count
    [PSCustomObject]@{ Correct = $correct; Invalid = $invalid; Formulas = $formulas }
}

try {
    Write-Host 'Preparing: TD4PCB 2025/01a and a filled-in 2023/01a project file, from the sample template ...' -ForegroundColor DarkGray
    $next = Join-Path $tmp 'TD4PCB_2025.xlsx'
    $old = Join-Path $tmp 'project_2023.xlsx'
    New-PcbNextTemplate -Template (Join-Path $repo 'TD4PCB.xlsx') -Destination $next | Out-Null
    New-PcbDemoProjectFile -Template (Join-Path $repo 'TD4PCB.xlsx') -Destination $old | Out-Null
    $plan = Get-PcbCarryOverPlan -OldFile $old -TemplateFile $next -Info $info
    $expected = @($plan.Result | Where-Object Status -eq 'Copy')
    $templateFormulas = @((Read-PcbXlsxSheet -Path $next -Sheet $info.InputSheet).Cells.Values | Where-Object HasFormula).Count

    Write-Host 'Running the v1.2.0 fixed-range copy (tests\legacy\LegacyCopy.ps1) ...' -ForegroundColor DarkGray
    $v12File = Join-Path $tmp 'v12_result.xlsx'
    Copy-Item $next $v12File
    $v12 = Copy-LegacyRange -SourcePath $old -DestinationPath $v12File
    $v12Measure = Measure-Result -File $v12File -Expected $expected

    Write-Host 'Running the 2.0 carry-over ...' -ForegroundColor DarkGray
    $v20File = Join-Path $tmp 'v20_result.xlsx'
    Copy-Item $next $v20File
    $v20 = Copy-PcbInputValue -OldFile $old -TargetFile $v20File -Info $info
    $v20Measure = Measure-Result -File $v20File -Expected $expected
    $summary = Get-PcbCarryOverSummary -Result $v20
    $attention = @($v20 | Where-Object { Test-PcbNeedsAttention $_ } | ForEach-Object {
            [ordered]@{ status = (Get-PcbStatusText $_.Status); field = $_.Caption; old_cell = $_.OldAddress; new_cell = $_.NewAddress; old_value = [string]$_.OldValue }
        })

    $result = [ordered]@{
        scenario         = 'Sample TD4PCB 2023/01a (every field filled) carried into 2025/01a: 1 row inserted, 1 row deleted, 1 dropdown option removed, 1 number range changed'
        expected_values  = $expected.Count
        template_formulas = $templateFormulas
        legacy           = [ordered]@{ version = '1.2.0'; right_field = $v12Measure.Correct; rejected_by_excel = $v12Measure.Invalid; formulas = $v12Measure.Formulas; cells_written = $v12.Copied.Count; user_told = 'rows 1-4, 6-8, 17, 37-38, 103-121, 173+ are not copied' }
        carryover        = [ordered]@{ version = '2.x'; right_field = $v20Measure.Correct; rejected_by_excel = $v20Measure.Invalid; formulas = $v20Measure.Formulas; cells_written = $summary.Copied; to_check = $summary.NeedsReview; new_fields = $summary.NewField; removed = $summary.Removed; user_told = 'each field to check, with the reason and the allowed options' }
        fields_to_check  = $attention
    }

    $rows = @(
        [PSCustomObject]@{ Check = "Values that landed in the right field (of $($expected.Count))"; 'v1.2.0' = $v12Measure.Correct; '2.x' = $v20Measure.Correct }
        [PSCustomObject]@{ Check = 'Inputs Excel rejects after the copy'; 'v1.2.0' = $v12Measure.Invalid; '2.x' = $v20Measure.Invalid }
        [PSCustomObject]@{ Check = "Formulas on the input sheet (template has $templateFormulas)"; 'v1.2.0' = $v12Measure.Formulas; '2.x' = $v20Measure.Formulas }
        [PSCustomObject]@{ Check = 'Cells written'; 'v1.2.0' = $v12.Copied.Count; '2.x' = $summary.Copied }
    )
    Write-Host ''
    Write-Host $result.scenario -ForegroundColor Cyan
    $rows | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Host
    Write-Host '2.x fields to check:' -ForegroundColor Cyan
    $attention | ForEach-Object { [PSCustomObject]$_ } | Format-Table -AutoSize | Out-String -Width 200 | Write-Host

    if ($Report) {
        $dir = Join-Path $repo 'docs\comparison'
        New-Item -ItemType Directory $dir -Force | Out-Null
        $json = $result | ConvertTo-Json -Depth 5
        [IO.File]::WriteAllText((Join-Path $dir 'results.json'), $json + "`n", (New-Object Text.UTF8Encoding $false))
        Write-Host "Written: docs\comparison\results.json" -ForegroundColor Green
    }
    if ($PassThru) { [PSCustomObject]$result }
}
finally {
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
