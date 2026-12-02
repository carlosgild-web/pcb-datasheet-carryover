# Runs the PCB Spec test suite
# Version: 1.1.0
# History:
# 2026-11-30 v1.1.0 - Initial version.
#
# Usage (Windows PowerShell 5.1, Excel installed, Pester 5+):
#   .\tests\Run-Tests.ps1                    # everything (unit + Excel + GUI end-to-end)
#   .\tests\Run-Tests.ps1 -Fast              # unit tests only (no Excel, a few seconds)
#   .\tests\Run-Tests.ps1 -ExcludeTag GUI    # unit + Excel integration
# Results: console + tests\output\TestResults.xml (NUnit) + window screenshots (*.png)

[CmdletBinding()]
param(
    [switch]$Fast,
    [string[]]$Tag,
    [string[]]$ExcludeTag
)

$ErrorActionPreference = 'Stop'
Import-Module Pester -MinimumVersion 5.0

$out = Join-Path $PSScriptRoot 'output'
New-Item -ItemType Directory -Path $out -Force | Out-Null
Get-ChildItem $out -Filter *.png -ErrorAction SilentlyContinue | Remove-Item

$cfg = New-PesterConfiguration
$cfg.Run.Path = $PSScriptRoot
$cfg.Run.PassThru = $true
$cfg.Output.Verbosity = 'Detailed'
$cfg.TestResult.Enabled = $true
$cfg.TestResult.OutputFormat = 'NUnitXml'
$cfg.TestResult.OutputPath = Join-Path $out 'TestResults.xml'
if ($Fast) { $ExcludeTag = @($ExcludeTag) + 'Excel', 'GUI' | Where-Object { $_ } }
if ($Tag) { $cfg.Filter.Tag = $Tag }
if ($ExcludeTag) { $cfg.Filter.ExcludeTag = $ExcludeTag }

$excelBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$result = Invoke-Pester -Configuration $cfg
$excelLeft = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $excelBefore })

Write-Host ''
Write-Host '==================== PCB Spec test summary ====================' -ForegroundColor Cyan
foreach ($c in $result.Containers) {
    $tests = @($c.Blocks | ForEach-Object { $_.Tests } ) + @($c.Blocks.Blocks | ForEach-Object { $_.Tests })
    $passed = @($tests | Where-Object Result -eq 'Passed').Count
    $failed = @($tests | Where-Object Result -eq 'Failed').Count
    $color = if ($failed) { 'Red' } else { 'Green' }
    Write-Host ('{0,-32} passed {1,3}   failed {2,3}' -f (Split-Path $c.Item -Leaf), $passed, $failed) -ForegroundColor $color
}
Write-Host ('{0,-32} passed {1,3}   failed {2,3}   skipped/not run {3}' -f 'TOTAL', $result.PassedCount, $result.FailedCount, ($result.SkippedCount + $result.NotRunCount))
Write-Host "Duration: $([int]$result.Duration.TotalSeconds)s   Leftover Excel processes: $($excelLeft.Count)"
Write-Host "Screenshots / results: $out"
exit $result.FailedCount
