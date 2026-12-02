# Updates FunctionsToExport in PCBSpec\PCBSpec.psd1 from the functions defined in the module
# Description: PCB Spec - keeps the manifest export list in sync (a unit test checks it)
# Version: 2.0.0
# History:
##########################################################
#
# 2026-11-30 v2.0.0
# - [RS-11] Initial version. Run it after adding or renaming a module function.
#
##########################################################
#
# Usage: .\tools\Update-ModuleManifest.ps1

[CmdletBinding()]
param()

$moduleDir = Join-Path (Split-Path $PSScriptRoot -Parent) 'PCBSpec'
$names = foreach ($file in Get-ChildItem $moduleDir -Filter *.ps1) {
    [regex]::Matches([IO.File]::ReadAllText($file.FullName), '(?m)^function ([A-Za-z]+-Pcb[A-Za-z]+)') | ForEach-Object { $_.Groups[1].Value }
}
$names = $names | Sort-Object -Unique
$manifest = Join-Path $moduleDir 'PCBSpec.psd1'
$text = [IO.File]::ReadAllText($manifest)
$list = ($names | ForEach-Object { "        '$_'" }) -join "`r`n"
$text = [regex]::Replace($text, '(?s)FunctionsToExport = @\(.*?\r?\n    \)', "FunctionsToExport = @(`r`n$list`r`n    )")
[IO.File]::WriteAllText($manifest, $text)
Write-Host "FunctionsToExport: $($names.Count) functions"
