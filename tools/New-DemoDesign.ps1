# Builds the demo design used for manual testing
# Description: PCB Spec - demo design (sandbox\, ignored by git)
# Version: 2.0.0
# History:
##########################################################
#
# 2026-11-30 v1.2.0
# - [UI-8] Initial version (demo design replaces "NODESIGN").
#
# 2026-11-30 v2.0.0
# - [RS-5] The logic moved into the module (New-PcbDemoDesign); this is a thin wrapper.
#
##########################################################
#
# Usage:
#   .\tools\New-DemoDesign.ps1          create the demo design if it is missing
#   .\tools\New-DemoDesign.ps1 -Reset   delete and rebuild it (back to the start scenarios)

[CmdletBinding()]
param([switch]$Reset)

Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'PCBSpec\PCBSpec.psd1') -Force
$paths = New-PcbDemoDesign -Reset:$Reset
Write-Host "Demo design : $($paths.Project)"
Write-Host "Templates   : $($paths.Userware)"
Write-Host 'Start the tool without -Project to open it:  .\ZPCBSpec_TD4PCB.ps1'
