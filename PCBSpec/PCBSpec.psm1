# PCB Spec module - loader
# Description: Loads the module parts (Core, Excel, UI), the WPF assemblies and the
#              Win32 helper. Module state lives in $script: variables of the parts.
# Version: 2.0.0
# History:
##########################################################
#
# 2026-11-30 v2.0.0
# - [RS-1] Initial version: replaces dot-sourcing ZPCBSpec_Common.ps1 and the GUI
#   scripts. StrictMode Latest for the whole module (docs\STYLE.md).
#
##########################################################

Set-StrictMode -Version Latest

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Windows.Forms
if (-not ('ZPCBSpec.NativeMethods' -as [type])) {
    Add-Type -Namespace ZPCBSpec -Name NativeMethods -MemberDefinition @'
[DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);
'@
}

$script:ModuleRoot = $PSScriptRoot
# Tool version: the VERSION file at the repository root is the single source
$versionFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'VERSION'
$script:ToolVersion = if (Test-Path -LiteralPath $versionFile) { (Get-Content -LiteralPath $versionFile -TotalCount 1).Trim() } else { '0.0.0' }

. (Join-Path $PSScriptRoot 'Core.ps1')
. (Join-Path $PSScriptRoot 'Excel.ps1')
. (Join-Path $PSScriptRoot 'UI.ps1')

# Every Verb-Pcb* function is available to the entry script, the tools and the tests
Export-ModuleMember -Function '*-Pcb*'
