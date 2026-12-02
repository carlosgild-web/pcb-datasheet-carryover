# PCB Spec - entry point
# Description: Started by Zuken CR-8000 with -Project <design folder>. Loads the PCBSpec
#              module and shows the main window. Keep this file name and -Project.
#              PCBSpec.bat starts it with a double-click, without a console window.
# Version: 2.1.0
# History:
##########################################################
#
# 2025-Feb-07 Carlos Gildardo Velazquez Hurtado
# - Initial version
#
# 2026-11-30 v1.1.0
# - Shared logic in ZPCBSpec_Common.ps1, version in the title, [M5] reset state.
#
# 2026-11-30 v1.2.0
# - [UI-2/4/7/8/9] New main window, background status scan, busy overlay, demo design,
#   update reminders switch.
#
# 2026-11-30 v2.0.0
# - [RS-5] Only the entry point remains here; all code is in the PCBSpec module
#   (PCBSpec\Core.ps1, Excel.ps1, UI.ps1). See docs\STYLE.md.
#
# 2026-12-02 v2.1.0
# - [GH-4] Author line without the department code.
# - [GH-5] A startup error is shown in a message box: started from PCBSpec.bat there is
#   no console to show it. The error is still thrown (Zuken, tests).
#
##########################################################

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'PCB_Technical_DataSheet', Justification = 'Kept so v1.0.0 command lines still work')]
[CmdletBinding()]
param (
    # Design folder. Empty = demo design (sandbox\), see TESTING.md. Zuken always passes it.
    [string]$Project = '',
    # Kept for command-line compatibility with v1.0.0 (not used)
    [string]$PCB_Technical_DataSheet
)

$ErrorActionPreference = 'Stop'
try {
    Import-Module (Join-Path $PSScriptRoot 'PCBSpec\PCBSpec.psd1') -Force
    Start-PcbSpec -Project $Project
}
catch {
    # [GH-5] the console is hidden when started from PCBSpec.bat: show the error (not in
    # test mode, where a message box would block the test run), then throw it as before
    if ($env:ZPCBSPEC_TEST_MODE -ne '1') {
        Add-Type -AssemblyName PresentationFramework
        [void][System.Windows.MessageBox]::Show("PCB Spec could not start.`n`n$($_.Exception.Message)", 'PCB Spec', 'OK', 'Error')
    }
    throw
}
