@echo off
rem PCB Spec - double-click to start the tool without a console window.
rem   PCBSpec.bat                                       opens the demo design (sandbox\)
rem   PCBSpec.bat -Project "C:\CAx\Prj\Zuken\<design>"  opens a design
rem conhost --headless runs PowerShell without any window, also on Windows 11 where
rem Windows Terminal is the default console (-WindowStyle Hidden alone can't hide it there).
rem Startup errors are shown in a message box by ZPCBSpec_TD4PCB.ps1.
start "" conhost.exe --headless powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0ZPCBSpec_TD4PCB.ps1" %*
