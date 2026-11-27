@echo off
rem Starts the fortiNetScope GUI with Windows PowerShell 5.1
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Minimized -File "%~dp0fortiNetScope.ps1"
