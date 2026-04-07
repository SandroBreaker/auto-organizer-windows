@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -NoExit -File "%~dp0launch-context.ps1" -TargetRoot "%~1"