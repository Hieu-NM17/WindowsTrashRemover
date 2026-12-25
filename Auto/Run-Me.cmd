@echo off
TITLE Chay Script Don Dep (Auto Mode)
echo Dang khoi dong Clean-WindowsCache.ps1 (Tu dong don dep)...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Clean-WindowsCache.ps1" %*
