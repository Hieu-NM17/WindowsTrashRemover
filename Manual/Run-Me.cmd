@echo off
TITLE Chay Script Don Dep
echo Dang khoi dong Clean-WindowsCache.ps1...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Clean-WindowsCache.ps1" %*
