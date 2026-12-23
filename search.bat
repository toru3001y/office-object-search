@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0search.ps1" %*
if "%~1"=="" pause
