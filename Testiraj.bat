@echo off
rem Cer IT - provjere izvornog koda (ne pokrece aplikaciju i ne dira bazu).
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Test-CerIT.ps1"
echo.
pause
