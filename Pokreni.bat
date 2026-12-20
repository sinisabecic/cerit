@echo off
rem Cer IT - pokretanje iz izvornog koda (moduli iz src\). config.ini se koristi iz ovog foldera.
cd /d "%~dp0"
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0CerIT.ps1"
if errorlevel 1 pause
