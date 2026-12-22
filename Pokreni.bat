@echo off
rem Cer IT - pokretanje iz izvornog koda (moduli iz src\). config.ini se koristi iz ovog foldera. Treba PowerShell 7.6 (pwsh.exe).
cd /d "%~dp0"
call :pwsh || exit /b 1
"%PWSH%" -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0CerIT.ps1"
if errorlevel 1 pause
exit /b
:pwsh
rem PowerShell 7.6 (pwsh.exe): PATH, pa uobicajena putanja instalacije
set "PWSH="
for /f "delims=" %%p in ('where pwsh.exe 2^>nul') do if not defined PWSH set "PWSH=%%p"
if not defined PWSH if exist "%ProgramFiles%\PowerShell\7\pwsh.exe" set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if not defined PWSH (
    echo PowerShell 7.6 ^(pwsh.exe^) nije pronadjen.
    echo Instalacija ^(administrator^): winget install --id Microsoft.PowerShell --source winget
    pause
    exit /b 1
)
exit /b 0
