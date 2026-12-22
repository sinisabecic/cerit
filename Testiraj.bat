@echo off
rem Cer IT - provjere izvornog koda (ne pokrece aplikaciju i ne dira bazu). PowerShell 7.6 (pwsh.exe), STA - i XAML u WPF-u.
cd /d "%~dp0"
call :pwsh || exit /b 1
"%PWSH%" -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Test-CerIT.ps1"
echo.
pause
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
