@echo off
rem Cer IT - izdanje: provjere, pa dist\CerIT.ps1 i dist\CerIT.exe (pokretac za PowerShell 7.6). Verzija je u aplikaciji.
setlocal
cd /d "%~dp0"
call :pwsh || exit /b 1
echo === Cer IT: provjere ===
"%PWSH%" -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Test-CerIT.ps1"
if errorlevel 1 (
    echo.
    echo Provjere nisu prosle - izdanje se ne pravi.
    pause
    exit /b 1
)
echo.
echo === Cer IT: izdanje ===
"%PWSH%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Build-CerIT.ps1" -Exe
if errorlevel 1 (
    echo.
    echo Greska pri sastavljanju izdanja.
    pause
    exit /b 1
)
echo.
echo Gotovo. Izdanje je u folderu dist\ (CerIT.exe, CerIT.ps1).
echo Objava za ostale: Cer IT - Podesavanja - Verzija i azuriranje - Objavi novu verziju.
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
