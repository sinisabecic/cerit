@echo off
rem Cer IT - izdanje: provjere, pa dist\CerIT.ps1 i dist\CerIT.exe (ako je instaliran ps2exe). Verzija je u aplikaciji.
setlocal
cd /d "%~dp0"
echo === Cer IT: provjere ===
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Test-CerIT.ps1"
if errorlevel 1 (
    echo.
    echo Provjere nisu prosle - izdanje se ne pravi.
    pause
    exit /b 1
)
echo.
echo === Cer IT: izdanje ===
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0alati\Build-CerIT.ps1" -Exe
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
