@echo off
REM ---------------------------------------------------------------------------
REM  Setup.cmd - starts the guided setup (Setup.ps1).  Double-click it, or run
REM  it from a command prompt, as the account that will run the backups.
REM ---------------------------------------------------------------------------

SET PWSH=pwsh.exe
where pwsh.exe >nul 2>nul
if errorlevel 1 SET PWSH="%ProgramFiles%\PowerShell\7\pwsh.exe"

%PWSH% -NoProfile -Command "exit 0" >nul 2>nul
if errorlevel 1 (
    echo PowerShell 7 is required and was not found.
    echo Install it from https://aka.ms/powershell-release?tag=stable
    echo ^(or run: winget install --id Microsoft.PowerShell^), then start Setup again.
    pause
    exit /b 1
)

%PWSH% -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup.ps1" %*
pause
