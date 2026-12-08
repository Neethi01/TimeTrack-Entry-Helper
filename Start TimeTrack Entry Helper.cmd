@echo off
setlocal
set "TT_HELPER_SCRIPT=%~dp0TimeTrackCompanion.ps1"
powershell.exe -NoProfile -Command "$ErrorActionPreference = 'Stop'; $p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList ('-NoProfile -STA -File ' + [char]34 + $env:TT_HELPER_SCRIPT + [char]34) -WindowStyle Hidden -PassThru; if ($p.WaitForExit(2000)) { exit $p.ExitCode }"
if errorlevel 1 (
    echo The helper could not start. Run the PowerShell script directly to see the error.
    pause
    exit /b 1
)
