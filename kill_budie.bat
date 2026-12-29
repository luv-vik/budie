@echo off
REM ============================================================
REM  Budie - Terminate Running Instances
REM  Force-closes any running Budie window so a rebuild / relaunch
REM  does not hit a "file in use" (WinError 5) error. It targets:
REM    * the frozen build          -> Budie.exe
REM    * source runs from run.bat  -> python.exe / pythonw.exe
REM                                   running THIS project's
REM                                   src\main.py
REM  Only Budie processes are touched; other Python apps are left
REM  untouched. Safe to call from other scripts (no pause).
REM ============================================================
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "KILLED=0"

REM --- 1) Frozen executable built by PyInstaller ------------------
taskkill /IM "Budie.exe" /F >nul 2>&1
if !errorlevel! equ 0 (
    echo [Budie] Terminated Budie.exe
    set "KILLED=1"
)

REM --- 2) Source runs launched by run.bat (python/pythonw + src\main.py)
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p = @(Get-CimInstance Win32_Process | Where-Object { ($_.Name -eq 'python.exe' -or $_.Name -eq 'pythonw.exe') -and $_.CommandLine -like '*%~dp0src\main.py*' }); foreach ($proc in $p) { Write-Host ('[Budie] Terminated ' + $proc.Name + ' (PID ' + $proc.ProcessId + ')'); Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue }; if ($p.Count -gt 0) { exit 0 } else { exit 1 }"
if !errorlevel! equ 0 set "KILLED=1"

if "!KILLED!"=="1" (
    echo [Budie] Done - all running instance^(s^) terminated.
) else (
    echo [Budie] No running Budie instance was found.
)

endlocal
exit /b 0
