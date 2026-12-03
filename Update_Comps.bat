@echo off
setlocal
title Bay Street Watchlist Comps - Refresh

rem Run from this file's own folder, wherever it is double-clicked from.
cd /d "%~dp0"

rem Find Python: prefer "python", fall back to the "py" launcher.
set "PY="
where python >nul 2>&1 && set "PY=python"
if not defined PY (
    where py >nul 2>&1 && set "PY=py -3"
)
if not defined PY (
    echo [ERROR] Python was not found on PATH. Install Python 3 and try again.
    goto :end
)

echo ============================================================
echo  Refreshing BayStreet_Watchlist_Comps.xlsx
echo  Close the workbook in Excel first, or it cannot be saved.
echo ============================================================
echo.

%PY% comps_tracker.py
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" (
    echo [ERROR] comps_tracker.py exited with code %RC%. See messages above.
    goto :end
)

echo ------------------------------------------------------------
echo  Validating workbook...
echo ------------------------------------------------------------
%PY% validate_comps.py > "%TEMP%\comps_validation.log" 2>&1
set "VRC=%ERRORLEVEL%"
findstr /b /c:"FAIL" /c:"RESULT" "%TEMP%\comps_validation.log"
if not "%VRC%"=="0" (
    echo [WARNING] Validation reported problems. Full log: %TEMP%\comps_validation.log
    goto :end
)

echo.
echo [DONE] Workbook refreshed and validated.
choice /c YN /n /t 15 /d N /m "Open the workbook now? [Y/N] (defaults to N in 15s): "
if errorlevel 2 goto :end
start "" "BayStreet_Watchlist_Comps.xlsx"

:end
echo.
pause
endlocal
