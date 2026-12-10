@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo  FRED Macroeconomic Monitor - Refreshing Data ^& Dashboard
echo ============================================================
echo.

python scripts\build_macro_report.py
if errorlevel 1 (
    echo.
    echo [ERROR] Pipeline failed with exit code %errorlevel%.
    echo If Excel has output\macro_tracker.xlsx open, close it and run again.
    pause
    exit /b %errorlevel%
)

echo.
echo Opening interactive dashboard in your default browser...
start "" "%~dp0output\dashboard.html"
endlocal
