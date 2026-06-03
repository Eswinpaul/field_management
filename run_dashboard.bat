@echo off
REM ============================================================
REM  B&B Concrete - Payroll Dashboard launcher (OFFLINE capable)
REM  After the first successful install, this script runs fully
REM  offline. It only touches the internet if a dependency is
REM  missing.
REM ============================================================
setlocal
cd /d "%~dp0"

echo ============================================================
echo   B^&B Concrete - Payroll Dashboard
echo ============================================================
echo.

REM --- quick offline check: are the packages already installed? ---
python -c "import streamlit, pandas, plotly, openpyxl, reportlab" 1>nul 2>nul
if errorlevel 1 (
    echo [1/2] First-run setup - installing dependencies...
    echo       ^(this step needs internet; subsequent launches do not^)
    python -m pip install --quiet --disable-pip-version-check --no-warn-script-location streamlit pandas plotly openpyxl reportlab
    if errorlevel 1 (
        echo.
        echo ERROR: dependency install failed. Make sure Python 3.10+ is installed
        echo        and you are connected to the internet for this first run only.
        pause
        exit /b 1
    )
) else (
    echo [1/2] Dependencies OK - running fully offline.
)

echo.
echo [2/2] Launching dashboard in your default browser...
echo       Close this window to stop the dashboard.
echo.

REM Offline-safe flags: no telemetry, no update check, no CORS call-outs.
python -m streamlit run "dashboard.py" ^
    --browser.gatherUsageStats=false ^
    --global.developmentMode=false ^
    --server.fileWatcherType=none ^
    --server.headless=false

pause
