@echo off
cd /d "%~dp0"

where streamlit >nul 2>nul
if errorlevel 1 (
    echo Installing required libraries, please wait...
    pip install -r requirements.txt
)

echo Starting the app, browser will open automatically...
streamlit run app.py

pause
