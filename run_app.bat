@echo off
REM Starts the Trail Camera Linelist app in your web browser.
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
python -m streamlit run trailcam_linelist_app.py
pause
