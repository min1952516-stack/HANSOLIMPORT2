@echo off
echo Starting Bangladesh LC Automation Server...
echo Please do not close this window.
echo Open your browser and go to http://localhost:8507
cd /d "%~dp0lc_automation"
start /b cmd /c "timeout /t 3 >nul & start http://localhost:8507"
streamlit run app.py --server.port 8507 --server.headless true
pause
