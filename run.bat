@echo off
rem Double-click to start the Allied Health Survey app.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo First run: setting up the app. This takes a few minutes...
  python -m venv .venv || goto :error
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt || goto :error
)
".venv\Scripts\python.exe" -m streamlit run app.py
pause
exit /b

:error
echo Setup failed. Check that Python is installed and you are online, then try again.
pause
