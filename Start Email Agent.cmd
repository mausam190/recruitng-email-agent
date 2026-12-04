@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  where py >nul 2>nul
  if errorlevel 1 (
    echo Install Python 3.11, 3.12 or 3.13 for Windows, then reopen this file. See START_HERE.md.
    pause
    exit /b 1
  )
  py -m venv .venv
  if errorlevel 1 goto :setup_error
)
fc /b "requirements.txt" ".venv\agent-requirements.txt" >nul 2>nul
if errorlevel 1 (
  echo Installing the email agent requirements...
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 goto :setup_error
  copy /y "requirements.txt" ".venv\agent-requirements.txt" >nul
)
if not exist ".env" copy ".env.example" ".env" >nul
".venv\Scripts\python.exe" "paste_emails.py"
if errorlevel 1 pause
exit /b
:setup_error
echo Setup did not finish. See START_HERE.md and try again.
pause
exit /b 1
