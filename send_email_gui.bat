@echo off
rem send_email_gui.bat — launches the GUI using the available Python runtime
setlocal
cd /d "%~dp0"

rem Prefer a local virtualenv if present
if exist "venv\Scripts\python.exe" (
  "venv\Scripts\python.exe" "%~dp0send_email_gui.py" %*
  goto :EOF
)

rem Try the Python launcher (py)
where py >nul 2>&1
if %ERRORLEVEL%==0 (
  py -3 "%~dp0send_email_gui.py" %*
  goto :EOF
)

rem Try python on PATH
where python >nul 2>&1
if %ERRORLEVEL%==0 (
  python "%~dp0send_email_gui.py" %*
  goto :EOF
)

echo No Python interpreter found on PATH and no venv present.
echo Please install Python 3 and the required packages, or create a virtualenv in this folder.
echo See README.md for dependency details.
pause
exit /b 1
