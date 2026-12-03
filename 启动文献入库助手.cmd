@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto check
where py >nul 2>nul
if errorlevel 1 (python -m venv .venv) else (py -3 -m venv .venv)
if errorlevel 1 goto fail
:check
".venv\Scripts\python.exe" -c "import flask, openpyxl.cell.rich_text, pypdf, defusedxml" >nul 2>nul
if not errorlevel 1 goto run
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail
:run
".venv\Scripts\python.exe" app.py
if not errorlevel 1 exit /b 0
:fail
echo Requires Python 3.10+ and installed dependencies. See README.md.
pause
exit /b 1
