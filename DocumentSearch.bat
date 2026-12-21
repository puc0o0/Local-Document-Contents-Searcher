@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0"
if errorlevel 1 goto folder_error

if not exist "DocumentSearch.py" goto setup_required
if exist ".documentsearch-setup-lock" goto setup_required
if not exist ".venv\.documentsearch-ready" goto setup_required
if not exist ".venv\Scripts\pythonw.exe" goto setup_required
".venv\Scripts\python.exe" -I -B -c "import tkinter" >nul 2>&1
if errorlevel 1 goto setup_required

start "" ".venv\Scripts\pythonw.exe" -E -s -B "DocumentSearch.py"
if errorlevel 1 goto setup_required
popd
exit /b 0

:setup_required
echo DocumentSearch is not ready. Run Setup_DocumentSearch.bat first.
popd
:folder_error
if /I not "%~1"=="/nopause" pause
exit /b 1
