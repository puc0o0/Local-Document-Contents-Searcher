@echo off
setlocal EnableExtensions DisableDelayedExpansion
pushd "%~dp0"
if errorlevel 1 goto folder_error

set "SETUP_LOCK=.documentsearch-setup-lock"
set "VENV_PYTHON=.venv\Scripts\python.exe"
set "READY_FILE=.venv\.documentsearch-ready"
set "PYTHON_CHECK=import sys, sysconfig, tkinter, venv; tkinter.Tcl(); sys.exit(not (sys.version_info[:2] in ((3, 12), (3, 14)) and sysconfig.get_platform() == 'win-amd64' and not sysconfig.get_config_var('Py_GIL_DISABLED')));"

if not exist "DocumentSearch.py" goto files_missing
if not exist "requirements.txt" goto files_missing
if /I not "%PROCESSOR_ARCHITECTURE%"=="AMD64" if /I not "%PROCESSOR_ARCHITEW6432%"=="AMD64" goto unsupported_arch

mkdir "%SETUP_LOCK%" 2>nul
if errorlevel 1 goto locked
if exist "%READY_FILE%" (
    del /q "%READY_FILE%"
    if exist "%READY_FILE%" goto failed
)

echo [1/3] Checking for Python 3.12 or 3.14 x64 with Tcl/Tk...
if not exist "%VENV_PYTHON%" goto find_python
"%VENV_PYTHON%" -I -B -c "%PYTHON_CHECK%" >nul 2>&1
if not errorlevel 1 goto install_packages
echo The existing .venv could not be used. See README.md for recovery.
goto failed

:find_python
set "BASE_PYTHON="
for %%V in (314 312) do (
    call :try_python "%LOCALAPPDATA%\Programs\Python\Python%%V\python.exe"
    call :try_python "%ProgramFiles%\Python%%V\python.exe"
)
for %%V in (3.14 3.12) do call :try_python "%LOCALAPPDATA%\Python\pythoncore-%%V-64\python.exe"
for /f "delims=" %%P in ('where.exe python.exe 2^>nul') do call :try_python "%%P"
if defined BASE_PYTHON goto create_venv

echo Compatible Python was not found. Install Python 3.14 x64 with Tcl/Tk.
echo https://www.python.org/downloads/windows/
echo See README.md for installation steps, then run this file again.
goto failed

:create_venv
echo Creating the application environment using "%BASE_PYTHON%"...
"%BASE_PYTHON%" -I -B -m venv .venv
if errorlevel 1 goto failed

:install_packages
echo [2/3] Checking and installing required packages...
"%VENV_PYTHON%" -I -B -m pip --version >nul 2>&1
if errorlevel 1 (
    "%VENV_PYTHON%" -I -B -m ensurepip
    if errorlevel 1 goto failed
)
"%VENV_PYTHON%" -I -B -m pip --disable-pip-version-check install --only-binary=:all: --no-compile -r requirements.txt
if errorlevel 1 goto failed

echo [3/3] Checking that DocumentSearch can load...
"%VENV_PYTHON%" -I -B -m pip --disable-pip-version-check check
if errorlevel 1 goto failed
"%VENV_PYTHON%" -E -s -B -c "import DocumentSearch, pymupdf, pymupdf4llm, olefile, docx, openpyxl, xlrd, pptx, tkinter; tkinter.Tcl()"
if errorlevel 1 goto failed
if not exist ".venv\Scripts\pythonw.exe" goto failed
echo DocumentSearch v0.3 ready>"%READY_FILE%"
if errorlevel 1 goto failed
echo.
echo Setup complete. Open DocumentSearch.bat to start searching.
set "SETUP_RESULT=0"
goto finished

:try_python
if defined BASE_PYTHON exit /b 0
if /I "%~dp1"=="%LOCALAPPDATA%\Microsoft\WindowsApps\" exit /b 0
if not exist "%~1" exit /b 0
"%~1" -I -B -c "%PYTHON_CHECK%" >nul 2>&1
if not errorlevel 1 set "BASE_PYTHON=%~1"
exit /b 0

:failed
echo.
echo Setup failed. Read the error above and see README.md.
set "SETUP_RESULT=1"
:finished
rmdir "%SETUP_LOCK%" 2>nul
popd
if /I not "%~1"=="/nopause" pause
exit /b %SETUP_RESULT%

:files_missing
echo Required files are missing. Get the complete source folder before running setup.
goto early_exit
:unsupported_arch
echo This bundle requires Windows x64.
goto early_exit
:locked
echo Setup is already running, or this folder is not writable. See README.md.
:early_exit
popd
:folder_error
if /I not "%~1"=="/nopause" pause
exit /b 1
