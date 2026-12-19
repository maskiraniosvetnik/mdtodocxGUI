@echo off
REM Batch script to run the Markdown to DOCX GUI Converter on Windows

cd /d "%~dp0"

REM Check if Python is available
where python >nul 2>&1
if %ERRORLEVEL% equ 0 (
    set PYTHON=python
) else (
    where python3 >nul 2>&1
    if %ERRORLEVEL% equ 0 (
        set PYTHON=python3
    ) else (
        echo Error: Python 3 is required to run this application.
        echo Please install Python 3 and try again.
        pause
        exit /b 1
    )
)

REM Install required packages if not already installed
if not exist ".installed" (
    echo Installing required packages...
    %PYTHON% -m pip install -r requirements.txt --user
    echo. > .installed
    echo Installation complete!
)

REM Run the application
echo Starting Markdown to DOCX GUI Converter...
%PYTHON% md_to_docx_gui.py
