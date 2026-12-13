@echo off
rem Double-click to start JSON Cleaner, even if .py files open in an editor.
title JSON Cleaner
if not exist "%~dp0json_cleaner.py" (
    echo json_cleaner.py is missing. It must be in the same folder as this file.
    echo Download the whole ZIP, extract it, and run JSON Cleaner.bat from there:
    echo https://github.com/TangoPapa90/json-cleaner/releases/latest
    pause
    exit /b 1
)
python "%~dp0json_cleaner.py"
if %errorlevel%==9009 (
    echo Python was not found. Install it from https://www.python.org/downloads/
    echo and tick "Add python.exe to PATH" during setup.
)
rem Keep the window open if something went wrong, so the message can be read.
if not %errorlevel%==0 pause
