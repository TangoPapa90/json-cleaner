@echo off
rem Double-click to start JSON Cleaner, even if .py files open in an editor.
title JSON Cleaner
python "%~dp0json_cleaner.py"
if %errorlevel%==9009 (
    echo Python was not found. Install it from https://www.python.org/downloads/
    echo and tick "Add python.exe to PATH" during setup.
)
rem Keep the window open if something went wrong, so the message can be read.
if not %errorlevel%==0 pause
