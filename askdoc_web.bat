@echo off
REM askdoc web UI launcher - opens a local ChatGPT-style chat in your browser.
REM Uses pythonw (no console window). Requires Python 3.9+ on PATH with deps installed.
cd /d "%~dp0"
start "" pythonw "%~dp0askdoc_web.py"
