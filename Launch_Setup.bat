@echo off
cd /d "%~dp0"
title Expenso — The Expense Tracker Setup Wizard
echo ===================================================
echo   EXPENSO — THE EXPENSE TRACKER: SETUP WIZARD
echo ===================================================
echo Starting Expenso local setup server...

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" setup_ui.py
) else (
    python setup_ui.py
)

pause
