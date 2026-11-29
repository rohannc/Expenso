@echo off
title Expenso Setup Wizard
echo ===================================================
echo   EXPENSO EXPENSE TRACKER - SETUP WIZARD
echo ===================================================
echo Starting Expenso local setup server...

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" setup_ui.py
) else (
    python setup_ui.py
)

pause
