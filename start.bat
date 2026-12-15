@echo off
title AV Home Decor
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python is not installed. Install it from python.org and tick "Add python.exe to PATH", then double-click this file again.
  pause
  exit /b
)
if not exist venv (
  echo First-time setup. Please wait a few minutes...
  python -m venv venv
)
if not exist venv\installed.txt (
  venv\Scripts\python -m pip install -r requirements.txt
  if errorlevel 1 (
    echo Install failed. Check your internet connection and try again.
    pause
    exit /b
  )
  echo done> venv\installed.txt
)
echo Starting AV Home Decor. Your browser will open by itself. Close this window to stop the website.
venv\Scripts\python app.py
pause
