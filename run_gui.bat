@echo off
title GeM Bid Scraper Bot (GUI)
cd /d "%~dp0"
python gem_gui.py
if errorlevel 1 (
    echo.
    echo An error occurred. Press any key to exit.
    pause >nul
)
