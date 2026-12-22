@echo off
cd /d "%~dp0"
python db_manager.py
if errorlevel 1 pause
