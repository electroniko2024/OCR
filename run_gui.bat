@echo off
cd /d "%~dp0"
python ocr_batch_gui.py
if errorlevel 1 pause
