@echo off
title Manual Duplex Batch Printer
cd /d "%~dp0"
echo Starting Manual Duplex Batch Printer on http://localhost:8765 ...
python duplex_printer_app.py
pause
