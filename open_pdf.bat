@echo off
cd /d "%~dp0"
start /min pythonw open_pdf_side_by_side.py "%~1"
