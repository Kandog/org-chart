@echo off
rem Double-click to open the Org Chart Generator window
cd /d "%~dp0"
start "" ".venv\Scripts\pythonw.exe" orgchart_gui.py
