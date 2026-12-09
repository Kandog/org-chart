@echo off
rem Rebuilds dist\OrgChartGenerator.exe from orgchart_gui.py + orgchart.py
cd /d "%~dp0"
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt pyinstaller
".venv\Scripts\pyinstaller.exe" --noconfirm --clean --onefile --windowed ^
  --name OrgChartGenerator ^
  --icon assets\orgchart.ico ^
  --add-data "assets\kitchener_logo.png;assets" ^
  --add-data "assets\orgchart.ico;assets" ^
  orgchart_gui.py
copy /y README.md dist\README.md >nul
echo.
echo Built: dist\OrgChartGenerator.exe  (+ dist\README.md for users)
