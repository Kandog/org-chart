@echo off
rem Rebuilds dist\OrgChartGenerator.exe from orgchart_gui.py + orgchart.py
cd /d "%~dp0"
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt pyinstaller
rem The app never uses the network, so Python's network modules are left out of the exe.
rem (Their help text also contains a sample IP address that security scanners flag.)
set "NO_NET="
for %%M in (socket _socket ssl _ssl select selectors asyncio _asyncio _overlapped ftplib http xmlrpc smtplib socketserver multiprocessing _multiprocessing) do call set "NO_NET=%%NO_NET%% --exclude-module %%M"
".venv\Scripts\pyinstaller.exe" --noconfirm --clean --onefile --windowed ^
  --name OrgChartGenerator ^
  --icon assets\orgchart.ico ^
  --add-data "assets\kitchener_logo.png;assets" ^
  --add-data "assets\orgchart.ico;assets" ^
  %NO_NET% ^
  orgchart_gui.py
copy /y README.md dist\README.md >nul
echo.
echo Built: dist\OrgChartGenerator.exe  (+ dist\README.md for users)
