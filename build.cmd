@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --onefile --windowed --name StockNote --add-data "index.html;." app.py
if errorlevel 1 exit /b 1
copy /Y dist\StockNote.exe StockNote.exe
if errorlevel 1 exit /b 1
copy /Y settings.example.ini dist\settings.ini
powershell -NoProfile -Command "Compress-Archive -Path dist\StockNote.exe,dist\settings.ini -DestinationPath StockNote-Windows.zip -Force"
if errorlevel 1 exit /b 1
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --onefile --windowed --name StockNote-Setup --add-data "StockNote.exe;." desktop_setup.py
if errorlevel 1 exit /b 1
copy /Y dist\StockNote-Setup.exe StockNote-Setup.exe
