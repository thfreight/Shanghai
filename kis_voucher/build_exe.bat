@echo off
chcp 65001 >nul
rem Build a single exe: dist\KisVoucher.exe
cd /d %~dp0
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --name KisVoucher --add-data "template.dbf;." app.py
echo.
echo Done: %~dp0dist\KisVoucher.exe
pause
