@echo off
chcp 65001 >nul
py -3.11 -m PyInstaller --noconfirm --clean --onefile --windowed --icon "%~dp0app.ico" --name "文件整理工具" --distpath "%~dp0" --workpath "%~dp0build" --specpath "%~dp0" "%~dp0文件整理工具.pyw"
pause
