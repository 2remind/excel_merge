@echo off
rem Build a single exe: dist\excel_merge.exe
cd /d "%~dp0"
python -m PyInstaller --noconfirm --clean --onefile --windowed --name excel_merge ^
  --icon excel_merge.ico --collect-all customtkinter --collect-all tkinterdnd2 ^
  --exclude-module pytest --exclude-module lxml --exclude-module pandas --exclude-module numpy ^
  excel_merge.py
