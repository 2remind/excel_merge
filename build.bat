@echo off
rem Build a single exe: dist\excel_merge.exe
rem Update the script name below when the version in the file name changes.
cd /d "%~dp0"
python -m PyInstaller --noconfirm --clean --onefile --windowed --name excel_merge ^
  --icon excel_merge.ico --collect-all customtkinter --collect-all tkinterdnd2 ^
  --exclude-module pytest --exclude-module lxml excel_merge_v1.0.1.py
