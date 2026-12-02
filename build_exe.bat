@echo off
REM Build CNUploadTool.exe on any Windows PC with Python 3.10+ installed
pip install openpyxl==3.1.5 pyinstaller
pyinstaller --onefile --windowed --name CNUploadTool cn_upload_tool.py
echo.
echo Done. EXE is in the "dist" folder.
pause
