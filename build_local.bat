@echo off
REM Build OfficeTool.exe ngay tren may Windows (can Python 3.12+)
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name OfficeTool --collect-all PySide6 --paths . main.py
echo.
echo Xong. File nam trong thu muc dist\OfficeTool.exe
pause
