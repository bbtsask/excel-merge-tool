@echo off
rem 在 Windows 上双击运行，打包出 dist\ExcelMergeTool.exe
python -m pip install -r requirements.txt pyinstaller
pyinstaller --onefile --windowed --name ExcelMergeTool gui.py
echo.
echo 打包完成：dist\ExcelMergeTool.exe
pause
