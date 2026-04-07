@echo off
echo Installing dependencies...
pip install -r requirements.txt
pip install pyinstaller

echo Building excel-merger.exe...
pyinstaller --onefile --name excel-merger ^
  --add-data "assets\NotoSans-Regular.ttf;assets" ^
  --add-data "assets\NotoSansDevanagari-Regular.ttf;assets" ^
  excel_merger\main.py

echo.
echo Done! Binary is at: dist\excel-merger.exe
