@echo off
rem Quick test run from source (after BUILD_PACKAGE.bat has run once)
cd /d "%~dp0"
if exist "_build\Tesseract-OCR" if not exist "Tesseract-OCR" xcopy /E /I /Y /Q "_build\Tesseract-OCR" "Tesseract-OCR" >nul
"_build\venv\Scripts\python.exe" TIS_OCR_Pro.py
pause
