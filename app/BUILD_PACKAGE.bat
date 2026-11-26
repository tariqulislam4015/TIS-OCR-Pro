@echo off
setlocal EnableExtensions
title TIS OCR Pro - Full Package Builder
cd /d "%~dp0"
set "ROOT=%~dp0"
set "WORK=%ROOT%_build"
set "OUT=%ROOT%TIS_OCR_Pro_Portable"
set "PYVER=3.12.7"
set "TESSURL=https://github.com/UB-Mannheim/tesseract/releases/download/v5.4.0.20240606/tesseract-ocr-w64-setup-5.4.0.20240606.exe"
set "PS=powershell -NoProfile -ExecutionPolicy Bypass -Command"
if not exist "%WORK%" mkdir "%WORK%"

echo ============================================================
echo    TIS OCR Pro  -  building the FULL offline package
echo    (internet is needed only during this build)
echo ============================================================

rem ---------------------------------------------------------------- 1. Python
echo.
echo [1/6] Looking for Python...
set "PY="
for %%C in ("py -3" "python") do (
  if not defined PY (
    %%~C -c "import sys,tkinter; sys.exit(0 if sys.version_info>=(3,9) else 1)" >nul 2>nul && set "PY=%%~C"
  )
)
if not defined PY (
  echo       Python not found - downloading Python %PYVER% ...
  %PS% "[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -UseBasicParsing 'https://www.python.org/ftp/python/%PYVER%/python-%PYVER%-amd64.exe' -OutFile '%WORK%\python.exe'" || goto :fail
  "%WORK%\python.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_tcltk=1 Include_launcher=1 || goto :fail
  set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
)
echo       Using: %PY%

rem ---------------------------------------------------------------- 2. venv + libs
echo.
echo [2/6] Installing libraries (PyMuPDF, python-docx, Pillow, pypdf, drag-drop, PyInstaller)...
if not exist "%WORK%\venv\Scripts\python.exe" ( %PY% -m venv "%WORK%\venv" || goto :fail )
set "VPY=%WORK%\venv\Scripts\python.exe"
"%VPY%" -m pip install --upgrade pip -q
"%VPY%" -m pip install -q -r requirements.txt pyinstaller || goto :fail

rem ---------------------------------------------------------------- 3. Tesseract
echo.
echo [3/6] Getting the Tesseract OCR engine...
set "TESS=%WORK%\Tesseract-OCR"
if exist "%TESS%\tesseract.exe" goto :tess_ok
if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
  echo       Copying installed Tesseract...
  xcopy /E /I /Y /Q "C:\Program Files\Tesseract-OCR" "%TESS%" >nul
  goto :tess_ok
)
echo       Downloading Tesseract (about 50 MB)...
%PS% "[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -UseBasicParsing '%TESSURL%' -OutFile '%WORK%\tess_setup.exe'" || goto :fail
echo       Installing silently (Windows may ask for permission - click YES)...
start /wait "" "%WORK%\tess_setup.exe" /S /D=%TESS%
if not exist "%TESS%\tesseract.exe" (
  if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" xcopy /E /I /Y /Q "C:\Program Files\Tesseract-OCR" "%TESS%" >nul
)
if not exist "%TESS%\tesseract.exe" ( echo [X] Tesseract install failed. & goto :fail )
:tess_ok
echo       Tesseract ready.

rem ---------------------------------------------------------------- 4. best models
echo.
echo [4/6] Downloading HIGH-ACCURACY Bangla + English models (tessdata_best)...
for %%L in (ben eng osd) do (
  if not exist "%WORK%\best_%%L.ok" (
    echo       %%L.traineddata ...
    %PS% "[Net.ServicePointManager]::SecurityProtocol='Tls12'; Invoke-WebRequest -UseBasicParsing 'https://github.com/tesseract-ocr/tessdata_best/raw/main/%%L.traineddata' -OutFile '%TESS%\tessdata\%%L.traineddata'" || goto :fail
    echo ok> "%WORK%\best_%%L.ok"
  )
)

rem ---------------------------------------------------------------- 5. build exe
echo.
echo [5/6] Building TIS_OCR_Pro.exe ...
taskkill /F /T /IM TIS_OCR_Pro.exe >nul 2>nul
"%VPY%" -m PyInstaller --noconfirm --clean --windowed --name TIS_OCR_Pro ^
  --icon "%ROOT%assets\app.ico" --add-data "%ROOT%assets;assets" --paths "%ROOT%." --collect-all tkinterdnd2 ^
  --hidden-import ocr_engine --hidden-import pdf_tools --hidden-import gui_tools --distpath "%WORK%\dist" --workpath "%WORK%\pyi" --specpath "%WORK%" ^
  "%ROOT%TIS_OCR_Pro.py" || goto :fail

rem ---------------------------------------------------------------- 6. assemble
echo.
echo [6/6] Assembling portable package...
taskkill /F /T /IM TIS_OCR_Pro.exe >nul 2>nul
ping -n 3 127.0.0.1 >nul
if exist "%OUT%" rmdir /S /Q "%OUT%"
xcopy /E /I /Y /Q "%WORK%\dist\TIS_OCR_Pro" "%OUT%" >nul
xcopy /E /I /Y /Q "%TESS%" "%OUT%\Tesseract-OCR" >nul
copy /Y "README_Bangla.txt" "%OUT%\" >nul
copy /Y "Create_Desktop_Shortcut.bat" "%OUT%\" >nul
if exist "%OUT%\Tesseract-OCR\unins000.exe" del /Q "%OUT%\Tesseract-OCR\unins000.*" >nul 2>nul
echo       Testing the OCR engine inside the package...
"%OUT%\Tesseract-OCR\tesseract.exe" --list-langs --tessdata-dir "%OUT%\Tesseract-OCR\tessdata"
echo       Self-test of OCR + all PDF tools (about 1 minute)...
if exist "%WORK%\selftest" rmdir /S /Q "%WORK%\selftest"
start "" /wait "%OUT%\TIS_OCR_Pro.exe" --selftest "%WORK%\selftest"
if exist "%WORK%\selftest\selftest_report.txt" (type "%WORK%\selftest\selftest_report.txt" | findstr /B "PASSED OK FAIL TIS") else (echo       [!] self-test report missing)
echo       Creating ZIP to copy to other PCs...
if exist "%ROOT%TIS_OCR_Pro_Portable.zip" del /Q "%ROOT%TIS_OCR_Pro_Portable.zip"
%PS% "Compress-Archive -Path '%OUT%' -DestinationPath '%ROOT%TIS_OCR_Pro_Portable.zip' -CompressionLevel Optimal"
call "%OUT%\Create_Desktop_Shortcut.bat" silent

echo.
echo ============================================================
echo    DONE!
echo    Folder : %OUT%
echo    ZIP    : %ROOT%TIS_OCR_Pro_Portable.zip
echo    Copy the ZIP to ANY Windows 10/11 (64-bit) PC, unzip, and
echo    double-click TIS_OCR_Pro.exe  -  no install, no internet.
echo    A Desktop shortcut was created on this PC.
echo ============================================================
start "" "%OUT%\TIS_OCR_Pro.exe"
pause
exit /b 0

:fail
echo.
echo [X] Build stopped because a step failed (see the message above).
echo     Check the internet connection and run BUILD_PACKAGE.bat again -
echo     finished steps are skipped automatically.
pause
exit /b 1
