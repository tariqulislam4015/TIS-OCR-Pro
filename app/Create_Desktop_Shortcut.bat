@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$d=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'TIS OCR Pro.lnk')); $s.TargetPath='%~dp0TIS_OCR_Pro.exe'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%~dp0TIS_OCR_Pro.exe,0'; $s.Save()"
if /I not "%1"=="silent" ( echo Desktop shortcut created: "TIS OCR Pro" & pause )
