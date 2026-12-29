@echo off
setlocal
cd /d "%~dp0"

echo Building Img2Excel.exe...
".venv\Scripts\pyinstaller.exe" ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name "Img2Excel" ^
  --collect-all customtkinter ^
  main.py

if errorlevel 1 (
    echo Build failed!
    exit /b 1
)

if exist "config.json" (
    copy /Y "config.json" "dist\config.json" >nul
)

echo.
echo Build complete! Executable is at: dist\Img2Excel.exe
