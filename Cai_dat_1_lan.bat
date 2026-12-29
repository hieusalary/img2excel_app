@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ==================================================
echo   CAI DAT IMG2EXCEL (CHI CAN CHAY 1 LAN DAU TIEN)
echo ==================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [!] May chua co Python. Dang thu cai dat Python 3.12 qua Microsoft Winget...
    winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
    if errorlevel 1 (
        echo.
        echo [X] Khong the tu cai Python. Vui long mo Microsoft Store, tim "Python 3.12" va bam Get/Install, sau do chay lai file nay.
        pause
        exit /b 1
    )
)

if not exist ".venv\Scripts\pythonw.exe" (
    echo [1/2] Dang tao moi truong chay rieng (.venv)...
    python -m venv .venv
    if errorlevel 1 (
        echo [X] Loi khi tao moi truong .venv.
        pause
        exit /b 1
    )
)

echo [2/2] Dang cai dat cac thu vien can thiet...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo [X] Loi khi cai dat thu vien. Vui long kiem tra ket noi mang.
    pause
    exit /b 1
)

echo.
echo ==================================================
echo   HOAN TAT! Tu bay gio hay mo "Mo_App_Img2Excel.vbs"
echo ==================================================
pause
