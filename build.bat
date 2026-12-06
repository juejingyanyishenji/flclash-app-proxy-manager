@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

if not exist "app_icon.ico" (
    echo [Error] app_icon.ico not found in current directory.
    pause
    exit /b 1
)

python -m PyInstaller --version >nul 2>nul
if errorlevel 1 (
    echo [Error] PyInstaller is not installed. Run: pip install pyinstaller
    pause
    exit /b 1
)

echo [Build] Packaging FlClash应用代理管理.exe ...
python -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name "FlClash应用代理管理" ^
    --icon "app_icon.ico" ^
    --add-data "app_icon.ico;." ^
    --hidden-import win32com.client ^
    --hidden-import pythoncom ^
    --hidden-import pywintypes ^
    --hidden-import PIL._tkinter_finder ^
    --distpath "dist" ^
    --workpath "build" ^
    "app_proxy_manager.py"

if errorlevel 1 (
    echo [Error] Build failed.
    pause
    exit /b 1
)

echo.
echo [Done] Output: "%~dp0dist\FlClash应用代理管理.exe"
pause
