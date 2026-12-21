@echo off
chcp 65001 >nul
cd /d "%~dp0.."

echo [1/2] Building OutlookVaultUI.exe...
python -m PyInstaller --noconfirm --onefile --noconsole --name OutlookVaultUI ^
  --icon dev\assets\app_icon.ico ^
  --add-data "dev\assets\app_icon.ico;." ^
  --version-file dev\version_info_tray.txt ^
  --paths dev --distpath . ^
  --workpath dev\_pyinstaller_build --specpath . ^
  --hidden-import win32gui --hidden-import win32api --hidden-import win32con ^
  --hidden-import pywintypes --hidden-import win32com.client --hidden-import pythoncom ^
  dev\tray_app.py
if %errorlevel% neq 0 exit /b 1

echo [2/2] Building OutlookVaultSync.exe...
python -m PyInstaller --noconfirm --onefile --console --name OutlookVaultSync ^
  --icon dev\assets\app_icon.ico ^
  --add-data "dev\assets\icon-192.png;." ^
  --add-data "dev\assets\icon-512.png;." ^
  --version-file dev\version_info.txt ^
  --paths dev --distpath . ^
  --workpath dev\_pyinstaller_build --specpath . ^
  --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
  --hidden-import pypdf --hidden-import xlrd --hidden-import olefile ^
  dev\sync_app.py
if %errorlevel% neq 0 exit /b 1

rmdir /s /q dev\_pyinstaller_build 2>nul
rmdir /s /q dev\__pycache__ 2>nul
del /q OutlookVaultUI.spec OutlookVaultSync.spec 2>nul
echo.
echo Build complete: OutlookVaultUI.exe and OutlookVaultSync.exe are ready.
pause
