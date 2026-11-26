@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 生成图标...
python tools\make_icon.py

echo.
echo 开始打包，第一次要几分钟...
python -m PyInstaller --noconfirm --clean --windowed --onefile ^
  --name ResumeAgent ^
  --icon assets\icon.ico ^
  --add-data "ui;ui" ^
  --add-data "examples;examples" ^
  --collect-all webview ^
  --collect-data docx ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  app.py

if errorlevel 1 (
  echo.
  echo 打包失败。
  pause
  exit /b 1
)

echo.
echo 完成：dist\ResumeAgent.exe
pause
