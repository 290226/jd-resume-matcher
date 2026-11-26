@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo.
  echo 没有找到 python 命令。
  echo 请先安装 Python 3.10 以上版本，安装时勾选 Add Python to PATH。
  echo.
  pause
  exit /b 1
)
python app.py
if errorlevel 1 (
  echo.
  echo 启动失败，把上面的报错发到 issue 里。
  pause
)
