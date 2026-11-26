@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo 没有找到 python 命令，请先安装 Python 3.10 以上版本。
  pause
  exit /b 1
)
echo 正在安装依赖，用清华镜像加速...
python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
echo.
echo 装完了，双击 启动界面.bat 就能用。
pause
