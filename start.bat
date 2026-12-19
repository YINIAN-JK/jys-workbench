@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 匠艺诗 · 圆弧接单工作台

set "PY="
if exist "C:\Users\12063\AppData\Local\Programs\Python\Python312\python.exe" set "PY=C:\Users\12063\AppData\Local\Programs\Python\Python312\python.exe"
if not defined PY (
  py -3 --version >nul 2>nul
  if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
  python --version >nul 2>nul
  if not errorlevel 1 set "PY=python"
)
if not defined PY (
  echo.
  echo [错误] 未找到可用的 Python，请先安装 Python 3 后重试。
  pause
  exit /b 1
)

echo.
echo 正在启动接单工作台...
echo 访问地址：http://127.0.0.1:8765/
echo 请保持本窗口开启，关闭窗口即停止服务。
echo.

%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
  echo 首次运行：正在安装 Excel 组件 openpyxl ...
  %PY% -m pip install openpyxl
)

rem 用 pythonw 无窗口后台启动；本窗口随即关闭（如已在运行会直接打开页面）
set "PYW=%PY:python.exe=pythonw.exe%"
if exist "%PYW%" (
  start "" "%PYW%" -u "%~dp0server.py" --open
  exit /b 0
)
start "" /b %PY% -u "%~dp0server.py" --open
exit /b 0
