@echo off
chcp 936 >nul
title 研发工具箱 v1.8
cd /d "%~dp0"

set "VENV=D:\calculator_python\pythonProject1\.venv\Scripts"
set "APP=%~dp0研发工具箱v1.8.py"

if not exist "%APP%" goto NOAPP
if exist "%VENV%\python.exe" goto RUN

echo [提示] 没找到打包用的虚拟环境: %VENV%
echo        改用系统 Python 启动，若缺少 openpyxl/pandas/Pillow 会启动失败。
start "" pythonw "%APP%"
exit /b 0

:RUN
start "" "%VENV%\pythonw.exe" "%APP%"
exit /b 0

:NOAPP
echo [错误] 本启动器必须与 研发工具箱v1.8.py 放在同一目录。
pause
exit /b 1
