# -*- coding: utf-8 -*-
"""生成 v1.5 的双击启动器（GBK 编码写入，否则中文会乱码）。

原启动器里写死了 `研发工具箱.py`，v1.5 的主文件名带了版本号，
不复用那个文件，另生成一份指向 `研发工具箱v1.5.py` 的。
"""
import io
import os

TPL = '''@echo off
chcp 936 >nul
title {title}
cd /d "%~dp0"

set "VENV=D:\\calculator_python\\pythonProject1\\.venv\\Scripts"
set "APP=%~dp0{app}"

if not exist "%APP%" goto NOAPP
if exist "%VENV%\\python.exe" goto RUN

echo [提示] 没找到打包用的虚拟环境: %VENV%
echo        改用系统 Python 启动，若缺少 openpyxl/pandas/Pillow 会启动失败。
start "" pythonw "%APP%"
exit /b 0

:RUN
start "" "%VENV%\\pythonw.exe" "%APP%"
exit /b 0

:NOAPP
echo [错误] 本启动器必须与 {app} 放在同一目录。
pause
exit /b 1
'''

root = os.path.dirname(os.path.abspath(__file__))
targets = [
    (os.path.join(root, '启动研发工具箱v1.5.bat'), '研发工具箱v1.5.py', '研发工具箱 v1.5'),
    (os.path.join(root, 'versions', 'v1.5', '启动研发工具箱.bat'),
     '研发工具箱v1.5.py', '研发工具箱 v1.5'),
    (os.path.join(root, 'versions', 'v1.4', '启动研发工具箱.bat'),
     '研发工具箱.py', '研发工具箱 v1.4'),
]

for path, app, title in targets:
    d = os.path.dirname(path)
    if not os.path.isdir(d):
        os.makedirs(d)
    with io.open(path, 'w', encoding='gbk', newline='\r\n') as f:
        f.write(TPL.format(title=title, app=app))
    with io.open(path, 'r', encoding='gbk') as f:
        head = f.read(120).replace('\r\n', ' | ')
    print('OK  %s  -> %s' % (os.path.relpath(path, root), head[:70]))
