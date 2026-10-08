@echo off
chcp 65001 >nul
setlocal

set PYFILE=研发工具箱v2.3.py
set APPNAME=研发工具箱

echo ============================================
echo   打包 %APPNAME%
echo ============================================

where python >nul 2>nul || (echo [错误] 找不到 python，请先装 Python 3.9+ 并加入 PATH & pause & exit /b 1)

echo.
echo [1/4] 检查依赖...
python -c "import PyInstaller, PIL, openpyxl, pandas" 2>nul
if errorlevel 1 (
    echo    缺少依赖，正在安装...
    python -m pip install --upgrade pyinstaller pillow openpyxl pandas
    if errorlevel 1 (echo [错误] 依赖安装失败 & pause & exit /b 1)
)

echo.
echo [2/4] 收集资源 + 生成 spec...
python "%PYFILE%" --make-spec
if errorlevel 1 (echo [错误] 生成 spec 失败 & pause & exit /b 1)

echo.
echo [3/4] 清掉旧产物...
if exist build rmdir /s /q build
if exist dist  rmdir /s /q dist

echo.
echo [4/4] 开始打包（首次约 1~3 分钟）...
pyinstaller %APPNAME%.spec --clean --noconfirm
if errorlevel 1 (echo [错误] 打包失败 & pause & exit /b 1)

echo.
echo ============================================
echo   完成！exe 在：dist\%APPNAME%\%APPNAME%.exe
echo ============================================
start "" "dist\%APPNAME%"
pause