@echo off
setlocal EnableExtensions
title BOM 成本核算工作台 v2.8.5

rem ====================================================================
rem  派能科技 · BOM 成本核算工作台 v2.8.5   一键启动
rem
rem  用法（双击即为默认静默启动）：
rem    启动_v2.8.5.bat             静默启动，无黑窗常驻（推荐）
rem    启动_v2.8.5.bat console     带控制台启动，程序报错直接可见
rem    启动_v2.8.5.bat selftest    只做环境自检，不启动界面
rem
rem  本脚本只负责「找 Python + 拉起主程序」，
rem  不修改 account_v2.8.4.py，也不修改 v2.8.5 源码中的任何业务逻辑。
rem ====================================================================

set "MODE=%~1"
if not defined MODE set "MODE=run"

set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
set "APP=%APP_DIR%\account_v2.8.5.py"
set "CFG=%APP_DIR%\cleaner_config.json"
set "CHK=%TEMP%\_v285_depcheck.txt"

rem ---- 项目根目录（上一级，含 .venv）----
for %%I in ("%APP_DIR%\..") do set "ROOT=%%~fI"

if not exist "%APP%" goto :no_app

echo.
echo   ============================================================
echo    BOM 成本核算工作台  v2.8.5
echo   ============================================================
echo    程序目录 : "%APP_DIR%"
echo    项目根   : "%ROOT%"
if exist "%CFG%" (echo    配置文件 : 已找到 cleaner_config.json) else (echo    配置文件 : 未找到，首次运行将使用默认设置)
echo   ============================================================
echo.

rem ==================== 依次探测可用的 Python ==========================
rem 每个候选都做真依赖校验：能 import tkinter/openpyxl/PIL 才算通过。
rem 注意：PATH 里的 python 很可能是 Win10/11 应用商店占位程序，故不采用。
set "MSG1=未找到"
set "MSG2=未找到"
set "MSG3=未找到"

rem ---- 候选 1：脚本同级的 runtime 目录（将来打包分发用）----
set "RUNEXE=%APP_DIR%\runtime\python.exe"
set "RUNWEXE=%APP_DIR%\runtime\pythonw.exe"
set "SRC=脚本同级 runtime 目录"
call :deps_check "%RUNEXE%" "%RUNWEXE%"
set "MSG1=%E_MSG%"
if "%E_OK%"=="1" goto :launch

rem ---- 候选 2：项目虚拟环境 .venv ----
set "RUNEXE=%ROOT%\.venv\Scripts\python.exe"
set "RUNWEXE=%ROOT%\.venv\Scripts\pythonw.exe"
set "SRC=项目虚拟环境 .venv"
call :deps_check "%RUNEXE%" "%RUNWEXE%"
set "MSG2=%E_MSG%"
if "%E_OK%"=="1" goto :launch

rem ---- 候选 3：py 启动器（先解析真实解释器路径，再校验）----
set "RUNEXE="
for /f "delims=" %%P in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "RUNEXE=%%P"
set "RUNWEXE="
if defined RUNEXE for %%P in ("%RUNEXE%") do set "RUNWEXE=%%~dpPpythonw.exe"
set "SRC=py 启动器"
if not defined RUNEXE set "MSG3=未安装 py 启动器"
if defined RUNEXE call :deps_check "%RUNEXE%" "%RUNWEXE%"
if defined RUNEXE set "MSG3=%E_MSG%"
if "%E_OK%"=="1" goto :launch

goto :no_py


rem ==================== 启动 =========================================
:launch
if exist "%CHK%" del "%CHK%" >nul 2>nul
echo    Python 环境 : %SRC%
echo    解释器      : "%RUNEXE%"
if "%E_DND%"=="1" (echo    拖放支持    : 已启用 tkinterdnd2) else (echo    拖放支持    : 未安装 tkinterdnd2，只能用按钮选文件)
echo   ------------------------------------------------------------
echo.

if /i "%MODE%"=="selftest" goto :do_selftest
if /i "%MODE%"=="console"  goto :launch_console

rem 默认：静默启动，不留黑窗
if not "%E_WOK%"=="1" goto :launch_console
echo    正在启动 v2.8.5 ...
start "" /d "%APP_DIR%" "%RUNWEXE%" "%APP%"
if errorlevel 1 goto :launch_console
exit /b 0

:launch_console
cd /d "%APP_DIR%"
echo    [控制台模式] 此窗口会保留到程序退出，方便看报错信息。
echo    关闭本窗口 = 结束程序。
echo.
"%RUNEXE%" "%APP%"
set "RC=%ERRORLEVEL%"
echo.
echo    ------------------------------------------------------------
echo    程序已退出，退出码：%RC%（0 = 正常退出）
echo    ------------------------------------------------------------
echo.
pause
exit /b %RC%

:do_selftest
echo    [自检通过] 环境可以正常运行 v2.8.5，本次未启动界面。
echo.
echo    可用模式：
echo      双击本文件                静默启动
echo      启动_v2.8.5.bat console   带控制台启动
echo      启动_v2.8.5.bat selftest  只自检不启动
echo.
pause
exit /b 0


rem ==================== 依赖校验子过程 =================================
rem 入参：%~1 = 控制台解释器路径（可含空格）  %~2 = 无窗口解释器路径
rem 出参：E_OK=1 可用 / E_MSG=原因描述 / E_WOK=1 无窗口解释器可用 / E_DND=1 装了 tkinterdnd2
:deps_check
set "E_OK=0"
set "E_WOK=0"
set "E_DND=0"
set "E_MSG=未找到"

rem 1) 解释器本身能不能跑
if not exist "%~1" (set "E_MSG=解释器文件不存在" & exit /b 0)
"%~1" -c "import sys" >nul 2>"%CHK%"
if errorlevel 1 (set "E_MSG=解释器无法执行" & exit /b 0)

rem 2) 核心依赖 + 主程序语法
"%~1" -c "import tkinter, openpyxl, PIL, ast; ast.parse(open(r'%APP%', encoding='utf-8').read())" 2>"%CHK%"
if errorlevel 1 goto :dc_missing

rem 3) 可选依赖：拖放
"%~1" -c "import tkinterdnd2" >nul 2>nul
if not errorlevel 1 set "E_DND=1"

rem 4) 无窗口解释器（静默启动用）
if exist "%~2" set "E_WOK=1"

set "E_OK=1"
set "E_MSG=可用"
exit /b 0

:dc_missing
set "E_MSG=缺少依赖"
for /f "delims=" %%L in ('type "%CHK%" 2^>nul') do if not "%%L"=="" set "E_MSG=%%L"
exit /b 0


rem ==================== 异常出口 =====================================
:no_app
echo.
echo   [错误] 找不到主程序文件：
echo          "%APP%"
echo.
echo   请确认「启动_v2.8.5.bat」与「account_v2.8.5.py」放在同一个文件夹里。
echo.
pause
exit /b 1

:no_py
if exist "%CHK%" del "%CHK%" >nul 2>nul
echo   [错误] 没有找到能运行本程序的 Python 环境。
echo.
echo   逐个候选的检查结果：
echo     1) 脚本同级 runtime : %MSG1%
echo     2) 项目 .venv        : %MSG2%
echo     3) py 启动器         : %MSG3%
echo.
echo   ------------------------------------------------------------
echo   修复办法（任选一种，在本窗口粘贴执行即可）：
echo.
echo   【A】重建项目虚拟环境（推荐，与你原来的环境一致）
echo        cd /d "%ROOT%"
echo        py -3 -m venv .venv
echo        .venv\Scripts\python -m pip install openpyxl pillow tkinterdnd2
echo.
echo   【B】直接给系统 Python 装依赖
echo        py -3 -m pip install openpyxl pillow tkinterdnd2
echo.
echo   装完后重新双击本文件即可。
echo   ------------------------------------------------------------
echo.
pause
exit /b 1
