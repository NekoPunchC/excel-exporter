@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

cd /d "%~dp0"

set "PY_CMD="

:: 1. 优先使用本工具虚拟环境
if exist "%~dp0.venv\Scripts\python.exe" (
    set "PY_CMD=%~dp0.venv\Scripts\python.exe"
)

:: 2. 其次探测系统 py 启动器（要求 Python 3.9+）
if not defined PY_CMD (
    where py >nul 2>&1
    if !errorlevel! equ 0 (
        py -3 -c "import sys; assert sys.version_info >= (3, 9)" >nul 2>&1
        if !errorlevel! equ 0 (
            set "PY_CMD=py -3"
        )
    )
)

:: 3. 再次探测真实 python（排除 Windows 应用商店占位符及过旧版本）
if not defined PY_CMD (
    for /f "delims=" %%I in ('where python 2^>nul') do (
        echo "%%I" | findstr /i "WindowsApps" >nul
        if !errorlevel! neq 0 (
            "%%I" -c "import sys; assert sys.version_info >= (3, 9)" >nul 2>&1
            if !errorlevel! equ 0 (
                set "PY_CMD=%%I"
                goto :found_python
            )
        )
    )
)

:found_python
if not defined PY_CMD (
    echo.
    echo ====================================================================
    echo [错误] 未在本机检测到可用的 Python 3 运行环境！
    echo 请先打开以下文件安装 Python 并配置依赖：
    echo   1. env_setup\Python官方下载跳转.html
    echo   2. env_setup\安装依赖（Windows）.bat
    echo   说明文档：env_setup\环境安装指南（设计师版）.md
    echo ====================================================================
    echo.
    pause
    exit /b 1
)

if "%PY_CMD%"=="py -3" (
    py -3 "%~dp0export.py" %*
) else (
    "%PY_CMD%" "%~dp0export.py" %*
)
set "EXIT_CODE=%errorlevel%"

echo.
if %EXIT_CODE% neq 0 (
    echo [提示] 导出过程中存在报错，请查看上方红色提示并修改对应表格后重试。
)
pause
exit /b %EXIT_CODE%
