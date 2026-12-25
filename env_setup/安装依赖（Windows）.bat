@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

set "ROOT_DIR=%~dp0.."
cd /d "%ROOT_DIR%"

echo ====================================================================
echo   Excel 配表导出工具 — 自动配置运行环境 (Windows)
echo ====================================================================
echo.

set "SYS_PY="

where py >nul 2>&1
if !errorlevel! equ 0 (
    py -3 -c "import sys; assert sys.version_info >= (3, 9)" >nul 2>&1
    if !errorlevel! equ 0 (
        set "SYS_PY=py -3"
    )
)

if not defined SYS_PY (
    for /f "delims=" %%I in ('where python 2^>nul') do (
        echo "%%I" | findstr /i "WindowsApps" >nul
        if !errorlevel! neq 0 (
            "%%I" -c "import sys; assert sys.version_info >= (3, 9)" >nul 2>&1
            if !errorlevel! equ 0 (
                set "SYS_PY=%%I"
                goto :found_sys_py
            )
        )
    )
)

:found_sys_py
if not defined SYS_PY (
    echo [错误] 未检测到 Python 3.9+！
    echo 请先双击打开 env_setup\Python官方下载跳转.html 安装 Python 3.12，
    echo 安装时务必勾选 "Add python.exe to PATH"。
    echo.
    pause
    exit /b 1
)

echo [1/3] 检测到可用 Python: %SYS_PY%

if not exist "%ROOT_DIR%\.venv\Scripts\python.exe" (
    echo [2/3] 正在创建独立虚拟环境 .venv ...
    if "%SYS_PY%"=="py -3" (
        py -3 -m venv "%ROOT_DIR%\.venv"
    ) else (
        "%SYS_PY%" -m venv "%ROOT_DIR%\.venv"
    )
    if !errorlevel! neq 0 (
        echo [错误] 创建虚拟环境失败，请检查 Python 安装是否完整。
        pause
        exit /b 1
    )
) else (
    echo [2/3] 检测到已有虚拟环境 .venv，复用之。
)

echo [3/3] 正在安装 requirements.txt 依赖包 ...
"%ROOT_DIR%\.venv\Scripts\python.exe" -m pip install --upgrade pip -q --timeout 15
if !errorlevel! neq 0 (
    "%ROOT_DIR%\.venv\Scripts\python.exe" -m pip install --upgrade pip -q --timeout 15 -i https://pypi.tuna.tsinghua.edu.cn/simple >nul 2>&1
)
"%ROOT_DIR%\.venv\Scripts\python.exe" -m pip install --timeout 20 -r "%ROOT_DIR%\requirements.txt"
if !errorlevel! neq 0 (
    echo.
    echo [提示] 官方源下载超时或失败，正在尝试使用清华大学开源镜像源重试 ...
    "%ROOT_DIR%\.venv\Scripts\python.exe" -m pip install -r "%ROOT_DIR%\requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple
    if !errorlevel! neq 0 (
        echo [错误] 依赖安装失败，请检查网络连接后重试。
        pause
        exit /b 1
    )
)

echo.
echo ====================================================================
echo [完成] 运行环境配置成功！现在可以回到根目录双击「一键导出（Windows）.bat」。
echo ====================================================================
pause
exit /b 0
