@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul

echo ================================================================
echo   PDF2Word Windows One-Click Builder / 一键打包 PDF2Word.exe
echo ================================================================

rem Switch to project root (parent of packaging\)
cd /d "%~dp0.."
echo [INFO] Project Root / 项目目录: %CD%

rem [1/4] Detect Python interpreter
echo.
echo [1/4] Checking Python environment / 检查 Python 环境...
set "PYTHON_CMD="
where python >nul 2>&1
if %ERRORLEVEL%==0 (
    set "PYTHON_CMD=python"
) else (
    where py >nul 2>&1
    if %ERRORLEVEL%==0 (
        set "PYTHON_CMD=py -3"
    )
)

if "%PYTHON_CMD%"=="" (
    echo [ERROR] Python 3.10+ not found in PATH.
    echo [错误] 未在系统 PATH 中找到 Python，请先安装 Python 3.10 或更高版本。
    goto :fail
)

%PYTHON_CMD% --version
if errorlevel 1 (
    echo [ERROR] Failed to execute Python / 无法运行 Python。
    goto :fail
)

rem [2/4] Install dependencies and PyInstaller
echo.
echo [2/4] Installing dependencies / 安装项目依赖与打包工具...
%PYTHON_CMD% -m pip install -e ".[dev,packaging]"
if errorlevel 1 (
    echo [ERROR] pip install failed / 依赖安装失败，请检查网络连接或镜像源。
    goto :fail
)

rem [3/4] Run test suite
echo.
echo [3/4] Running pytest / 运行自动化测试...
%PYTHON_CMD% -m pytest
if errorlevel 1 (
    echo [ERROR] pytest failed / 测试未通过，已停止打包。
    goto :fail
)

rem [4/4] Build standalone PDF2Word.exe via build_exe.py
echo.
echo [4/4] Building dist\PDF2Word.exe / 正在打包 Windows 独立可执行文件...
%PYTHON_CMD% packaging\build_exe.py --skip-tests %*
if errorlevel 1 (
    echo [ERROR] Build failed / 打包失败。
    goto :fail
)

echo.
echo ================================================================
echo   SUCCESS / 打包完成!
echo   EXE 路径 / Output: %CD%\dist\PDF2Word.exe
echo   双击即可启动桌面版 (内置一键启动网页版按钮)
echo ================================================================
if not defined CI if not defined NO_PAUSE pause
exit /b 0

:fail
echo.
echo ================================================================
echo   FAILED / 打包中止，请查看上方错误信息。
echo ================================================================
if not defined CI if not defined NO_PAUSE pause
exit /b 1
