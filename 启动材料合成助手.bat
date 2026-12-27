@echo off
chcp 65001 >nul
setlocal EnableExtensions

rem 双击启动器（Windows）：检查 Python 环境与依赖，然后通过唯一入口 synthesize.py --ui 打开图形工作台。
cd /d "%~dp0"

echo =================================================================
echo   公文材料合成助手 · 正在准备运行环境（Windows）
echo =================================================================

set "PY_CMD="
py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
if %errorlevel%==0 (
    set "PY_CMD=py -3"
) else (
    python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
    if %errorlevel%==0 (
        set "PY_CMD=python"
    )
)

if "%PY_CMD%"=="" (
    echo.
    echo [提示] 未在电脑上找到 Python 3.10 或更高版本。
    echo 下一步怎么做：
    echo   1. 打开浏览器访问 https://www.python.org/downloads/windows/ 下载并安装 Python 3；
    echo   2. 安装时务必勾选底部的 "Add python.exe to PATH"；
    echo   3. 安装完成后，再次双击本文件即可自动启动。
    echo.
    pause
    exit /b 1
)

set "RUN_PY="
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "import docx, pymupdf, PIL, pypdf, lxml, jsonschema" >nul 2>&1
    if %errorlevel%==0 set "RUN_PY=.venv\Scripts\python.exe"
)

if "%RUN_PY%"=="" (
    %PY_CMD% -c "import docx, pymupdf, PIL, pypdf, lxml, jsonschema" >nul 2>&1
    if %errorlevel%==0 set "RUN_PY=%PY_CMD%"
)

if "%RUN_PY%"=="" (
    echo 首次运行或缺少依赖，正在本文件夹内自动创建独立环境（.venv）并安装所需组件...
    echo （不会影响电脑里的其他软件，预计耗时 1～2 分钟）
    if not exist ".venv\Scripts\python.exe" (
        %PY_CMD% -m venv .venv
        if errorlevel 1 (
            echo.
            echo [错误] 无法创建本地虚拟环境（.venv），请把文件夹移到有写入权限的位置（如桌面或 D 盘）后重试。
            echo.
            pause
            exit /b 1
        )
    )
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo [错误] 自动安装组件失败，通常是网络连接异常。
        echo 请确认已联网后重新双击重试；如在内网环境，请联系技术人员协助安装依赖。
        echo.
        pause
        exit /b 1
    )
    set "RUN_PY=.venv\Scripts\python.exe"
)

echo 环境已就绪，正在打开浏览器图形界面...
%RUN_PY% synthesize.py --ui %*
if errorlevel 1 (
    echo.
    echo [提示] 程序异常退出，请查看上方提示信息。
    pause
    exit /b 1
)
