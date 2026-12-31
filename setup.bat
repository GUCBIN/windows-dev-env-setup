@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
set "PS1=%SCRIPT_DIR%setup-environment.ps1"

if not exist "%PS1%" (
    echo [错误] 找不到脚本: %PS1%
    echo 请确认 setup-environment.ps1 与本 bat 文件在同一个目录。
    pause
    exit /b 1
)

net session >nul 2>&1
if %errorlevel%==0 (set "ADMIN=是") else (set "ADMIN=否")

REM 带参数直接透传（方便命令行使用），不进菜单
if not "%~1"=="" (
    powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%PS1%" %*
    exit /b %errorlevel%
)

:menu
cls
echo ============================================================
echo             Windows 开发环境部署助手
echo ============================================================
echo   当前管理员状态 : %ADMIN%
echo   环境变量        : 系统级优先，无管理员自动降级用户级
echo   根目录          : 交互可选盘，全自动默认 C 盘
echo ------------------------------------------------------------
echo   [1] 只检查（列出已装 / 未装，不做改动）
echo   [2] 交互式安装（逐个选择装法，推荐）
echo   [3] 全自动安装（自动下载最新版）
echo   [4] 纯手动（只检测 + 配置环境变量）
echo   [5] 强制重装 / 更新
echo   [6] 卸载 / 清理
echo   [7] 只下载安装包
echo   [8] 单工具安装
echo   [9] 一键安装 Python 常用库
echo   [10] 环境体检（诊断）
echo   [11] 打包离线安装包
echo   [12] 按配置文件部署
echo   [0] 退出
echo ------------------------------------------------------------
set "choice="
set /p "choice=请输入序号 [0-12]: "

if "%choice%"=="1" (
    call :run -Mode Check
    goto :menu
)
if "%choice%"=="2" (
    call :run
    goto :menu
)
if "%choice%"=="3" (
    call :run -Mode Auto
    goto :menu
)
if "%choice%"=="4" (
    call :run -Mode Manual
    goto :menu
)
if "%choice%"=="5" (
    call :run -Mode Force
    goto :menu
)
if "%choice%"=="6" (
    call :run -Mode Uninstall
    goto :menu
)
if "%choice%"=="7" (
    call :run -Mode Download
    goto :menu
)
if "%choice%"=="8" (
    call :run -Mode Single
    goto :menu
)
if "%choice%"=="9" (
    call :run -Mode PipLibs
    goto :menu
)
if "%choice%"=="10" (
    call :run -Mode Doctor
    goto :menu
)
if "%choice%"=="11" (
    call :run -Mode Bundle
    goto :menu
)
if "%choice%"=="12" (
    call :run -Mode Config
    goto :menu
)
if "%choice%"=="0" (
    exit /b 0
)

echo.
echo [提示] 输入无效，请重新选择。
pause >nul
goto :menu

:run
echo.
echo ============================================================
echo   正在启动部署脚本，请稍候 ...
echo ============================================================
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%PS1%" %*
echo.
echo ============================================================
echo   执行完成，按任意键返回菜单 ...
echo ============================================================
pause
goto :eof

