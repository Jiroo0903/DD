@echo off
chcp 65001 >nul
echo ============================================
echo   组件拆分工具 - SketchUp 插件部署
echo ============================================
echo.

set "SOURCE=%~dp0component_splitter_plugin.rb"

if not exist "%SOURCE%" (
    echo [错误] 找不到插件文件: %SOURCE%
    pause
    exit /b 1
)

setlocal enabledelayedexpansion

echo 正在查找 SketchUp 插件目录...

set "FOUND="
for %%V in (2026 2025 2024) do (
    if not defined FOUND (
        set "PLUGINS=%APPDATA%\SketchUp\SketchUp %%V\SketchUp\Plugins"
        if exist "!PLUGINS!" (
            set "FOUND=1"
            set "VERSION=%%V"
        )
    )
)

if not defined FOUND (
    echo [错误] 未找到 SketchUp 插件目录
    echo 请确认已安装 SketchUp 2024/2025/2026
    pause
    exit /b 1
)

set "TARGET=!PLUGINS!\component_splitter_plugin.rb"

echo.
echo SketchUp 版本: !VERSION!
echo 源文件: %SOURCE%
echo 目标位置: !TARGET!
echo.

copy /Y "%SOURCE%" "!TARGET!"
if !errorlevel! equ 0 (
    echo [成功] 插件已部署到 SketchUp !VERSION!
    echo.
    echo ============================================
    echo   使用方式:
    echo   1. 运行 component_splitter_app.py
    echo   2. 选择 .skp 文件
    echo   3. 点击"开始处理"
    echo ============================================
) else (
    echo [失败] 复制失败
    echo 请右键 → 以管理员身份运行此脚本
)

endlocal
pause
