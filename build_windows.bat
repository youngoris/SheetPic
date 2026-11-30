@echo off
REM SheetPic Windows 打包入口 (直接委托给 build.py 保持配置单一来源)
REM 用法:
REM   build_windows.bat          - 打包 x86_64 版本
REM   build_windows.bat arm64    - 打包 ARM64 版本

where python >nul 2>nul
if errorlevel 1 (
    echo ERROR: 未找到 Python，请先安装 Python 3.10+
    exit /b 1
)

python build.py %*
set EXIT_CODE=%errorlevel%

echo.
pause
exit /b %EXIT_CODE%
