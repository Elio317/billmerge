@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PYW="
for %%P in (pythonw.exe) do set "PYW=%%~$PATH:P"
if defined PYW (
    start "" "%PYW%" "%~dp0gui.py"
    exit /b 0
)

where py.exe >nul 2>nul
if not errorlevel 1 (
    start "" py.exe -3w "%~dp0gui.py"
    exit /b 0
)

where python.exe >nul 2>nul
if not errorlevel 1 (
    start "" python.exe "%~dp0gui.py"
    exit /b 0
)

echo.
echo   没有找到 Python。
echo   请先安装 Python 3.9 或更高版本（安装时勾选 "Add Python to PATH"），
echo   然后运行 "环境自检.bat" 确认依赖是否齐全。
echo.
pause
