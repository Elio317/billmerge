@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "BILLMERGE_NO_PAUSE=1"

where python.exe >nul 2>nul && goto use_python
where py.exe >nul 2>nul && goto use_py
echo.
echo   没有找到 Python，请先安装 Python 3.9+ 并勾选 "Add Python to PATH"。
echo.
pause
exit /b 1

:use_python
python -X utf8 doctor.py
goto done

:use_py
py -3 -X utf8 doctor.py
goto done

:done
echo.
pause
