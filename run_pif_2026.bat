@echo off
setlocal
chcp 65001 >nul
title PIF 2026 Processor
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "PYTHON="
where python >nul 2>&1
if not errorlevel 1 (
    set "PYTHON=python"
) else (
    where py >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=py -3"
    )
)

if not defined PYTHON (
    echo Python was not found.
    echo Install Python 3.10 or newer, then add Python to PATH.
    pause
    exit /b 1
)

%PYTHON% -c "import pandas, openpyxl, xlsxwriter, python_calamine, win32com.client" >nul 2>&1
if errorlevel 1 (
    echo Installing required Python packages...
    %PYTHON% -m pip install --disable-pip-version-check -q -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo.
        echo Package installation failed.
        pause
        exit /b 1
    )
)

echo ==================================================
echo   PIF 2026 PROCESSOR
echo ==================================================
echo.

%PYTHON% -u "%~dp0pif_2026.py" %*
if errorlevel 1 (
    echo.
    echo Processing failed. See the error above.
    pause
    exit /b 1
)

echo.
pause
endlocal
exit /b 0
