@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo   收款认领POS台账 - 换电脑环境自检
echo ============================================

where py >nul 2>nul
if not errorlevel 1 (
    py -3 "%~dp0check_env.py"
    goto end
)

where python >nul 2>nul
if not errorlevel 1 (
    python "%~dp0check_env.py"
    goto end
)

echo Python was not found. Please install Python or add it to PATH.

:end
echo.
pause
