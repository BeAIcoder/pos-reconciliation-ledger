@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if not errorlevel 1 (
    py -3 "%~dp0merge_pos_pdf_v4.py" --root .
    goto end
)

where python >nul 2>nul
if not errorlevel 1 (
    python "%~dp0merge_pos_pdf_v4.py" --root .
    goto end
)


echo Python was not found. Please install Python or add it to PATH.

:end
echo.
if defined POS_LEDGER_NO_PAUSE exit /b
pause
