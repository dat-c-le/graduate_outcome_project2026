@echo off
setlocal
chcp 65001 >nul
title CCB Pipeline - Step A1 (Identity Resolution)
cd /d "%~dp0"

:: ------------------------------------------------------------------
:: If you're running a NEW batch, change the line below to that
:: file's name (it must be an .xlsx sitting in this same folder).
:: Everything else can be left alone.
:: ------------------------------------------------------------------
set SOURCE_FILE=Summer 2023 - Summer 2026.xlsx

echo ============================================================
echo   STEP A1 - PDL Identity Resolution
echo ============================================================
echo   Source file: %SOURCE_FILE%
echo.
echo   This calls the PDL API and can spend credits.
echo   Before it spends anything, it will show you how many rows
echo   are new (rows it has already done before cost nothing to
echo   repeat) and ask:
echo.
echo       Proceed? [y/N]
echo.
echo   Type Y and press Enter to continue, or just press Enter
echo   (or type N) to cancel safely without spending anything.
echo ============================================================
echo.

where python >nul 2>nul
if %errorlevel%==0 (
    python pdl_a1_enrich.py --source "%SOURCE_FILE%"
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py pdl_a1_enrich.py --source "%SOURCE_FILE%"
    ) else (
        echo.
        echo   ERROR: Python was not found on this computer.
        echo   Please contact Dat before continuing.
    )
)

echo.
echo ============================================================
echo   A1 step finished. Read the messages above for the result.
echo   You can close this window now.
echo ============================================================
pause
