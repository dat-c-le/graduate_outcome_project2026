@echo off
setlocal
chcp 65001 >nul
title CCB Pipeline - Step B1 (Profile Enrichment)
cd /d "%~dp0"

:: ------------------------------------------------------------------
:: If you're running a NEW batch, change the two lines below:
::   INPUT_FILE  = the file with A2's manually-found LinkedIn URLs
::   OUTPUT_FILE = whatever you want the results saved as
:: Both must be .xlsx files. INPUT_FILE must already sit in this
:: same folder. Everything else can be left alone.
:: ------------------------------------------------------------------
set INPUT_FILE=A2.xlsx
set OUTPUT_FILE=B1 Results (A2).xlsx

echo ============================================================
echo   STEP B1 - PDL Profile Enrichment
echo ============================================================
echo   Input file:  %INPUT_FILE%
echo   Output file: %OUTPUT_FILE%
echo.
echo   This calls the PDL API and can spend credits.
echo   Before it spends anything, it will show you how many rows
echo   actually need a call and the estimated cost, then ask:
echo.
echo       Proceed? [y/N]
echo.
echo   Type Y and press Enter to continue, or just press Enter
echo   (or type N) to cancel safely without spending anything.
echo ============================================================
echo.

where python >nul 2>nul
if %errorlevel%==0 (
    python pdl_b1_enrich_by_url.py "%INPUT_FILE%" "%OUTPUT_FILE%"
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py pdl_b1_enrich_by_url.py "%INPUT_FILE%" "%OUTPUT_FILE%"
    ) else (
        echo.
        echo   ERROR: Python was not found on this computer.
        echo   Please contact Dat before continuing.
    )
)

echo.
echo ============================================================
echo   B1 step finished. Read the messages above for the result.
echo   You can close this window now.
echo ============================================================
pause
