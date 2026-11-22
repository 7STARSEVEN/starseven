@echo off
rem  SAM statement reconciliation - double-click to run.
rem  Put SAM's files and your payments.csv in the "input" folder first.
chcp 65001 >nul
cd /d "%~dp0"
title SAM Reconciliation

where py >nul 2>nul
if %errorlevel%==0 (
    set PY=py -3
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        echo Python is not installed. See README.txt, step 1.
        pause
        exit /b 1
    )
    set PY=python
)

%PY% -c "import openpyxl, pdfplumber" >nul 2>nul
if errorlevel 1 (
    echo openpyxl / pdfplumber are missing. Run this once:  %PY% -m pip install openpyxl pdfplumber
    pause
    exit /b 1
)

%PY% reconcile.py %*
echo.
pause
