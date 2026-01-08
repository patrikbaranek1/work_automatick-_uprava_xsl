@echo off
REM ============================================================================
REM RUN SKRIPT - Spustenie CSV→Excel konvertora
REM ============================================================================

REM Skontrolujeme, ci je Python dostupny
python --version >nul 2>&1
if %errorlevel% neq 0 (
    py --version >nul 2>&1
    if %errorlevel% neq 0 (
        echo ❌ CHYBA: Python nie je nainstalovany alebo nie je v PATH!
        echo 📦 Nainstalujte Python z https://www.python.org/downloads/
        pause
        exit /b 1
    )
    set PYTHON_CMD=py
) else (
    set PYTHON_CMD=python
)

REM Spustime program (automaticky nainstaluje chybajuce balicky)
%PYTHON_CMD% Main.py %*

if %errorlevel% neq 0 (
    echo.
    echo ❌ Program skoncil s chybou!
    pause
    exit /b %errorlevel%
)


















