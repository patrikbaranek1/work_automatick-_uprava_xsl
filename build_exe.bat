@echo off
REM ============================================================================
REM BUILD_EXE - Vytvorenie EXE z Main.py pomocou PyInstaller
REM ============================================================================

echo =========================================
echo  Build EXE - CSV ^> Excel konvertor
echo =========================================
echo.

REM Pouzijeme priamo Python launcher "py"
set PYTHON_CMD=py

%PYTHON_CMD% --version >nul 2>&1
if errorlevel 1 goto NOPY

echo Python najdeny: %PYTHON_CMD%
echo.

REM Nainstalujeme / aktualizujeme PyInstaller
echo Instalujem / aktualizujem PyInstaller...
%PYTHON_CMD% -m pip install --upgrade pyinstaller
if errorlevel 1 goto PIPERR

echo.
echo Spustam build EXE (toto moze chvilu trvat)...
echo.

REM Vytvorime jeden spustitelny subor (.exe) pomocou spec suboru
REM Spec subor obsahuje vsetky potrebne konfiguracie a hidden imports
%PYTHON_CMD% -m PyInstaller --noconfirm --clean Predaj_energie_Converter.spec
if errorlevel 1 goto BUILDERR

echo.
echo HOTOVO!
echo Vytvoreny subor: dist\Predaj_energie_Converter.exe
echo.
echo Tento subor mozes skopirovat na iny Windows pocitac a spustit bez instalacie Pythonu.
echo Pozor: niektore antiviry mozu nove EXE chvilu skenovat.
echo.
pause
goto EOF

:NOPY
echo ERROR: Python (py) nie je nainstalovany alebo nie je v PATH.
echo Nainstaluj Python z https://www.python.org/downloads/ alebo oprav PATH.
pause
goto EOF

:PIPERR
echo ERROR: Nepodarilo sa nainstalovat PyInstaller.
pause
goto EOF

:BUILDERR
echo ERROR: Build zlyhal.
pause

:EOF


