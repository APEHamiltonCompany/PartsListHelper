@echo off
REM ====================================================================
REM  PartsListHelper - Windows .exe build script
REM
REM  Double-click to run. Builds dist\PartsListHelper.exe
REM  The window stays open at the end so you can read any warnings.
REM  Set PLH_NO_PAUSE=1 to skip the final pause (used by CI/scripts).
REM ====================================================================
setlocal EnableDelayedExpansion

REM Always run from the folder this script lives in.
cd /d "%~dp0"

set "WARNINGS="

REM ---- Use the project virtualenv; fall back to "py"/"python" if it is missing
set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" (
    set "PY="
    where py >nul 2>&1 && set "PY=py"
    if not defined PY (
        where python >nul 2>&1 && set "PY=python"
    )
)
if not defined PY (
    echo ERROR: Python was not found. Create the virtualenv first:  py -3.12 -m venv .venv
    goto :fail
)
echo Using Python: %PY%
"%PY%" --version
if errorlevel 1 (
    echo ERROR: could not run %PY%
    goto :fail
)

echo.
echo === Installing build dependencies ===
"%PY%" -m pip install --upgrade pip
if errorlevel 1 set "WARNINGS=!WARNINGS! [pip upgrade failed]"
"%PY%" -m pip install pyinstaller
if errorlevel 1 (
    echo ERROR: pyinstaller installation failed.
    goto :fail
)

echo.
echo === Running the test suite ===
"%PY%" -m pytest -q
if errorlevel 1 (
    echo ERROR: tests failed; the executable was not built.
    goto :fail
)

echo.
echo === Building executable with PyInstaller ===
"%PY%" -m PyInstaller --noconfirm --clean partslisthelper.spec
if errorlevel 1 (
    echo ERROR: PyInstaller build failed.
    goto :fail
)

if not exist "dist\PartsListHelper.exe" (
    echo ERROR: build finished but dist\PartsListHelper.exe was not found.
    goto :fail
)

echo.
echo ====================================================================
echo  BUILD SUCCEEDED:  %~dp0dist\PartsListHelper.exe
if defined WARNINGS (
    echo  Warnings:!WARNINGS!
) else (
    echo  No warnings.
)
echo ====================================================================
if not defined PLH_NO_PAUSE pause
endlocal
exit /b 0

:fail
echo.
echo ====================================================================
echo  BUILD FAILED - scroll up to see the error above.
if defined WARNINGS echo  Earlier warnings:!WARNINGS!
echo ====================================================================
if not defined PLH_NO_PAUSE pause
endlocal
exit /b 1
