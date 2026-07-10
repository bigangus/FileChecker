@echo off
title Build FileChecker EXE
echo ============================================
echo   Build FileChecker to Windows EXE
echo ============================================
echo.

cd /d "%~dp0"

:: ============================================
:: Step 1: Find Python
:: ============================================
set PYTHON=
set PIP=

where python > nul 2>&1
if %errorlevel% equ 0 (
    set PYTHON=python
    set PIP=pip
    goto :found_python
)

for %%p in (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    "%PROGRAMFILES%\Python313\python.exe"
    "%PROGRAMFILES%\Python312\python.exe"
    "%PROGRAMFILES%\Python311\python.exe"
    "C:\Python313\python.exe"
    "C:\Python312\python.exe"
) do (
    if exist %%p (
        set PYTHON=%%p
        set PIP=%%p -m pip
        goto :found_python
    )
)

echo [ERROR] Python not found!
echo.
echo Please install Python first:
echo   1. Visit https://www.python.org/downloads/
echo   2. Download Python 3.10+
echo   3. CHECK "Add Python to PATH" during install !!
echo   4. Run this script again
echo.
pause
exit /b 1

:found_python
echo [OK] Found Python: %PYTHON%
echo.

:: ============================================
:: Step 2: Install dependencies
:: ============================================
echo [1/4] Installing dependencies...
%PIP% install -r requirements.txt -q
if %errorlevel% neq 0 (
    echo [ERROR] Failed to install dependencies
    pause
    exit /b 1
)

:: ============================================
:: Step 3: Install PyInstaller
:: ============================================
echo [2/4] Checking PyInstaller...
%PIP% show pyinstaller > nul 2>&1
if %errorlevel% neq 0 (
    echo Installing PyInstaller...
    %PIP% install pyinstaller -q
)
echo [OK] PyInstaller ready

:: ============================================
:: Step 4: Clean old builds
:: ============================================
echo [3/4] Cleaning old builds...
if exist build rmdir /s /q build 2>nul
if exist dist rmdir /s /q dist 2>nul

:: ============================================
:: Step 5: Build
:: ============================================
echo [4/4] Building EXE (may take a few minutes)...
echo.

%PYTHON% -m PyInstaller --onefile --windowed --name "FileChecker" ^
    --add-data "search_engine.py;." ^
    --clean ^
    main.py

if %errorlevel% equ 0 (
    echo.
    echo ============================================
    echo   SUCCESS!
    echo.
    echo   EXE: dist\FileChecker.exe
    echo.
    echo   Copy this file to any Windows PC,
    echo   no Python required!
    echo ============================================
) else (
    echo.
    echo ============================================
    echo   BUILD FAILED
    echo   Please screenshot the errors above
    echo ============================================
)

echo.
pause
