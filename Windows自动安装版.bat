@echo off
chcp 936 >nul
setlocal enabledelayedexpansion
title Excel Data Processor

echo ========================================
echo Excel Data Analysis Tool
echo ========================================
echo.

:: Find Java installation
set JAVA_CMD=
set JAVA_FOUND=0

echo Checking Java installation...
echo.

:: Method 1: Check if Java is in PATH
java -version >nul 2>&1
if %errorlevel% equ 0 (
    set JAVA_CMD=java
    set JAVA_FOUND=1
    echo [OK] Java found in system PATH
    goto :java_found
)

:: Method 2: Check JAVA_HOME
if defined JAVA_HOME (
    if exist "!JAVA_HOME!\bin\java.exe" (
        set JAVA_CMD="!JAVA_HOME!\bin\java.exe"
        set JAVA_FOUND=1
        echo [OK] Java found in JAVA_HOME: !JAVA_HOME!
        goto :java_found
    )
)

:: Method 3: Search common installation paths
echo Searching for Java in common locations...

:: Search in Program Files\Java
if exist "C:\Program Files\Java\" (
    for /d %%i in ("C:\Program Files\Java\*") do (
        if exist "%%i\bin\java.exe" (
            set JAVA_CMD="%%i\bin\java.exe"
            set JAVA_FOUND=1
            echo [OK] Java found: %%i
            goto :java_found
        )
    )
)

:: Search in Program Files (x86)\Java
if exist "C:\Program Files (x86)\Java\" (
    for /d %%i in ("C:\Program Files (x86)\Java\*") do (
        if exist "%%i\bin\java.exe" (
            set JAVA_CMD="%%i\bin\java.exe"
            set JAVA_FOUND=1
            echo [OK] Java found: %%i
            goto :java_found
        )
    )
)

:: Method 4: Search in registry (common installation path)
for /f "tokens=2*" %%a in ('reg query "HKLM\SOFTWARE\JavaSoft\Java Runtime Environment" /v CurrentVersion 2^>nul') do (
    for /f "tokens=2*" %%c in ('reg query "HKLM\SOFTWARE\JavaSoft\Java Runtime Environment\%%b" /v JavaHome 2^>nul') do (
        if exist "%%d\bin\java.exe" (
            set JAVA_CMD="%%d\bin\java.exe"
            set JAVA_FOUND=1
            echo [OK] Java found via registry: %%d
            goto :java_found
        )
    )
)

:java_found

:: If Java not found, show error and guide user
if !JAVA_FOUND! equ 0 (
    echo.
    echo ==========================================
    echo ERROR: Java not found!
    echo ==========================================
    echo.
    echo Java is required but not detected.
    echo.
    echo Please check:
    echo 1. Is Java installed? Check: C:\Program Files\Java\
    echo 2. After installing Java, you may need to restart this tool
    echo 3. Or add Java to PATH manually
    echo.
    echo Opening Java download page...
    start https://www.oracle.com/java/technologies/downloads/#jdk21-windows
    echo.
    echo Press any key to exit...
    pause >nul
    exit /b 1
)

echo [SUCCESS] Java found: !JAVA_CMD!
echo.

:: Get file path
set INPUT_FILE=
echo Please drag and drop Excel file here, then press Enter:
set /p INPUT_FILE=

:: Remove quotes from path
set INPUT_FILE=!INPUT_FILE:"=!

:: Check if file exists
if not exist "!INPUT_FILE!" (
    echo.
    echo Error: File does not exist or path is incorrect
    echo File path: !INPUT_FILE!
    pause
    exit /b 1
)

echo.
echo Processing file: !INPUT_FILE!
echo.

:: Execute processing
!JAVA_CMD! -jar "%~dp0excel_tool-1.0-SNAPSHOT.jar" "!INPUT_FILE!"

if %ERRORLEVEL% EQU 0 (
    echo.
    echo Processing completed! Output file saved.
    echo.
    
    :: Try to open desktop folder
    explorer %USERPROFILE%\Desktop
) else (
    echo.
    echo Processing failed. Please check error messages.
    echo Make sure Excel file format is correct and contains required columns.
)

echo.
pause

