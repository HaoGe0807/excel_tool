@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ========================================
echo Excel数据分析工具
echo ========================================
echo.

:: 设置Java路径（如果有）
set JAVA_HOME=
if exist "C:\Program Files\Java\jdk-11" set JAVA_HOME=C:\Program Files\Java\jdk-11
if exist "C:\Program Files\Java\jdk-8" set JAVA_HOME=C:\Program Files\Java\jdk-8

:: 获取文件路径 - 支持拖拽文件到窗口
set INPUT_FILE=
echo 请将Excel文件拖拽到这个窗口，然后按回车:
set /p INPUT_FILE=

:: 去除路径两边的引号（如果拖拽的文件路径有引号）
set INPUT_FILE=!INPUT_FILE:"=!

:: 检查文件是否存在
if not exist "!INPUT_FILE!" (
    echo.
    echo 错误: 文件不存在或路径不正确
    echo 文件路径: !INPUT_FILE!
    pause
    exit /b 1
)

:: 设置输出文件路径到桌面
set DESKTOP=%USERPROFILE%\Desktop
set OUTPUT_FILE=%DESKTOP%\处理后_%~nx1

echo.
echo 正在处理文件: !INPUT_FILE!
echo 输出到: !OUTPUT_FILE!
echo.

:: 执行处理
if defined JAVA_HOME (
    "%JAVA_HOME%\bin\java.exe" -jar target\excel_tool-1.0-SNAPSHOT.jar "!INPUT_FILE!" "!OUTPUT_FILE!"
) else (
    java -jar target\excel_tool-1.0-SNAPSHOT.jar "!INPUT_FILE!" "!OUTPUT_FILE!"
)

if %ERRORLEVEL% EQU 0 (
    echo.
    echo 处理完成！文件已保存到桌面。
) else (
    echo.
    echo 处理失败，请检查错误信息。
)

pause

