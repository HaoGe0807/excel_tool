@echo off
chcp 65001 >nul
echo Excel数据分析工具
echo ==================

if "%1"=="" (
    echo 使用方法: process_excel.bat ^<Excel文件路径^>
    echo 示例: process_excel.bat data.xlsx
    pause
    exit /b 1
)

if not exist "%1" (
    echo 错误: 文件 "%1" 不存在
    pause
    exit /b 1
)

echo 正在处理文件: %1
java -jar target\excel_tool-1.0-SNAPSHOT.jar "%1"

if %ERRORLEVEL% EQU 0 (
    echo.
    echo 处理完成！请查看生成的 _processed 文件
) else (
    echo.
    echo 处理失败，请检查错误信息
)

pause

