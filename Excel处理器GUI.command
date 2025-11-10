#!/bin/bash

# 首先切换到脚本所在目录，确保能找到jar文件
cd "$(dirname "$0")"

echo "========================================"
echo "Excel数据分析工具"
echo "========================================"
echo ""

# 获取拖拽的文件路径
INPUT_FILE="$1"

if [ -z "$INPUT_FILE" ]; then
    echo "使用方法: 将Excel文件拖拽到这个窗口"
    echo ""
    read -p "请输入Excel文件路径（或直接回车选择文件）: " INPUT_FILE
    
    if [ -z "$INPUT_FILE" ]; then
        # 使用osascript选择文件
        INPUT_FILE=$(osascript -e 'tell application "Finder" to set myFile to choose file with prompt "请选择要处理的Excel文件"' 2>/dev/null)
        
        if [ -n "$INPUT_FILE" ]; then
            INPUT_FILE=$(echo "$INPUT_FILE" | sed 's/file:\/\/localhost//' | sed 's/%20/ /g')
        fi
    fi
    
    if [ -z "$INPUT_FILE" ]; then
        echo "未选择文件，退出"
        exit 1
    fi
fi

# 获取桌面路径
DESKTOP="$HOME/Desktop"

# 生成输出文件名
FILENAME=$(basename "$INPUT_FILE")
OUTPUT_FILE="$DESKTOP/${FILENAME%.*}_processed_processed.xlsx"

echo "正在处理文件: $INPUT_FILE"
echo "输出到: $OUTPUT_FILE"
echo ""

# 执行处理 - 使用当前目录下的JAR文件
JAR_FILE="excel_tool-1.0-SNAPSHOT.jar"
if [ ! -f "$JAR_FILE" ]; then
    JAR_FILE="target/excel_tool-1.0-SNAPSHOT.jar"
fi

java -jar "$JAR_FILE" "$INPUT_FILE"

if [ $? -eq 0 ]; then
    # 查找输出文件
    PROCESSED_FILE="${INPUT_FILE%.*}_processed_processed.xlsx"
    if [ -f "$PROCESSED_FILE" ]; then
        cp "$PROCESSED_FILE" "$OUTPUT_FILE"
        echo ""
        echo "处理完成！文件已保存到桌面: $OUTPUT_FILE"
    fi
else
    echo ""
    echo "处理失败，请检查错误信息。"
fi

echo ""
read -p "按回车键退出..."

