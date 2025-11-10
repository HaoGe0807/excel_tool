#!/bin/bash

echo "========================================"
echo "创建独立可执行版本"
echo "========================================"
echo ""

# 创建桌面上的文件夹
STANDALONE_DIR="$HOME/Desktop/Excel数据分析工具"
mkdir -p "$STANDALONE_DIR"

echo "正在复制文件..."

# 复制JAR文件
cp target/excel_tool-1.0-SNAPSHOT.jar "$STANDALONE_DIR/"

# 复制启动脚本
cp Excel处理器GUI.command "$STANDALONE_DIR/"
chmod +x "$STANDALONE_DIR/Excel处理器GUI.command"

# 复制使用说明
cp 使用指南.md "$STANDALONE_DIR/使用说明.txt" 2>/dev/null || cp 使用指南.md "$STANDALONE_DIR/使用说明.md"

echo ""
echo "完成！工具已复制到桌面："
echo "$STANDALONE_DIR"
echo ""
echo "现在您可以："
echo "1. 进入 $STANDALONE_DIR 文件夹"
echo "2. 双击运行 Excel处理器GUI.command"
echo "3. 或从桌面直接运行"

