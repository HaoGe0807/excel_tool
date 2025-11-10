#!/bin/bash

echo "========================================"
echo "创建包含Java的独立应用程序"
echo "========================================"
echo ""

# 检查jpackage是否可用
if ! command -v jpackage &> /dev/null; then
    echo "警告: 未找到jpackage命令"
    echo "这需要Java 14+和jpackage工具"
    echo ""
    echo "请先创建一个包含说明的ZIP文件..."
    
    # 创建说明文件
    cat > "$HOME/Desktop/Excel数据分析工具/使用说明.txt" << 'EOF'
Excel数据分析工具使用说明
========================================

重要提示：此工具需要Java环境才能运行！

系统要求：
- Windows: 需要安装Java 8或更高版本
- Mac: 系统通常已包含Java

Windows用户请先安装Java：
1. 访问 https://www.oracle.com/java/technologies/downloads/
2. 下载并安装Java

Mac用户通常可直接运行，如遇到问题：
1. 打开终端
2. 运行命令查看Java版本: java -version

使用方法：
1. 双击运行 Excel处理器GUI.command (Mac) 或 Excel处理器GUI.bat (Windows)
姓. 按提示拖拽Excel文件到窗口
3. 处理完成后，结果会自动保存到桌面

如有问题，请联系技术支持。
EOF
    
    echo "已创建ZIP文件到桌面"
    cd "$HOME/Desktop"
    zip -r "Excel数据分析工具.zip" "Excel数据分析工具"
    echo "完成！"
    exit 0
fi

echo "检测到jpackage，开始创建独立应用..."

# 创建应用程序
echo "正在创建macOS应用程序..."
jpackage --input target \
  --main-jar excel_tool-1.0-SNAPSHOT.jar \
  --main-class org.example.ExcelDataProcessor \
  --name "Excel数据分析工具" \
  --app-version 1.0 \
  --type dmg \
  --dest "$HOME/Desktop" \
  --java-options "-Xmx512m"

if [ $? -eq 0 ]; then
    echo ""
    echo "完成！已创建DMG安装文件到桌面"
else
    echo "创建失败，尝试创建目录应用..."
    jpackage --input target \
      --main-jar excel_tool-1.0-SNAPSHOT.jar \
      --main-class org.example.ExcelDataProcessor \
      --name "Excel数据分析工具" \
      --app-version 1.0 \
      --type app-image \
      --dest "$HOME/Desktop"
    echo "完成！已创建应用程序到桌面"
fi





