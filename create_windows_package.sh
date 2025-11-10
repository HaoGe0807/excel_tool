#!/bin/bash

echo "========================================"
echo "创建Windows版本工具包"
echo "========================================"
echo ""

WINDOWS_DIR="$HOME/Desktop/Excel数据分析工具-Windows版"
mkdir -p "$WINDOWS_DIR"

echo "正在复制文件..."

# 复制JAR文件
cp target/excel_tool-1.0-SNAPSHOT.jar "$WINDOWS_DIR/"

# 复制Windows批处理文件
cp "Windows自动安装版.bat" "$WINDOWS_DIR/启动工具.bat"

# 创建详细的安装说明
cat > "$WINDOWS_DIR/安装说明.txt" << 'EOF'
========================================
Excel数据分析工具 - Windows版
========================================

重要：首次使用需要安装Java环境

【安装步骤】

1. 首次运行：
   - 双击运行 "启动工具.bat"
   - 如果提示未安装Java，会自动打开Java下载页面

2. 下载并安装Java：
   - 访问自动打开的网页
   - 下载 "Windows x64 Installer" 版本
   - 运行安装程序，按默认设置安装
   - 安装完成后重启电脑（可选）

3. 使用工具：
   - 双击运行 "启动工具.bat"
   - 将Excel文件拖拽到黑色窗口
   - 按回车开始处理
   - 处理完成后，结果会保存到桌面

【系统要求】
- Windows 7/8/10/11
- Java 8 或更高版本（自动引导下载）

【Excel文件要求】
- 必须包含 "DN (Delivery Note)Data" 工作表
- 必须包含以下列：
  * Currency（币种）
  * Amount To Be Paid（待支付金额）
  * Region（地区）
  * Customer（客户）
- 可选的 "公司名称映射表" 和 "地区翻译" 工作表

【常见问题】
Q: 双击没有反应？
A: 检查是否安装了Java，运行 java -version 查看

Q: 处理失败？
A: 检查Excel文件是否包含必需的列和工作表

Q: 如何确认Java已安装？
A: 打开命令提示符，输入 java -version，应该显示版本号

如有问题，请联系技术支持。
EOF

echo ""
echo "完成！Windows版本已创建到："
echo "$WINDOWS_DIR"
echo ""
echo "现在您可以压缩这个文件夹发送给Windows用户"

