#!/bin/bash
# 万兴集团发票生成系统 - 启动脚本

echo "======================================"
echo "  万兴集团发票生成系统"
echo "======================================"

# 检查 Python
if ! command -v python3 &> /dev/null; then
    echo "错误：未找到 Python3，请先安装 Python3"
    exit 1
fi

echo "Python 版本：$(python3 --version)"

# 检查并安装依赖
echo ""
echo "检查依赖..."

if ! python3 -c "import openpyxl" 2>/dev/null; then
    echo "正在安装 openpyxl..."
    pip3 install openpyxl -q
fi

if ! python3 -c "from docx import Document" 2>/dev/null; then
    echo "正在安装 python-docx..."
    pip3 install python-docx -q
fi

echo "依赖检查完成"
echo ""

# 启动应用
echo "启动应用程序..."
python3 "$(dirname "$0")/invoice_app.py"
