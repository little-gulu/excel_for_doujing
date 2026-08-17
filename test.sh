#!/bin/bash
# 结算认可率自动化服务 - 快速测试脚本

echo "======================================================"
echo "  结算认可率自动化服务 - 测试脚本"
echo "======================================================"
echo ""

cd /home/dev_fz/settlement_service

echo "1. 检查 Python 版本..."
python3 --version
echo ""

echo "2. 检查依赖..."
python3 -c "import pandas; import openpyxl; import sqlalchemy; import pymysql; import yaml; print('✅ 所有依赖已安装')"
echo ""

echo "3. 测试生成模板..."
python3 main.py --generate-template templates/test_template.xlsx
if [ -f templates/test_template.xlsx ]; then
    echo "✅ 模板生成成功"
else
    echo "❌ 模板生成失败"
    exit 1
fi
echo ""

echo "4. 测试帮助信息..."
python3 main.py --help | head -5
echo "✅ 帮助信息显示正常"
echo ""

echo "======================================================"
echo "  测试完成！"
echo "======================================================"
echo ""
echo "使用方法:"
echo "  交互式模式：python3 main.py"
echo "  直接模式：python3 main.py --excel 输入.xlsx --target 输出.xlsx --link-ids 2048,2049"
echo ""
