#!/bin/bash
# build.sh - 打包 CSV → Excel 为 Mac .app

set -e

echo "📦 安装依赖..."
pip install -r requirements.txt

echo "🔨 打包应用..."
pyinstaller \
  --name "CSV转Excel" \
  --windowed \
  --onefile \
  --hidden-import=tkinterdnd2 \
  --hidden-import=chardet \
  --hidden-import=openpyxl \
  --hidden-import=pandas \
  main.py

echo ""
echo "✅ 打包完成！"
echo "📂 应用位于：dist/CSV转Excel.app"
echo ""
echo "如需直接运行（不打包），也可以："
echo "  python main.py"
