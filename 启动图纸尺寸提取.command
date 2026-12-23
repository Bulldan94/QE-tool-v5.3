#!/bin/zsh
# macOS 启动器：双击运行图纸尺寸提取工具
cd "$(dirname "$0")"
if ! python3 -c "import pymupdf, openpyxl" 2>/dev/null; then
  echo "首次运行，正在安装依赖（需要网络）…"
  python3 -m pip install --user pymupdf openpyxl || { echo "依赖安装失败，请手动执行: pip3 install pymupdf openpyxl"; exit 1; }
fi
python3 app.py
