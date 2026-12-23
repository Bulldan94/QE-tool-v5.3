#!/bin/bash
# macOS 一键打包：生成 EVW QE Drawing Summary Tool.app
# 依赖：已安装 Xcode 命令行工具（xcode-select --install）、Python3
set -e
cd "$(dirname "$0")"

echo "==> 生成图标 (icns/ico/png)"
python3 make_icon.py || echo "  图标生成失败，将以默认图标继续"

cd ..
ICON=""
[ -f packaging/appicon.icns ] && ICON="--icon packaging/appicon.icns"

echo "==> PyInstaller 打包 .app"
python3 -m PyInstaller --noconfirm --clean --windowed \
  --name "EVW QE Drawing Summary Tool" \
  --add-data "icon_1024.png:." \
  --hidden-import openpyxl \
  $ICON \
  --distpath packaging/dist --workpath packaging/build --specpath packaging \
  app.py

echo "==> 完成：packaging/dist/EVW QE Drawing Summary Tool.app"
echo "    可直接拖到「应用程序」，或压缩分发：ditto -c -k --sequesterRsrc packaging/dist/*.app 图纸尺寸提取.zip"
