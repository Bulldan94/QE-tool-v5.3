@echo off
REM Windows 一键打包：生成 EVW_QE_DrawingSummaryTool.exe
REM 依赖：已安装 Python 3（勾选 Add to PATH）
cd /d "%~dp0"

echo ==> 安装依赖
python -m pip install --upgrade pip
pip install pyinstaller pymupdf openpyxl pillow

echo ==> 生成图标 (ico/png)
python make_icon.py || echo   图标生成失败，将以默认图标继续

cd ..
set ICON=
if exist packaging\appicon.ico set ICON=--icon packaging\appicon.ico

echo ==> PyInstaller 打包 exe (单文件)
python -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name EVW_QE_DrawingSummaryTool ^
  --add-data "icon_1024.png;." ^
  --hidden-import openpyxl ^
  %ICON% ^
  --distpath packaging\dist --workpath packaging\build --specpath packaging ^
  app.py

echo ==> 完成：packaging\dist\EVW_QE_DrawingSummaryTool.exe
pause
