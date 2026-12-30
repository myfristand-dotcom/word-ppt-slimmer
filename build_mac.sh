#!/bin/bash
set -euo pipefail

cd "$(dirname "$0")"

if ! command -v python3 >/dev/null 2>&1; then
  echo "未找到 python3，请先安装 Python 3.11–3.13："
  echo "  https://www.python.org/downloads/  或  brew install python@3.12"
  exit 1
fi

PY_ARCH=$(python3 -c 'import platform; print(platform.machine())')
echo "Python 架构：$PY_ARCH"
if [ "$PY_ARCH" != "arm64" ]; then
  echo "警告：当前 Python 不是 arm64 原生版本，建议安装 Apple Silicon 版 Python 3。"
fi

python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements-mac.txt pyinstaller==6.19.0

python -m PyInstaller --noconfirm --clean --windowed \
  --name "WordPPTPDF瘦身工具_v1.1" \
  --icon "assets/icon.icns" \
  --add-data "assets/icon.ico:assets" \
  --collect-all pikepdf \
  --target-arch arm64 \
  --osx-bundle-identifier "com.libin.wordpptslimmer" \
  main.py

echo ""
echo "构建完成：dist/WordPPTPDF瘦身工具_v1.1.app"
echo "首次打开如提示“无法验证开发者”，可右键点击 .app 选择“打开”，或执行："
echo "xattr -dr com.apple.quarantine \"dist/WordPPTPDF瘦身工具_v1.1.app\""
