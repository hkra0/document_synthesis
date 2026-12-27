#!/usr/bin/env bash
set -euo pipefail

# 双击启动器（macOS）：检查 Python 环境与依赖，然后通过唯一入口 synthesize.py --ui 打开图形工作台。
cd "$(dirname "$0")"

pause_on_error() {
  echo ""
  echo "按回车键关闭窗口..."
  read -r _
}

echo "================================================================="
echo "  公文材料合成助手 · 正在准备运行环境（macOS）"
echo "================================================================="

# 1. 查找 Python 3.10+
PY_BIN=""
for candidate in \
  "$(command -v python3 2>/dev/null || true)" \
  "/Library/Frameworks/Python.framework/Versions/Current/bin/python3" \
  "/opt/homebrew/bin/python3" \
  "/usr/local/bin/python3" \
  "/usr/bin/python3"; do
  if [ -n "$candidate" ] && [ -x "$candidate" ]; then
    if "$candidate" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" 2>/dev/null; then
      PY_BIN="$candidate"
      break
    fi
  fi
done

if [ -z "$PY_BIN" ]; then
  echo ""
  echo "[提示] 未在电脑上找到 Python 3.10 或更高版本。"
  echo "下一步怎么做："
  echo "  1. 打开浏览器访问 https://www.python.org/downloads/macos/ 下载并安装最新版 Python 3；"
  echo "  2. 安装完成后，再次双击本文件即可自动启动。"
  pause_on_error
  exit 1
fi

# 2. 优先复用已有满足依赖的环境（.venv 或当前 Python），缺依赖时自动在项目内建 .venv 安装
check_deps() {
  "$1" -c "import docx, pymupdf, PIL, pypdf, lxml, jsonschema" 2>/dev/null
}

RUN_PY=""
if [ -x ".venv/bin/python" ] && check_deps ".venv/bin/python"; then
  RUN_PY=".venv/bin/python"
elif check_deps "$PY_BIN"; then
  RUN_PY="$PY_BIN"
else
  echo "首次运行或缺少依赖，正在项目目录内自动创建独立环境（.venv）并安装所需组件..."
  echo "（只会安装在本文件夹内，不会影响你电脑里的其他软件；预计耗时 1～2 分钟）"
  if [ ! -x ".venv/bin/python" ]; then
    if ! "$PY_BIN" -m venv .venv; then
      echo ""
      echo "[错误] 无法创建本地 Python 虚拟环境 (.venv)。"
      echo "请确认本文件夹具有写入权限，或把整个文件夹移到“文稿/桌面”后重试。"
      pause_on_error
      exit 1
    fi
  fi
  if ! .venv/bin/python -m pip install --upgrade pip >/dev/null 2>&1; then
    true
  fi
  if ! .venv/bin/python -m pip install -r requirements.txt; then
    echo ""
    echo "[错误] 自动安装组件失败，通常是网络波动或需要代理。"
    echo "下一步怎么做："
    echo "  1. 请确认电脑已连接互联网后再次双击重试；"
    echo "  2. 如在校园网/内网环境，可让信息化或技术支持协助执行 pip install -r requirements.txt。"
    pause_on_error
    exit 1
  fi
  RUN_PY=".venv/bin/python"
fi

echo "环境已就绪，正在打开浏览器图形界面..."
if ! "$RUN_PY" synthesize.py --ui "$@"; then
  echo ""
  echo "[提示] 程序意外退出，请查看上方报错信息。"
  pause_on_error
  exit 1
fi
