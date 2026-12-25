#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$ROOT_DIR"

echo "===================================================================="
echo "  Excel 配表导出工具 — 自动配置运行环境 (Linux)"
echo "===================================================================="
echo ""

PY_CMD=""
if command -v python3 >/dev/null 2>&1; then
    PY_CMD="$(command -v python3)"
elif command -v python >/dev/null 2>&1; then
    PY_CMD="$(command -v python)"
fi

if [ -z "$PY_CMD" ]; then
    echo "[错误] 未检测到 python3，请先安装 Python 3.9+："
    echo "  Ubuntu/Debian: sudo apt update && sudo apt install -y python3 python3-venv python3-pip"
    echo "  Fedora/RHEL  : sudo dnf install -y python3 python3-pip"
    exit 1
fi

"$PY_CMD" -c "import sys; assert sys.version_info >= (3, 9), sys.version" || {
    echo "[错误] Python 版本过低，请升级至 Python 3.9 及以上。"
    exit 1
}

echo "[1/3] 检测到 Python: $($PY_CMD --version)"

if [ ! -x "$ROOT_DIR/.venv/bin/python" ]; then
    echo "[2/3] 正在创建独立虚拟环境 .venv ..."
    "$PY_CMD" -m venv "$ROOT_DIR/.venv"
else
    echo "[2/3] 检测到已有虚拟环境 .venv，复用之。"
fi

echo "[3/3] 正在安装 requirements.txt 依赖包 ..."
if ! "$ROOT_DIR/.venv/bin/python" -m pip install --upgrade pip -q --timeout 15; then
    "$ROOT_DIR/.venv/bin/python" -m pip install --upgrade pip -q --timeout 15 -i https://pypi.tuna.tsinghua.edu.cn/simple || true
fi
if ! "$ROOT_DIR/.venv/bin/python" -m pip install --timeout 20 -r "$ROOT_DIR/requirements.txt"; then
    echo "[提示] 官方源失败，尝试切换清华大学开源镜像源重试 ..."
    "$ROOT_DIR/.venv/bin/python" -m pip install -r "$ROOT_DIR/requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple
fi

chmod +x "$ROOT_DIR/一键导出（Linux）.sh" "$ROOT_DIR/一键导出（MacOS）.command" 2>/dev/null || true

echo ""
echo "===================================================================="
echo "[完成] 运行环境配置成功！现在可运行根目录的 ./一键导出（Linux）.sh"
echo "===================================================================="
