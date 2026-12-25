#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$ROOT_DIR"

echo "===================================================================="
echo "  Excel 配表导出工具 — 自动配置运行环境 (macOS)"
echo "===================================================================="
echo ""

PY_CMD=""
for candidate in "/opt/homebrew/bin/python3" "/usr/local/bin/python3" "$(command -v python3 2>/dev/null || true)"; do
    if [ -n "$candidate" ] && [ -x "$candidate" ]; then
        if "$candidate" -c "import sys; assert sys.version_info >= (3, 9)" >/dev/null 2>&1; then
            PY_CMD="$candidate"
            break
        fi
    fi
done

if [ -z "$PY_CMD" ]; then
    echo "[错误] 未检测到 Python 3.9+！"
    echo "请先双击打开 env_setup/Python官方下载跳转.html 下载并安装 macOS 安装包（.pkg）。"
    if [ -t 0 ]; then
        read -r -p "按回车键关闭窗口..." _
    fi
    exit 1
fi

echo "[1/3] 检测到 Python: $($PY_CMD --version)"

if [ ! -x "$ROOT_DIR/.venv/bin/python" ]; then
    echo "[2/3] 正在创建独立虚拟环境 .venv ..."
    if ! "$PY_CMD" -m venv "$ROOT_DIR/.venv"; then
        echo "[错误] 创建虚拟环境失败，请检查 Python 安装是否完整。"
        if [ -t 0 ]; then
            read -r -p "按回车键关闭窗口..." _
        fi
        exit 1
    fi
else
    echo "[2/3] 检测到已有虚拟环境 .venv，复用之。"
fi

echo "[3/3] 正在安装 requirements.txt 依赖包 ..."
if ! "$ROOT_DIR/.venv/bin/python" -m pip install --upgrade pip -q --timeout 15; then
    "$ROOT_DIR/.venv/bin/python" -m pip install --upgrade pip -q --timeout 15 -i https://pypi.tuna.tsinghua.edu.cn/simple || true
fi
if ! "$ROOT_DIR/.venv/bin/python" -m pip install --timeout 20 -r "$ROOT_DIR/requirements.txt"; then
    echo "[提示] 官方源失败，尝试切换清华大学开源镜像源重试 ..."
    if ! "$ROOT_DIR/.venv/bin/python" -m pip install -r "$ROOT_DIR/requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple; then
        echo "[错误] 依赖安装失败，请检查网络连接后重试。"
        if [ -t 0 ]; then
            read -r -p "按回车键关闭窗口..." _
        fi
        exit 1
    fi
fi

chmod +x "$ROOT_DIR/一键导出（MacOS）.command" "$ROOT_DIR/一键导出（Linux）.sh" 2>/dev/null || true

echo ""
echo "===================================================================="
echo "[完成] 运行环境配置成功！现在可回到根目录双击「一键导出（MacOS）.command」。"
echo "===================================================================="
if [ -t 0 ]; then
    read -r -p "按回车键关闭窗口..." _
fi
