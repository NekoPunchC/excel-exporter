#!/usr/bin/env bash
set -u

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR" || exit 1

export PYTHONUTF8=1

PY_CMD=""
if [ -x "$SCRIPT_DIR/.venv/bin/python" ]; then
    PY_CMD="$SCRIPT_DIR/.venv/bin/python"
else
    for candidate in "$(command -v python3 2>/dev/null || true)" "$(command -v python 2>/dev/null || true)"; do
        if [ -n "$candidate" ] && [ -x "$candidate" ]; then
            if "$candidate" -c "import sys; assert sys.version_info >= (3, 9)" >/dev/null 2>&1; then
                PY_CMD="$candidate"
                break
            fi
        fi
    done
fi

if [ -z "$PY_CMD" ]; then
    echo ""
    echo "===================================================================="
    echo "[错误] 未在本机检测到可用的 Python 3.9+ 运行环境！"
    echo "请参考以下文件完成安装："
    echo "  1. env_setup/Python官方下载跳转.html"
    echo "  2. env_setup/安装依赖（Linux）.sh"
    echo "  说明文档：env_setup/环境安装指南（设计师版）.md"
    echo "===================================================================="
    echo ""
    exit 1
fi

"$PY_CMD" "$SCRIPT_DIR/export.py" "$@"
exit $?
