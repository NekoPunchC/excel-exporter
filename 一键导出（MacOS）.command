#!/usr/bin/env bash
set -u

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR" || exit 1

export PYTHONUTF8=1

PY_CMD=""
if [ -x "$SCRIPT_DIR/.venv/bin/python" ]; then
    PY_CMD="$SCRIPT_DIR/.venv/bin/python"
else
    for candidate in "/opt/homebrew/bin/python3" "/usr/local/bin/python3" "$(command -v python3 2>/dev/null || true)"; do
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
    echo "[错误] 未在 Mac 上检测到可用的 Python 3.9+ 运行环境！"
    echo "请先打开以下文件完成安装："
    echo "  1. env_setup/Python官方下载跳转.html"
    echo "  2. env_setup/安装依赖（MacOS）.command"
    echo "  说明文档：env_setup/环境安装指南（设计师版）.md"
    echo "===================================================================="
    echo ""
    read -r -p "按回车键关闭窗口..." _
    exit 1
fi

"$PY_CMD" "$SCRIPT_DIR/export.py" "$@"
EXIT_CODE=$?

echo ""
if [ "$EXIT_CODE" -ne 0 ]; then
    echo "[提示] 导出过程中存在报错，请查看上方提示并修改对应表格后重试。"
fi

# 若通过 Finder 双击运行（交互式终端），等待用户确认再关闭窗口
if [ -t 0 ]; then
    read -r -p "按回车键关闭窗口..." _
fi
exit "$EXIT_CODE"
