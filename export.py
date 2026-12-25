#!/usr/bin/env python3
"""Excel 配表导出工具命令行入口。

用法示例:
    python export.py               # 增量导出（自动跳过未修改的表格）
    python export.py --force       # 强制全量重新导出所有已配置表格
    python export.py --verbose     # 输出每个生成文件的明细路径
"""

from __future__ import annotations

import argparse
import os
import sys

# 确保从任意工作目录调用本脚本时都能定位同目录下的 exporter 与 configs.py
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

# Windows 下将标准输出统一调整为 UTF-8，避免中文报错在 GBK 控制台出现乱码
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from exporter.runner import load_config_from_file, run_export  # noqa: E402


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="将 DataTables/ 下的 .xlsm 配表导出为跨平台一致的 CSV 与多语言读取协议。"
    )
    parser.add_argument(
        "-c",
        "--config",
        default=os.path.join(SCRIPT_DIR, "configs.py"),
        help="配置文件路径（默认同目录下的 configs.py）",
    )
    parser.add_argument(
        "-f",
        "--force",
        action="store_true",
        help="忽略增量缓存，强制重新校验并导出所有配置的工作表",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="打印每张表导出的全部文件路径",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_arg_parser().parse_args(argv)
    try:
        config = load_config_from_file(args.config)
    except Exception as exc:
        print(f"[配置错误] 无法加载配置文件 {args.config}: {exc}", file=sys.stderr)
        return 2

    summary = run_export(config, force=args.force, verbose=args.verbose)
    return 1 if summary.has_errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
