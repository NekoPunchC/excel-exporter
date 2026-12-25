"""跨平台字节级一致的 CSV 渲染与原子写盘工具。"""

from __future__ import annotations

import csv
import io
import os
from typing import Any, Dict

from .models import ColumnDef, SheetData
from .parser import format_float_canonical


def _format_cell_for_csv(value: Any, col: ColumnDef) -> str:
    if value is None:
        return ""
    if col.data_type == "INT":
        return str(int(value))
    if col.data_type == "FLOAT":
        return format_float_canonical(float(value))
    return str(value)


def render_csv(sheet: SheetData) -> str:
    """将校验通过的 SheetData 渲染为标准 RFC 4180 CSV 文本（统一 LF 换行）。

    约定：
    - 第 1 行为协议名表头（如 iId,sName,iAge,fHeight），与各语言协议结构体字段名一一对应；
    - 第 2 行起为按行标记过滤且已填充默认值的有效数据行；
    - 全平台统一 UTF-8（无 BOM）+ LF (`\\n`) 换行符，确保 Win/Linux/macOS 输出逐字节一致。
    """
    buf = io.StringIO(newline="")
    writer = csv.writer(
        buf,
        delimiter=",",
        quotechar='"',
        doublequote=True,
        quoting=csv.QUOTE_MINIMAL,
        lineterminator="\n",
    )

    writer.writerow([col.protocol_name for col in sheet.columns])
    for row in sheet.rows:
        writer.writerow(
            [_format_cell_for_csv(val, col) for val, col in zip(row.values, sheet.columns)]
        )
    return buf.getvalue()


def atomic_write_text(file_path: str, content: str) -> None:
    """以 UTF-8 无 BOM + LF 原子写入文件；若写入中途失败，绝不破坏已有目标文件。"""
    abs_path = os.path.abspath(file_path)
    parent = os.path.dirname(abs_path)
    os.makedirs(parent, exist_ok=True)

    normalized = content.replace("\r\n", "\n").replace("\r", "\n")
    tmp_path = f"{abs_path}.tmp.{os.getpid()}"
    try:
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as fp:
            fp.write(normalized)
        os.replace(tmp_path, abs_path)
    except BaseException:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def atomic_write_batch(file_map: Dict[str, str]) -> None:
    """批量原子落盘：先全部写完临时文件，再统一原子替换，尽可能降低半套产出风险。"""
    tmp_pairs: list[tuple[str, str]] = []
    try:
        for file_path, content in file_map.items():
            abs_path = os.path.abspath(file_path)
            os.makedirs(os.path.dirname(abs_path), exist_ok=True)
            normalized = content.replace("\r\n", "\n").replace("\r", "\n")
            tmp_path = f"{abs_path}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8", newline="\n") as fp:
                fp.write(normalized)
            tmp_pairs.append((tmp_path, abs_path))

        for tmp_path, abs_path in tmp_pairs:
            os.replace(tmp_path, abs_path)
    except BaseException:
        for tmp_path, _ in tmp_pairs:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
        raise
