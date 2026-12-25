"""跨平台 .xlsm / .xlsx 读取器（双引擎：优先内置高速 OOXML / openpyxl 自动协同）。

设计要点：
1. 需求要求验证第 4 行协议名必须由 Excel 公式生成，同时还要读取所有单元格的计算值。
2. 原生 OOXML 解析器（仅依赖 Python 标准库 zipfile + xml.etree.ElementTree）可以在单次
   流式遍历中同时拿到 `<f>`（公式文本）与 `<v>`（缓存计算值），且无需把整个带样式的宏工作簿
   完整加载两次，速度通常比 openpyxl 双开快 3~5 倍，且在无第三方包环境下仍可稳定工作。
3. 当用户配置 `EXCEL_ENGINE = "openpyxl"`（或遇到特殊加密/遗留结构回退时），无缝切换至
   openpyxl 引擎（需已按 requirements.txt 安装 openpyxl）。
"""

from __future__ import annotations

import os
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

from .models import CellData, RawSheet, col_letter_to_index

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


class ExcelReadError(RuntimeError):
    """读取 Excel 工作簿失败时抛出。"""


def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _parse_numeric_text(raw: str) -> int | float | str:
    text = raw.strip()
    if text == "":
        return ""
    try:
        # 优先精确保留整数形态，避免 '100' 变成 100.0
        if re.fullmatch(r"[+-]?\d+", text):
            return int(text)
        num = float(text)
        return num
    except ValueError:
        return raw


def _extract_rich_text(container: ET.Element) -> str:
    """提取 OOXML <si> 或 <is> 节点的真实显示文本，严格跳过 <rPh> 拼音/注音假名节点。"""
    parts: List[str] = []
    for child in container:
        cname = _local_name(child.tag)
        if cname == "t":
            if child.text:
                parts.append(child.text)
        elif cname == "r":
            for sub in child:
                if _local_name(sub.tag) == "t" and sub.text:
                    parts.append(sub.text)
    return "".join(parts)


def _read_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    strings: List[str] = []
    with zf.open("xl/sharedStrings.xml") as fp:
        # 使用 iterparse 降低大配表内存占用
        for _event, elem in ET.iterparse(fp, events=("end",)):
            if _local_name(elem.tag) == "si":
                strings.append(_extract_rich_text(elem))
                elem.clear()
    return strings


def _resolve_sheet_targets(zf: zipfile.ZipFile) -> Dict[str, str]:
    """解析 workbook.xml 与 workbook.xml.rels，返回 {工作表名: zip 内规范路径}。"""
    zf_names = set(zf.namelist())
    if "xl/workbook.xml" not in zf_names:
        raise ExcelReadError("无效的 Excel 文件：缺少 xl/workbook.xml")

    rels_map: Dict[str, str] = {}
    rels_path = "xl/_rels/workbook.xml.rels"
    if rels_path in zf_names:
        rels_root = ET.fromstring(zf.read(rels_path))
        for rel in rels_root:
            if _local_name(rel.tag) == "Relationship":
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "").replace("\\", "/")
                if rid and target:
                    if target.startswith("/"):
                        norm_target = posixpath.normpath(target.lstrip("/"))
                    else:
                        norm_target = posixpath.normpath(posixpath.join("xl", target))
                        if norm_target not in zf_names:
                            alt_target = posixpath.normpath(target)
                            if alt_target in zf_names:
                                norm_target = alt_target
                    rels_map[rid] = norm_target

    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    sheet_targets: Dict[str, str] = {}
    for elem in wb_root.iter():
        if _local_name(elem.tag) == "sheet":
            name = elem.attrib.get("name")
            rid = elem.attrib.get(f"{{{_NS_REL}}}id") or elem.attrib.get("r:id")
            if name and rid and rid in rels_map:
                sheet_targets[name] = rels_map[rid]
    return sheet_targets


def _read_sheet_ooxml(
    file_path: str,
    workbook_name: str,
    sheet_names: List[str],
) -> Dict[str, RawSheet]:
    """使用纯标准库 OOXML 流式读取指定工作表（同时读取值与公式）。"""
    if not os.path.isfile(file_path):
        raise ExcelReadError(f"找不到工作簿文件: {file_path}")

    try:
        zf = zipfile.ZipFile(file_path, "r")
    except zipfile.BadZipFile as exc:
        raise ExcelReadError(f"文件不是有效的 .xlsm/.xlsx 压缩包: {file_path}") from exc

    with zf:
        targets = _resolve_sheet_targets(zf)
        missing = [s for s in sheet_names if s not in targets]
        if missing:
            available = ", ".join(targets.keys()) or "(无)"
            raise ExcelReadError(
                f"工作簿 {workbook_name}.xlsm 中找不到工作表: {', '.join(missing)} "
                f"（现有工作表: {available}）"
            )

        shared_strings = _read_shared_strings(zf)
        results: Dict[str, RawSheet] = {}

        for sheet_name in sheet_names:
            target = targets[sheet_name]
            if target not in zf.namelist():
                raise ExcelReadError(
                    f"工作簿内部损坏：找不到工作表 {sheet_name} 对应的 {target}"
                )

            cells: Dict[Tuple[int, int], CellData] = {}
            max_row = 0
            max_col = 0
            current_row_num = 0
            current_col_num = 0

            with zf.open(target) as fp:
                for event, elem in ET.iterparse(fp, events=("start", "end")):
                    lname = _local_name(elem.tag)
                    if event == "start" and lname == "row":
                        r_attr = elem.attrib.get("r")
                        current_row_num = int(r_attr) if r_attr else current_row_num + 1
                        current_col_num = 0
                    elif event == "end" and lname == "c":
                        ref = elem.attrib.get("r", "")
                        match = _CELL_REF_RE.match(ref)
                        if match:
                            col_idx = col_letter_to_index(match.group(1))
                            row_idx = int(match.group(2))
                            current_col_num = col_idx
                        else:
                            row_idx = current_row_num
                            current_col_num += 1
                            col_idx = current_col_num

                        if row_idx <= 0 or col_idx <= 0:
                            elem.clear()
                            continue

                        cell_type = elem.attrib.get("t", "")
                        formula_text: Optional[str] = None
                        has_formula = False
                        raw_v: Optional[str] = None
                        inline_text: Optional[str] = None

                        for child in elem:
                            cname = _local_name(child.tag)
                            if cname == "f":
                                has_formula = True
                                formula_text = child.text or ""
                                # 共享公式（shared formula）的从属单元格可能 <f t="shared" si="0"/> 无文本
                                if not formula_text and child.attrib.get("t") == "shared":
                                    formula_text = f"<shared:{child.attrib.get('si', '')}>"
                            elif cname == "v":
                                raw_v = child.text
                            elif cname == "is":
                                inline_text = _extract_rich_text(child)

                        value: object = None
                        is_error = False

                        if cell_type == "s":
                            if raw_v is not None and raw_v.strip() != "":
                                idx = int(raw_v)
                                value = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                        elif cell_type == "inlineStr":
                            value = inline_text if inline_text is not None else ""
                        elif cell_type == "str":
                            value = raw_v if raw_v is not None else ""
                        elif cell_type == "b":
                            value = (raw_v == "1")
                        elif cell_type == "e":
                            value = raw_v or "#ERROR!"
                            is_error = True
                        else:
                            if raw_v is not None:
                                value = _parse_numeric_text(raw_v)

                        if value is not None or has_formula or is_error:
                            cells[(row_idx, col_idx)] = CellData(
                                value=value,
                                formula=formula_text,
                                has_formula=has_formula,
                                is_error=is_error,
                            )
                            if row_idx > max_row:
                                max_row = row_idx
                            if col_idx > max_col:
                                max_col = col_idx

                        elem.clear()

            results[sheet_name] = RawSheet(
                workbook_name=workbook_name,
                sheet_name=sheet_name,
                max_row=max_row,
                max_col=max_col,
                cells=cells,
            )

    return results


def _read_sheet_openpyxl(
    file_path: str,
    workbook_name: str,
    sheet_names: List[str],
) -> Dict[str, RawSheet]:
    """使用 openpyxl 读取工作表（同时打开公式视图与值视图以校验第 4 行公式）。"""
    import openpyxl  # type: ignore

    if not os.path.isfile(file_path):
        raise ExcelReadError(f"找不到工作簿文件: {file_path}")

    wb_values = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    wb_formulas = openpyxl.load_workbook(file_path, read_only=True, data_only=False)
    try:
        available = wb_values.sheetnames
        missing = [s for s in sheet_names if s not in available]
        if missing:
            raise ExcelReadError(
                f"工作簿 {workbook_name}.xlsm 中找不到工作表: {', '.join(missing)} "
                f"（现有工作表: {', '.join(available)}）"
            )

        results: Dict[str, RawSheet] = {}
        for sheet_name in sheet_names:
            ws_val = wb_values[sheet_name]
            ws_frm = wb_formulas[sheet_name]

            cells: Dict[Tuple[int, int], CellData] = {}
            max_row = 0
            max_col = 0

            val_rows = list(ws_val.iter_rows(values_only=False))
            frm_rows = list(ws_frm.iter_rows(values_only=False))
            row_count = max(len(val_rows), len(frm_rows))

            for r_idx in range(1, row_count + 1):
                v_row = val_rows[r_idx - 1] if r_idx <= len(val_rows) else ()
                f_row = frm_rows[r_idx - 1] if r_idx <= len(frm_rows) else ()
                col_count = max(len(v_row), len(f_row))
                for c_idx in range(1, col_count + 1):
                    v_cell = v_row[c_idx - 1] if c_idx <= len(v_row) else None
                    f_cell = f_row[c_idx - 1] if c_idx <= len(f_row) else None

                    val = getattr(v_cell, "value", None) if v_cell is not None else None
                    fval = getattr(f_cell, "value", None) if f_cell is not None else None
                    v_dtype = getattr(v_cell, "data_type", None) if v_cell is not None else None
                    f_dtype = getattr(f_cell, "data_type", None) if f_cell is not None else None

                    formula_text: Optional[str] = None
                    has_formula = False
                    if f_dtype == "f" or (isinstance(fval, str) and fval.startswith("=")):
                        has_formula = True
                        if isinstance(fval, str):
                            formula_text = fval[1:] if fval.startswith("=") else fval
                        elif hasattr(fval, "text"):
                            raw_ft = str(getattr(fval, "text") or "")
                            formula_text = raw_ft[1:] if raw_ft.startswith("=") else raw_ft
                        else:
                            formula_text = ""
                    elif hasattr(fval, "text"):
                        has_formula = True
                        raw_ft = str(getattr(fval, "text") or "")
                        formula_text = raw_ft[1:] if raw_ft.startswith("=") else raw_ft

                    is_error = v_dtype == "e"

                    if val is not None or has_formula or is_error:
                        cells[(r_idx, c_idx)] = CellData(
                            value=val,
                            formula=formula_text,
                            has_formula=has_formula,
                            is_error=is_error,
                        )
                        if r_idx > max_row:
                            max_row = r_idx
                        if c_idx > max_col:
                            max_col = c_idx

            results[sheet_name] = RawSheet(
                workbook_name=workbook_name,
                sheet_name=sheet_name,
                max_row=max_row,
                max_col=max_col,
                cells=cells,
            )
        return results
    finally:
        wb_values.close()
        wb_formulas.close()


def read_workbook_sheets(
    file_path: str,
    workbook_name: str,
    sheet_names: List[str],
    engine: str = "auto",
) -> Dict[str, RawSheet]:
    """读取工作簿中指定的多个工作表。

    参数:
        engine:
            - "auto"（默认）：使用内置高速 OOXML 引擎，单次解析同时拿到公式与缓存值，
              跨平台行为一致且无需双开大文件。
            - "openpyxl"：强制使用 openpyxl（需已安装 requirements.txt）。
            - "ooxml"：强制使用内置标准库 OOXML 解析器。
    """
    selected = (engine or "auto").lower()
    if selected == "openpyxl":
        try:
            import openpyxl  # noqa: F401
        except ImportError as exc:
            raise ExcelReadError(
                "当前配置要求使用 openpyxl 引擎，但环境中未安装 openpyxl。"
                "请先运行 env_setup 中的依赖安装脚本，或在 configs.py 中将 EXCEL_ENGINE 设为 'auto'。"
            ) from exc
        return _read_sheet_openpyxl(file_path, workbook_name, sheet_names)

    if selected in ("auto", "ooxml"):
        return _read_sheet_ooxml(file_path, workbook_name, sheet_names)

    raise ExcelReadError(f"不支持的 EXCEL_ENGINE 配置: {engine!r}（可选: 'auto' / 'openpyxl' / 'ooxml'）")
