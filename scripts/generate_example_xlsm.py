#!/usr/bin/env python3
"""可复现生成标准示例配表 `DataTables/Example.xlsm` 的构建脚本。

生成的 `.xlsm` 严格遵循 OOXML 宏启用工作簿规范（ContentType 为
`application/vnd.ms-excel.sheet.macroEnabled.main+xml`），包含：
- 美观的表头着色与列宽，便于策划直接作为模板复用；
- 第 4 行真实 Excel 公式 `=IF(B2="INT","i",IF(B2="FLOAT","f",IF(B2="STRING","s","")))&B3`
  并写入精确 `<v>` 缓存值，确保 Microsoft Excel / WPS / LibreOffice / openpyxl / 内置引擎
  全部开箱即用；
- 演示：不导出列、注释行、空行、默认值自动回填、含逗号与双引号的 STRING 字段、未配置导出的内部工作表。
"""

from __future__ import annotations

import os
import sys
import zipfile
from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
from xml.sax.saxutils import escape

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from exporter.models import col_index_to_letter  # noqa: E402


@dataclass
class CellSpec:
    value: Any = None
    formula: Optional[str] = None
    style: int = 0


def build_xlsm(output_path: str, sheets: List[Tuple[str, List[List[CellSpec]]]]) -> None:
    """用纯标准库写入合法、兼容 Excel / WPS / LibreOffice / openpyxl 的 `.xlsm` 文件。"""
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    # 1. [Content_Types].xml — 使用 macroEnabled.main+xml 匹配 .xlsm 扩展名
    sheet_overrides = "\n".join(
        f'  <Override PartName="/xl/worksheets/sheet{i}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    content_types_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
{sheet_overrides}
</Types>
"""

    # 2. _rels/.rels
    root_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

    # 3. xl/workbook.xml & xl/_rels/workbook.xml.rels
    wb_sheet_nodes = "\n".join(
        f'    <sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, (name, _) in enumerate(sheets, start=1)
    )
    workbook_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
{wb_sheet_nodes}
  </sheets>
</workbook>
"""

    wb_rels_nodes = [
        f'  <Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    ]
    wb_rels_nodes.append(
        f'  <Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    )
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        + "\n".join(wb_rels_nodes)
        + "\n</Relationships>\n"
    )

    # 4. xl/styles.xml — 轻量清爽表头配色（0: 默认, 1: 表头蓝底加粗, 2: 公式浅绿底, 3: 默认值浅黄底, 4: 备注灰字）
    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><i/><sz val="11"/><color rgb="FF6B7280"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF3F4F6"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="2" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>
"""

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))

        for idx, (_, rows) in enumerate(sheets, start=1):
            sheet_xml = _render_sheet_xml(rows)
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml.encode("utf-8"))


def _render_sheet_xml(rows: List[List[CellSpec]]) -> str:
    row_chunks: List[str] = []
    for r_idx, row in enumerate(rows, start=1):
        cell_chunks: List[str] = []
        for c_idx, cell in enumerate(row, start=1):
            if cell.value is None and cell.formula is None and cell.style == 0:
                continue
            ref = f"{col_index_to_letter(c_idx)}{r_idx}"
            s_attr = f' s="{cell.style}"' if cell.style else ""

            if cell.formula is not None:
                f_xml = f"<f>{escape(cell.formula)}</f>"
                if cell.value is not None:
                    v_str = escape(str(cell.value))
                    cell_chunks.append(f'<c r="{ref}"{s_attr} t="str">{f_xml}<v>{v_str}</v></c>')
                else:
                    cell_chunks.append(f'<c r="{ref}"{s_attr} t="str">{f_xml}</c>')
            elif cell.value is None:
                cell_chunks.append(f'<c r="{ref}"{s_attr}/>')
            elif isinstance(cell.value, bool):
                b_val = "1" if cell.value else "0"
                cell_chunks.append(f'<c r="{ref}"{s_attr} t="b"><v>{b_val}</v></c>')
            elif isinstance(cell.value, (int, float)):
                cell_chunks.append(f'<c r="{ref}"{s_attr}><v>{cell.value}</v></c>')
            else:
                text = escape(str(cell.value))
                space_attr = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ") or "\n" in text) else ""
                cell_chunks.append(
                    f'<c r="{ref}"{s_attr} t="inlineStr"><is><t{space_attr}>{text}</t></is></c>'
                )

        if cell_chunks:
            row_chunks.append(f'    <row r="{r_idx}">{"".join(cell_chunks)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n'
        "  <sheetViews>\n"
        '    <sheetView workbookViewId="0">\n'
        '      <pane ySplit="6" topLeftCell="A7" activePane="bottomLeft" state="frozen"/>\n'
        "    </sheetView>\n"
        "  </sheetViews>\n"
        '  <sheetFormatPr defaultRowHeight="20"/>\n'
        "  <cols>\n"
        '    <col min="1" max="1" width="12" customWidth="1"/>\n'
        '    <col min="2" max="12" width="18" customWidth="1"/>\n'
        "  </cols>\n"
        "  <sheetData>\n"
        + "\n".join(row_chunks)
        + "\n  </sheetData>\n"
        "</worksheet>\n"
    )


def _proto_formula(col_idx: int) -> str:
    col = col_index_to_letter(col_idx)
    return f'IF({col}2="INT","i",IF({col}2="FLOAT","f",IF({col}2="STRING","s","")))&{col}3'


def _make_config_sheet(
    col_defs: List[Tuple[str, str, str, str, Any]],
    data_rows: List[Tuple[str, List[Any]]],
) -> List[List[CellSpec]]:
    """按 A1~A7 规范快速组装一张标准配表工作表。

    col_defs 每项: (export_flag, data_type, english_name, comment, default_val)
    data_rows 每项: (row_flag, [col1_val, col2_val, ...])
    """
    prefix = {"INT": "i", "FLOAT": "f", "STRING": "s"}
    r1 = [CellSpec("Config", style=1)]
    r2 = [CellSpec("*", style=1)]
    r3 = [CellSpec(None, style=1)]
    r4 = [CellSpec("*", style=2)]
    r5 = [CellSpec(None, style=1)]
    r6 = [CellSpec("默认值", style=3)]

    for idx, (flag, dtype, eng, cmt, default_val) in enumerate(col_defs, start=2):
        st = 1 if flag == "*" else 4
        r1.append(CellSpec(flag or None, style=st))
        r2.append(CellSpec(dtype or None, style=st))
        r3.append(CellSpec(eng or None, style=st))
        if dtype in prefix and eng:
            r4.append(CellSpec(f"{prefix[dtype]}{eng}", formula=_proto_formula(idx), style=2 if flag == "*" else 4))
        else:
            r4.append(CellSpec(None, formula=_proto_formula(idx), style=4))
        r5.append(CellSpec(cmt or None, style=st))
        r6.append(CellSpec(default_val, style=3 if flag == "*" else 4))

    rows: List[List[CellSpec]] = [r1, r2, r3, r4, r5, r6]
    for row_flag, vals in data_rows:
        st = 0 if row_flag == "*" else 4
        row_cells = [CellSpec(row_flag or None, style=st)]
        for v in vals:
            row_cells.append(CellSpec(v, style=st))
        rows.append(row_cells)
    return rows


def generate_default_example(output_path: Optional[str] = None) -> str:
    target = output_path or os.path.join(PROJECT_ROOT, "DataTables", "Example.xlsm")

    # 工作表 1: HeroConfig（演示全类型、不导出列、默认值回填、废弃行、含逗号与引号字符串）
    hero_cols = [
        ("*", "INT", "Id", "角色唯一ID", None),
        ("*", "STRING", "Name", "角色名称", None),
        ("*", "INT", "Age", "年龄（默认18）", 18),
        ("*", "FLOAT", "Height", "身高/米（默认1.75）", 1.75),
        ("*", "INT", "MinAttack", "最小攻击力", 10),
        ("*", "INT", "MaxAttack", "最大攻击力", 20),
        ("*", "STRING", "Bio", "角色简介（含默认值）", "暂无简介"),
        ("", "STRING", "InternalMemo", "策划内部备注（第1行未标*，不会导出）", ""),
    ]
    hero_rows = [
        ("*", [1001, "亚瑟", 28, 1.82, 45, 68, '王国骑士，座右铭："荣耀即生命"', "主力坦克测试数据"]),
        ("*", [1002, "莉莉丝", None, None, 60, 95, "元素法师, 擅长冰火双系", "演示年龄与身高走默认值"]),
        ("", [9999, "废弃测试角色", 99, 2.0, 1, 2, "这一行A列为空，导出时自动跳过", "策划废弃行"]),
        ("", [None, None, None, None, None, None, None, None]),  # 纯空行自动跳过
        ("*", [1003, "铁匠格林", 42, 1.78, None, None, None, "演示攻防与简介全部走默认值"]),
    ]
    hero_sheet = _make_config_sheet(hero_cols, hero_rows)

    # 工作表 2: ItemConfig（演示多工作表导出 + 专属业务校验）
    item_cols = [
        ("*", "INT", "Id", "道具唯一ID", None),
        ("*", "STRING", "ItemName", "道具名称", None),
        ("*", "INT", "Rarity", "品质等级(1-5)", 1),
        ("*", "INT", "MaxStack", "最大堆叠数量", 99),
        ("*", "FLOAT", "Weight", "单个重量(kg)", 0.5),
        ("", "", "DesignerOnly", "纯策划草稿列（不导出）", None),
    ]
    item_rows = [
        ("*", [2001, "治疗药水", 1, 99, 0.25, "新手村商店可买"]),
        ("*", [2002, "龙息长剑", 5, 1, 3.8, "BOSS 掉落"]),
        ("*", [2003, "铁矿石", None, None, None, "全部使用默认值"]),
        ("", [2999, "未实装道具", 3, 10, 1.0, "下版本开放"]),
    ]
    item_sheet = _make_config_sheet(item_cols, item_rows)

    # 工作表 3: DesignNotes（未在 configs.py 配置，验证导出器不会误读无关工作表）
    notes_sheet = [
        [CellSpec("策划说明", style=1), CellSpec("本工作表未配置在 configs.py 中，导出时会自动忽略。", style=0)],
        [CellSpec("提示", style=1), CellSpec("请勿手动修改配置表第 4 行协议名，保持公式自动生成。", style=0)],
    ]

    build_xlsm(
        target,
        [
            ("HeroConfig", hero_sheet),
            ("ItemConfig", item_sheet),
            ("DesignNotes", notes_sheet),
        ],
    )
    return target


if __name__ == "__main__":
    out = generate_default_example()
    print(f"已成功生成示例配表: {out}")
