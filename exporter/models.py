"""导表工具内部核心数据结构与异常定义。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional


VALID_TYPES = ("INT", "FLOAT", "STRING")

TYPE_PREFIX_MAP: Dict[str, str] = {
    "INT": "i",
    "FLOAT": "f",
    "STRING": "s",
}


@dataclass
class CellData:
    """单个单元格的完整读取信息（同时包含展示值与原始公式）。"""

    value: Any = None
    formula: Optional[str] = None
    has_formula: bool = False
    is_error: bool = False


@dataclass
class RawSheet:
    """原始工作表的二维网格表示（1-based 行列坐标语义由上层使用）。"""

    workbook_name: str
    sheet_name: str
    max_row: int
    max_col: int
    # cells[(row_idx, col_idx)] = CellData, 1-based
    cells: Dict[tuple[int, int], CellData] = field(default_factory=dict)

    def get(self, row: int, col: int) -> CellData:
        return self.cells.get((row, col), CellData())


@dataclass
class ColumnDef:
    """通过表头解析后的单列定义。"""

    col_index: int          # 1-based Excel 列号
    col_letter: str         # Excel 列字母（如 B, C, AA）
    data_type: str          # INT | FLOAT | STRING
    english_name: str       # 第 3 行：列英文名
    protocol_name: str      # 第 4 行：协议名（如 iAge, fHeight, sName）
    comment: str            # 第 5 行：中文名及注释
    default_raw: Any        # 第 6 行：原始默认值
    default_value: Any      # 归一化后的默认值（无默认值时为 None）
    has_default: bool       # 第 6 行是否为非空默认值


@dataclass
class ParsedRow:
    """通过表体解析后的单行数据。"""

    excel_row: int                # 1-based 原始 Excel 行号（用于精准报错）
    values: List[Any]             # 与 columns 一一对应的归一化值
    by_name: Dict[str, Any]       # protocol_name -> 归一化值（方便扩展校验器读取）
    by_english: Dict[str, Any]    # english_name -> 归一化值


@dataclass
class SheetData:
    """校验通过前的结构化工作表对象。"""

    workbook_name: str
    sheet_name: str
    source_path: str
    columns: List[ColumnDef]
    rows: List[ParsedRow]


@dataclass
class ValidationIssue:
    """单条校验错误信息，支持精确定位到单元格。"""

    message: str
    cell: Optional[str] = None      # 如 "C4"、"A1"、"B12"
    row: Optional[int] = None       # 1-based Excel 行号
    col: Optional[str] = None       # 列名或列字母
    hint: Optional[str] = None      # 给设计师看的修复建议
    source: str = "builtin"         # builtin | custom

    def format_line(self) -> str:
        loc_parts: List[str] = []
        if self.cell:
            loc_parts.append(f"单元格 {self.cell}")
        else:
            if self.row is not None:
                loc_parts.append(f"第 {self.row} 行")
            if self.col:
                loc_parts.append(f"列 {self.col}")
        loc = f"[{' / '.join(loc_parts)}] " if loc_parts else ""
        tag = "[自定义校验] " if self.source != "builtin" else ""
        text = f"{tag}{loc}{self.message}"
        if self.hint:
            text += f"\n      建议: {self.hint}"
        return text


@dataclass
class SheetExportResult:
    """单张工作表的导出执行结果。"""

    workbook_name: str
    sheet_name: str
    status: str  # "exported" | "skipped_cached" | "failed"
    row_count: int = 0
    col_count: int = 0
    elapsed_ms: float = 0.0
    errors: List[ValidationIssue] = field(default_factory=list)
    written_files: List[str] = field(default_factory=list)


def col_index_to_letter(col_idx: int) -> str:
    """将 1-based 列号转换为 Excel 列字母（1 -> A, 27 -> AA）。"""
    if col_idx < 1:
        raise ValueError(f"列号必须 >= 1，当前为 {col_idx}")
    letters: List[str] = []
    n = col_idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def col_letter_to_index(col_letter: str) -> int:
    """将 Excel 列字母转换为 1-based 列号（A -> 1, AA -> 27）。"""
    result = 0
    for ch in col_letter.upper():
        if not ("A" <= ch <= "Z"):
            raise ValueError(f"非法列字母: {col_letter!r}")
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result
