"""按需求规范解析 A1~A7 表头、数据类型、默认值与有效数据行，并执行内置基础校验。"""

from __future__ import annotations

import math
import re
import struct
from typing import Any, Dict, List, Optional, Tuple

from .models import (
    CellData,
    ColumnDef,
    ParsedRow,
    RawSheet,
    SheetData,
    TYPE_PREFIX_MAP,
    VALID_TYPES,
    ValidationIssue,
    col_index_to_letter,
)

# 合法的列英文名 / 协议名 / 工作表名：ASCII 字母开头，后接 ASCII 字母、数字或下划线
_ASCII_IDENT_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*$")

# 各目标语言常见保留关键字（若列英文名单独暴露或用于协议类名，提前规避）
_RESERVED_WORDS = {
    "class", "struct", "enum", "int", "float", "double", "string", "bool", "void",
    "return", "if", "else", "for", "while", "do", "switch", "case", "break",
    "continue", "default", "new", "delete", "null", "true", "false", "function",
    "local", "end", "then", "nil", "and", "or", "not", "var", "const", "let",
    "export", "import", "namespace", "public", "private", "protected", "static",
    "extends", "func", "pass", "self", "this", "super", "typeof", "in", "of",
    "is", "interface", "internal", "inline", "implements", "instanceof", "final",
    "finally", "fixed", "foreach", "friend", "from", "short", "signed", "sizeof",
    "signal", "static_cast", "synchronized", "set", "sealed", "stackalloc",
}

_INT32_MIN = -2_147_483_648
_INT32_MAX = 2_147_483_647

# 常见 Excel 错误值字面量
_EXCEL_ERROR_LITERALS = {
    "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#CALC!", "#SPILL!",
}


def _is_empty(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def _as_trimmed_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _is_ascii(text: str) -> bool:
    try:
        text.encode("ascii")
        return True
    except UnicodeEncodeError:
        return False


def _normalize_string_value(value: Any) -> str:
    """将任意单元格值标准化为字符串，并统一内部换行为 LF（确保跨平台一致）。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, ".15g")
    text = str(value)
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _coerce_value(
    raw_value: Any,
    data_type: str,
    cell_ref: str,
    context_label: str,
) -> Tuple[Any, Optional[ValidationIssue]]:
    """按列声明的数据类型转换并校验值。"""
    if isinstance(raw_value, str) and raw_value.strip().upper() in _EXCEL_ERROR_LITERALS:
        return None, ValidationIssue(
            cell=cell_ref,
            message=f"{context_label}包含 Excel 公式错误值 {raw_value!r}",
            hint="请在 Excel 中修复该单元格的公式错误后再导出。",
        )

    if data_type == "STRING":
        return _normalize_string_value(raw_value), None

    if data_type == "INT":
        if isinstance(raw_value, bool):
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label}期望 INT 整数，但读取到布尔值 {raw_value!r}",
                hint="请填入纯整数（如 0、100、-5），不要填 TRUE/FALSE。",
            )
        ival: Optional[int] = None
        if isinstance(raw_value, int):
            ival = raw_value
        elif isinstance(raw_value, float):
            if math.isnan(raw_value) or math.isinf(raw_value):
                return None, ValidationIssue(
                    cell=cell_ref,
                    message=f"{context_label}包含非法数值 {raw_value!r}",
                )
            if raw_value.is_integer():
                ival = int(raw_value)
            else:
                return None, ValidationIssue(
                    cell=cell_ref,
                    message=f"{context_label}期望 INT 整数，但读取到小数 {raw_value}",
                    hint="请改为整数，或将该列类型改为 FLOAT。",
                )
        else:
            text = str(raw_value).strip()
            if re.fullmatch(r"[+-]?\d+", text):
                ival = int(text)
            else:
                # 允许如 "10.0" 形式的纯整值字符串
                try:
                    fval = float(text)
                    if not math.isnan(fval) and not math.isinf(fval) and fval.is_integer():
                        ival = int(fval)
                except ValueError:
                    pass

        if ival is None:
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label}期望 INT 整数，但读取到无法解析的值 {raw_value!r}",
                hint="请检查是否误输入了空格、单位或非数字字符。",
            )
        if not (_INT32_MIN <= ival <= _INT32_MAX):
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label} 整数值 {ival} 超出 32 位有符号整数范围 [{_INT32_MIN}, {_INT32_MAX}]",
                hint="C++(int32_t) 与 C#(int) 协议使用 32 位整数，请缩小数值或改用 STRING 存储超长编号。",
            )
        return ival, None

    if data_type == "FLOAT":
        if isinstance(raw_value, bool):
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label}期望 FLOAT 浮点数，但读取到布尔值 {raw_value!r}",
            )
        fval_parsed: Optional[float] = None
        if isinstance(raw_value, (int, float)):
            fval_parsed = float(raw_value)
        else:
            text = str(raw_value).strip()
            try:
                fval_parsed = float(text)
            except ValueError:
                fval_parsed = None

        if fval_parsed is None:
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label}期望 FLOAT 浮点数，但读取到无法解析的值 {raw_value!r}",
                hint="请填入合法数字（如 1.5、0、-3.14）。",
            )
        if math.isnan(fval_parsed) or math.isinf(fval_parsed):
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label}包含非法浮点数 {raw_value!r}",
            )
        try:
            f32 = struct.unpack("<f", struct.pack("<f", fval_parsed))[0]
            if math.isinf(f32):
                raise OverflowError("float32 overflow")
        except OverflowError:
            return None, ValidationIssue(
                cell=cell_ref,
                message=f"{context_label} 浮点数值 {raw_value!r} 超出 32 位单精度浮点数范围（约 ±3.4e38）",
                hint="C# 协议使用 float (Single)，请将数值控制在单精度浮点范围内。",
            )
        return fval_parsed, None

    return None, ValidationIssue(
        cell=cell_ref,
        message=f"未知的数据类型 {data_type!r}",
    )


def format_float_canonical(value: float) -> str:
    """将浮点数格式化为跨平台字节级一致的字符串表示。"""
    if value == 0.0:
        return "0"
    # 使用 12 位有效数字去除二进制浮点的微小精度噪声（如 1.7500000000000002 -> 1.75）
    text = f"{value:.12g}"
    if text == "-0":
        return "0"
    return text


def parse_and_validate_sheet(
    raw_sheet: RawSheet,
    source_path: str,
    *,
    allow_empty_number_as_zero: bool = False,
    require_protocol_formula: bool = True,
) -> Tuple[Optional[SheetData], List[ValidationIssue]]:
    """解析单张工作表并执行所有内置基础校验。

    返回:
        (SheetData 或 None, 错误列表)。若错误列表非空，调用方必须跳过该表导出。
    """
    issues: List[ValidationIssue] = []

    # 0. 工作表名本身必须为合法 ASCII 标识符，确保跨平台文件名与多语言类名安全
    if not _is_ascii(raw_sheet.sheet_name) or not _ASCII_IDENT_RE.match(raw_sheet.sheet_name):
        issues.append(
            ValidationIssue(
                message=f"工作表名 {raw_sheet.sheet_name!r} 不符合纯 ASCII 标识符规范",
                hint="工作表名会用于生成 CSV 文件名及各语言协议类名，请仅使用英文字母、数字和下划线，且以字母开头（如 HeroConfig）。",
            )
        )

    # 1. 校验 A1~A6 固定表头锚点
    a1 = _as_trimmed_str(raw_sheet.get(1, 1).value)
    if a1 != "Config":
        issues.append(
            ValidationIssue(
                cell="A1",
                message=f"A1 单元格内容必须为 'Config'，当前为 {a1!r}",
                hint="请确认该工作表符合配表模板规范，将 A1 填写为 Config。",
            )
        )

    a2 = _as_trimmed_str(raw_sheet.get(2, 1).value)
    if a2 != "*":
        issues.append(
            ValidationIssue(
                cell="A2",
                message=f"A2 单元格内容必须为 '*'，当前为 {a2!r}",
                hint="第 2 行为数据类型行，A2 必须填写半角星号 *。",
            )
        )

    a3 = _as_trimmed_str(raw_sheet.get(3, 1).value)
    if a3 != "":
        issues.append(
            ValidationIssue(
                cell="A3",
                message=f"A3 单元格必须为空，当前为 {a3!r}",
                hint="第 3 行为列英文名行，请保持 A3 为空白。",
            )
        )

    a4 = _as_trimmed_str(raw_sheet.get(4, 1).value)
    if a4 != "*":
        issues.append(
            ValidationIssue(
                cell="A4",
                message=f"A4 单元格内容必须为 '*'，当前为 {a4!r}",
                hint="第 4 行为协议名行，A4 必须填写半角星号 *。",
            )
        )

    a5 = _as_trimmed_str(raw_sheet.get(5, 1).value)
    if a5 != "":
        issues.append(
            ValidationIssue(
                cell="A5",
                message=f"A5 单元格必须为空，当前为 {a5!r}",
                hint="第 5 行为中文名及注释行，请保持 A5 为空白。",
            )
        )

    a6 = _as_trimmed_str(raw_sheet.get(6, 1).value)
    if a6 != "默认值":
        issues.append(
            ValidationIssue(
                cell="A6",
                message=f"A6 单元格内容必须为 '默认值'，当前为 {a6!r}",
                hint="第 6 行为默认值行，请将 A6 填写为 默认值。",
            )
        )

    # 2. 解析第 1 行导出列标记及第 2~6 行列定义
    columns: List[ColumnDef] = []
    seen_english: Dict[str, str] = {}          # english_name -> 首次出现列字母
    seen_english_lower: Dict[str, str] = {}    # english_name.lower() -> 首次出现列字母
    seen_protocol: Dict[str, str] = {}         # protocol_name -> 首次出现列字母

    for col_idx in range(2, raw_sheet.max_col + 1):
        col_letter = col_index_to_letter(col_idx)
        flag = _as_trimmed_str(raw_sheet.get(1, col_idx).value)
        if flag == "":
            # 该列不导出，跳过
            continue
        if flag != "*":
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}1",
                    message=f"列导出标记只能为 '*' 或空白，当前为 {flag!r}",
                    hint="需要导出该列请填半角星号 *，不需要导出请清空该单元格。",
                )
            )
            continue

        # 第 2 行：数据类型
        data_type = _as_trimmed_str(raw_sheet.get(2, col_idx).value)
        if data_type not in VALID_TYPES:
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}2",
                    message=f"导出列的数据类型不合法：{data_type!r}（仅支持 {', '.join(VALID_TYPES)}）",
                    hint="请将该单元格改为大写的 INT、FLOAT 或 STRING。",
                )
            )
            continue

        # 第 3 行：列英文名
        eng_cell = raw_sheet.get(3, col_idx)
        english_name = _as_trimmed_str(eng_cell.value)
        col_valid = True

        if not english_name:
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}3",
                    message="导出列的英文名不能为空",
                    hint="请填写纯英文标识符（如 Age、Height、Name）。",
                )
            )
            col_valid = False
        elif not _is_ascii(english_name):
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}3",
                    message=f"列英文名 {english_name!r} 包含非 ASCII 字符",
                    hint="列命名仅允许使用英文字母、数字和下划线，不能包含中文或全角符号。",
                )
            )
            col_valid = False
        elif not _ASCII_IDENT_RE.match(english_name):
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}3",
                    message=f"列英文名 {english_name!r} 不是合法的编程语言标识符",
                    hint="必须以英文字母开头，仅包含英文字母、数字和下划线（不能含空格或连字符）。",
                )
            )
            col_valid = False
        else:
            if english_name in seen_english:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}3",
                        message=f"存在同名列 {english_name!r}（与 {seen_english[english_name]} 列重复）",
                        hint="同一工作表中不允许出现同名的导出列，请修改其中一列的英文名。",
                    )
                )
                col_valid = False
            elif english_name.lower() in seen_english_lower:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}3",
                        message=f"列英文名 {english_name!r} 与 {seen_english_lower[english_name.lower()]} 列仅大小写不同，易引发跨语言冲突",
                        hint="请使用语义上明确区分的不同列名。",
                    )
                )
                col_valid = False
            else:
                seen_english[english_name] = col_letter
                seen_english_lower[english_name.lower()] = col_letter

        # 第 4 行：协议名（必须由公式生成且等于 单字母类型 + 英文名）
        proto_cell: CellData = raw_sheet.get(4, col_idx)
        expected_protocol = f"{TYPE_PREFIX_MAP[data_type]}{english_name}" if english_name else ""

        if require_protocol_formula and not proto_cell.has_formula:
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}4",
                    message=f"协议名单元格未使用公式生成（当前静态值为 {proto_cell.value!r}）",
                    hint=(
                        f"请不要手动输入协议名，使用公式自动生成，例如："
                        f'=IF({col_letter}2="INT","i",IF({col_letter}2="FLOAT","f",IF({col_letter}2="STRING","s","")))&{col_letter}3'
                    ),
                )
            )
            col_valid = False

        if proto_cell.is_error:
            issues.append(
                ValidationIssue(
                    cell=f"{col_letter}4",
                    message=f"协议名公式计算出错：{proto_cell.value!r}",
                    hint="请检查第 4 行公式引用的行列地址是否正确。",
                )
            )
            col_valid = False

        proto_value = _as_trimmed_str(proto_cell.value)
        # 兼容外部工具生成 .xlsm 时未写入公式缓存值 <v> 的情况（支持 $ 绝对引用与共享公式从属格）
        if proto_value == "" and proto_cell.has_formula and col_valid:
            formula_upper = (proto_cell.formula or "").upper()
            ref_r2 = re.search(rf"(?<![A-Z0-9_])\$?{re.escape(col_letter)}\$?2(?!\d)", formula_upper)
            ref_r3 = re.search(rf"(?<![A-Z0-9_])\$?{re.escape(col_letter)}\$?3(?!\d)", formula_upper)
            is_shared_slave = formula_upper.startswith("<SHARED:")
            if (ref_r2 and ref_r3) or is_shared_slave:
                proto_value = expected_protocol
            else:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}4",
                        message="协议名公式缓存值为空且公式未引用本列第 2/3 行",
                        hint="请在 Excel 中打开并保存一次表格，或检查第 4 行公式引用。",
                    )
                )
                col_valid = False

        if col_valid:
            if not _is_ascii(proto_value) or not _ASCII_IDENT_RE.match(proto_value):
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}4",
                        message=f"协议名 {proto_value!r} 不是合法的 ASCII 标识符",
                    )
                )
                col_valid = False
            elif proto_value != expected_protocol:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}4",
                        message=f"协议名 {proto_value!r} 与预期值 {expected_protocol!r} 不一致",
                        hint=f"第 4 行公式结果应为单字母类型前缀({TYPE_PREFIX_MAP[data_type]}) + 英文名({english_name})，请检查公式是否拖错了列。",
                    )
                )
                col_valid = False
            elif proto_value in seen_protocol:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}4",
                        message=f"协议名 {proto_value!r} 与 {seen_protocol[proto_value]} 列重复",
                    )
                )
                col_valid = False
            elif proto_value.lower() in _RESERVED_WORDS:
                issues.append(
                    ValidationIssue(
                        cell=f"{col_letter}4",
                        message=f"协议名 {proto_value!r} 与编程语言保留关键字冲突",
                        hint="请调整第 3 行的英文列名以避免生成保留字。",
                    )
                )
                col_valid = False
            else:
                seen_protocol[proto_value] = col_letter

        # 第 5 行：中文名及注释
        comment_raw = raw_sheet.get(5, col_idx).value
        comment = _normalize_string_value(comment_raw).strip()

        # 第 6 行：默认值
        default_cell = raw_sheet.get(6, col_idx)
        has_default = not _is_empty(default_cell.value)
        default_value: Any = None
        if has_default:
            coerced_default, err = _coerce_value(
                default_cell.value,
                data_type,
                f"{col_letter}6",
                f"列 {english_name or col_letter} 的默认值",
            )
            if err is not None:
                issues.append(err)
                col_valid = False
            else:
                default_value = coerced_default

        if col_valid:
            columns.append(
                ColumnDef(
                    col_index=col_idx,
                    col_letter=col_letter,
                    data_type=data_type,
                    english_name=english_name,
                    protocol_name=proto_value,
                    comment=comment,
                    default_raw=default_cell.value,
                    default_value=default_value,
                    has_default=has_default,
                )
            )

    if not columns and not issues:
        issues.append(
            ValidationIssue(
                cell="B1",
                message="该工作表没有任何标记为 '*' 的导出列",
                hint="请在第 1 行（B1 起）为需要导出的列填写半角星号 *。",
            )
        )

    # 若表头已经出错，继续向下解析数据会产生大量噪音错误，直接返回表头错误
    if issues:
        return None, issues

    # 3. 解析第 7 行及以后的数据行
    parsed_rows: List[ParsedRow] = []
    for row_idx in range(7, raw_sheet.max_row + 1):
        row_flag = _as_trimmed_str(raw_sheet.get(row_idx, 1).value)
        if row_flag == "":
            continue
        if row_flag != "*":
            issues.append(
                ValidationIssue(
                    cell=f"A{row_idx}",
                    row=row_idx,
                    message=f"行导出标记只能为 '*' 或空白，当前为 {row_flag!r}",
                    hint="需要导出该行请填半角星号 *，注释行或废弃行请清空 A 列。",
                )
            )
            continue

        row_values: List[Any] = []
        by_name: Dict[str, Any] = {}
        by_english: Dict[str, Any] = {}

        for col_def in columns:
            cell = raw_sheet.get(row_idx, col_def.col_index)
            cell_ref = f"{col_def.col_letter}{row_idx}"

            if cell.is_error:
                issues.append(
                    ValidationIssue(
                        cell=cell_ref,
                        row=row_idx,
                        col=col_def.protocol_name,
                        message=f"单元格包含 Excel 公式错误值 {cell.value!r}",
                        hint="请在 Excel 中修复该公式后再导出。",
                    )
                )
                continue

            if _is_empty(cell.value):
                if col_def.has_default:
                    final_val = col_def.default_value
                elif col_def.data_type == "STRING":
                    final_val = ""
                elif allow_empty_number_as_zero:
                    final_val = 0 if col_def.data_type == "INT" else 0.0
                else:
                    issues.append(
                        ValidationIssue(
                            cell=cell_ref,
                            row=row_idx,
                            col=col_def.protocol_name,
                            message=f"数值列 {col_def.protocol_name} ({col_def.data_type}) 为空且第 6 行未配置默认值",
                            hint=f"请填写数值，或在 {col_def.col_letter}6 单元格中配置该列的默认值。",
                        )
                    )
                    continue
            else:
                final_val, err = _coerce_value(
                    cell.value,
                    col_def.data_type,
                    cell_ref,
                    f"字段 {col_def.protocol_name}",
                )
                if err is not None:
                    err.row = row_idx
                    err.col = col_def.protocol_name
                    issues.append(err)
                    continue

            row_values.append(final_val)
            by_name[col_def.protocol_name] = final_val
            by_english[col_def.english_name] = final_val

        if len(row_values) == len(columns):
            parsed_rows.append(
                ParsedRow(
                    excel_row=row_idx,
                    values=row_values,
                    by_name=by_name,
                    by_english=by_english,
                )
            )

    if issues:
        return None, issues

    return (
        SheetData(
            workbook_name=raw_sheet.workbook_name,
            sheet_name=raw_sheet.sheet_name,
            source_path=source_path,
            columns=columns,
            rows=parsed_rows,
        ),
        [],
    )
