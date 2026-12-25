"""扩展业务校验规则模块（validators.py）。

在此编写针对特定工作表的业务级校验逻辑，并在 `configs.py` 的
`GLOBAL_VALIDATORS` 或 `SHEET_VALIDATORS` 中配置启用。

编写规范：
    def validate_xxx(sheet: SheetData) -> list[ValidationIssue | str]:
        issues = []
        for row in sheet.rows:
            # 可通过 row.by_name["iId"]（协议名）或 row.by_english["Id"]（英文名）读取值
            # row.excel_row 为该行在 Excel 中的真实行号（1-based），便于精确定位报错
            ...
        return issues
"""

from __future__ import annotations

from typing import Dict, List

from exporter.models import SheetData, ValidationIssue


def validate_primary_id_unique(sheet: SheetData) -> List[ValidationIssue]:
    """全局校验：若工作表包含 `iId` 列，则要求所有导出行的 `iId` 为正整数且不重复。"""
    id_col = next((c for c in sheet.columns if c.protocol_name == "iId"), None)
    if id_col is None:
        return []

    issues: List[ValidationIssue] = []
    seen: Dict[int, int] = {}

    for row in sheet.rows:
        val = row.by_name["iId"]
        cell_ref = f"{id_col.col_letter}{row.excel_row}"
        if not isinstance(val, int) or val <= 0:
            issues.append(
                ValidationIssue(
                    cell=cell_ref,
                    row=row.excel_row,
                    col="iId",
                    message=f"主键 iId 必须为正整数，当前值为 {val!r}",
                    hint="请将 ID 改为大于 0 的整数。",
                )
            )
            continue
        if val in seen:
            issues.append(
                ValidationIssue(
                    cell=cell_ref,
                    row=row.excel_row,
                    col="iId",
                    message=f"主键 iId={val} 重复（首次出现于第 {seen[val]} 行）",
                    hint="请为该行分配唯一 ID。",
                )
            )
        else:
            seen[val] = row.excel_row

    return issues


def validate_hero_config(sheet: SheetData) -> List[ValidationIssue]:
    """HeroConfig 专属校验：验证角色名称非空、年龄与身高在合理区间、基础攻防合法。"""
    issues: List[ValidationIssue] = []
    col_map = {c.protocol_name: c for c in sheet.columns}

    for row in sheet.rows:
        data = row.by_name

        # 1. 名称不能为空
        if "sName" in data and not str(data["sName"]).strip():
            col = col_map["sName"]
            issues.append(
                ValidationIssue(
                    cell=f"{col.col_letter}{row.excel_row}",
                    row=row.excel_row,
                    col="sName",
                    message="角色名称 sName 不能为空",
                    hint="请填写角色名称。",
                )
            )

        # 2. 年龄范围 [1, 999]
        if "iAge" in data:
            age = data["iAge"]
            if not (1 <= age <= 999):
                col = col_map["iAge"]
                issues.append(
                    ValidationIssue(
                        cell=f"{col.col_letter}{row.excel_row}",
                        row=row.excel_row,
                        col="iAge",
                        message=f"角色年龄 iAge={age} 超出合理范围 [1, 999]",
                    )
                )

        # 3. 身高范围 [0.5, 5.0]
        if "fHeight" in data:
            height = data["fHeight"]
            if not (0.5 <= height <= 5.0):
                col = col_map["fHeight"]
                issues.append(
                    ValidationIssue(
                        cell=f"{col.col_letter}{row.excel_row}",
                        row=row.excel_row,
                        col="fHeight",
                        message=f"角色身高 fHeight={height} 超出合理范围 [0.5, 5.0]（单位：米）",
                    )
                )

        # 4. 跨列关系：最低攻击力 <= 最高攻击力
        if "iMinAttack" in data and "iMaxAttack" in data:
            if data["iMinAttack"] > data["iMaxAttack"]:
                col = col_map["iMaxAttack"]
                issues.append(
                    ValidationIssue(
                        cell=f"{col.col_letter}{row.excel_row}",
                        row=row.excel_row,
                        col="iMaxAttack",
                        message=(
                            f"最小攻击力 iMinAttack({data['iMinAttack']}) "
                            f"不能大于最大攻击力 iMaxAttack({data['iMaxAttack']})"
                        ),
                        hint="请调大 iMaxAttack 或调小 iMinAttack。",
                    )
                )

    return issues


def validate_item_config(sheet: SheetData) -> List[ValidationIssue]:
    """ItemConfig 专属校验：验证品质等级在 1~5 之间，叠加上限 >= 1，售价 >= 0。"""
    issues: List[ValidationIssue] = []
    col_map = {c.protocol_name: c for c in sheet.columns}

    for row in sheet.rows:
        data = row.by_name
        if "iRarity" in data and not (1 <= data["iRarity"] <= 5):
            col = col_map["iRarity"]
            issues.append(
                ValidationIssue(
                    cell=f"{col.col_letter}{row.excel_row}",
                    row=row.excel_row,
                    col="iRarity",
                    message=f"道具品质 iRarity={data['iRarity']} 非法（允许范围 1~5）",
                )
            )
        if "iMaxStack" in data and data["iMaxStack"] < 1:
            col = col_map["iMaxStack"]
            issues.append(
                ValidationIssue(
                    cell=f"{col.col_letter}{row.excel_row}",
                    row=row.excel_row,
                    col="iMaxStack",
                    message=f"堆叠上限 iMaxStack={data['iMaxStack']} 必须 >= 1",
                )
            )
        if "fWeight" in data and data["fWeight"] < 0:
            col = col_map["fWeight"]
            issues.append(
                ValidationIssue(
                    cell=f"{col.col_letter}{row.excel_row}",
                    row=row.excel_row,
                    col="fWeight",
                    message=f"道具重量 fWeight={data['fWeight']} 不能为负数",
                )
            )

    return issues
