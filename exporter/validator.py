"""扩展校验器加载与执行模块。

允许在独立的 `.py` 文件（默认 `validators.py`）中为指定工作表编写业务级校验逻辑，
并在 `configs.py` 中配置绑定关系，避免导出核心脚本过度臃肿。

扩展校验函数约定：
    def my_validator(sheet: SheetData) -> list[str | ValidationIssue] | None:
        ...

支持以下返回值风格，降低编写门槛：
- 返回 None 或空列表 `[]`：校验通过；
- 返回 `list[str]`：每条字符串自动包装为 ValidationIssue；
- 返回 `list[ValidationIssue]`：保留单元格定位与修复建议；
- 抛出 `AssertionError` / `ValueError` 等异常：自动捕获并转化为可读的校验失败项，
  绝不会导致整个导出脚本崩溃中断后续表格的导出。
"""

from __future__ import annotations

import importlib
import importlib.util
import os
import sys
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple, Union

from .models import SheetData, ValidationIssue

ValidatorFunc = Callable[[SheetData], Any]
ValidatorEntry = Union[str, ValidatorFunc]


def _load_module_from_name_or_path(module_spec: str, base_dir: str) -> Any:
    """按模块名或相对路径加载自定义校验模块。"""
    if module_spec.endswith(".py") or os.sep in module_spec or "/" in module_spec:
        abs_path = module_spec if os.path.isabs(module_spec) else os.path.join(base_dir, module_spec)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"找不到扩展校验脚本文件: {abs_path}")
        mod_name = os.path.splitext(os.path.basename(abs_path))[0]
        spec = importlib.util.spec_from_file_location(f"_custom_validators_{mod_name}", abs_path)
        if spec is None or spec.loader is None:
            raise ImportError(f"无法加载扩展校验脚本: {abs_path}")
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module

    if base_dir not in sys.path:
        sys.path.insert(0, base_dir)
    if module_spec in sys.modules:
        return importlib.reload(sys.modules[module_spec])
    return importlib.import_module(module_spec)


def resolve_sheet_validators(
    workbook_name: str,
    sheet_name: str,
    *,
    validator_module_name: str,
    sheet_validators_config: Dict[Any, Sequence[ValidatorEntry]],
    global_validators_config: Sequence[ValidatorEntry],
    base_dir: str,
    module_cache: Optional[Dict[str, Any]] = None,
) -> Tuple[List[ValidatorFunc], List[ValidationIssue]]:
    """根据 configs.py 的配置解析出当前工作表要执行的扩展校验函数列表。

    `sheet_validators_config` 的键支持两种写法：
    - `("WorkbookName", "SheetName")`：精确匹配指定工作簿中的指定工作表；
    - `"SheetName"`：按工作表名匹配。
    """
    entries: List[ValidatorEntry] = list(global_validators_config or [])

    if sheet_validators_config:
        if sheet_name in sheet_validators_config:
            entries.extend(sheet_validators_config[sheet_name])
        pair_key = (workbook_name, sheet_name)
        if pair_key in sheet_validators_config:
            entries.extend(sheet_validators_config[pair_key])

    if not entries:
        return [], []

    module = None
    issues: List[ValidationIssue] = []
    funcs: List[ValidatorFunc] = []

    needs_module = any(isinstance(e, str) for e in entries)
    if needs_module:
        cache_key = f"{os.path.normcase(os.path.abspath(base_dir))}::{validator_module_name}"
        if module_cache is not None and cache_key in module_cache:
            cached_val = module_cache[cache_key]
            if isinstance(cached_val, Exception):
                issues.append(
                    ValidationIssue(
                        message=f"加载扩展校验模块 {validator_module_name!r} 失败: {cached_val}",
                        hint="请检查 configs.py 中的 VALIDATOR_MODULE 配置以及该文件是否存在语法错误。",
                        source="custom",
                    )
                )
                return [], issues
            module = cached_val
        else:
            try:
                module = _load_module_from_name_or_path(validator_module_name, base_dir)
                if module_cache is not None:
                    module_cache[cache_key] = module
            except Exception as exc:
                if module_cache is not None:
                    module_cache[cache_key] = exc
                issues.append(
                    ValidationIssue(
                        message=f"加载扩展校验模块 {validator_module_name!r} 失败: {exc}",
                        hint="请检查 configs.py 中的 VALIDATOR_MODULE 配置以及该文件是否存在语法错误。",
                        source="custom",
                    )
                )
                return [], issues

    for entry in entries:
        if callable(entry):
            funcs.append(entry)
        elif isinstance(entry, str):
            fn = getattr(module, entry, None)
            if fn is None or not callable(fn):
                issues.append(
                    ValidationIssue(
                        message=f"在扩展校验模块 {validator_module_name!r} 中找不到可调用函数 {entry!r}",
                        hint="请检查 configs.py 中配置的校验函数名拼写是否正确。",
                        source="custom",
                    )
                )
            else:
                funcs.append(fn)
        else:
            issues.append(
                ValidationIssue(
                    message=f"无效的校验器配置项: {entry!r}（应为函数名字符串或可调用函数）",
                    source="custom",
                )
            )

    return funcs, issues


def run_custom_validators(
    sheet: SheetData,
    validators: Iterable[ValidatorFunc],
) -> List[ValidationIssue]:
    """依次运行工作表的所有扩展校验函数，收集全部错误而不中途崩溃。"""
    issues: List[ValidationIssue] = []
    for fn in validators:
        fn_name = getattr(fn, "__name__", repr(fn))
        try:
            result = fn(sheet)
        except Exception as exc:
            issues.append(
                ValidationIssue(
                    message=f"校验器 `{fn_name}` 执行异常: {exc}",
                    source="custom",
                )
            )
            continue

        if not result:
            continue

        if isinstance(result, (str, ValidationIssue)):
            result = [result]

        for item in result:
            if isinstance(item, ValidationIssue):
                item.source = "custom"
                issues.append(item)
            else:
                issues.append(
                    ValidationIssue(
                        message=f"[{fn_name}] {item}",
                        source="custom",
                    )
                )

    return issues
