"""导出任务主编排器：配置读取、增量跳过、校验隔离、原子写盘与醒目报告。"""

from __future__ import annotations

import importlib.util
import os
import sys
import time
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from . import __version__
from .cache import (
    ExportCache,
    compute_options_fingerprint,
    compute_validators_fingerprint,
)
from .csv_writer import atomic_write_batch, render_csv
from .excel_reader import ExcelReadError, read_workbook_sheets
from .models import SheetExportResult, ValidationIssue
from .parser import parse_and_validate_sheet
from .protocol_generator import (
    generate_protocols_for_sheet,
    get_protocol_output_path,
    resolve_language_spec,
)
from .validator import resolve_sheet_validators, run_custom_validators


# ---------------------------------------------------------------------------
# 醒目终端输出（自动适配彩色/非彩色终端）
# ---------------------------------------------------------------------------
def _supports_color() -> bool:
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("FORCE_COLOR"):
        return True
    stream = getattr(sys, "stdout", None)
    if stream is None or not hasattr(stream, "isatty") or not stream.isatty():
        return False
    if os.name == "nt":
        # Windows 10+ 现代终端或已启用 WT_SESSION / ANSICON 支持 ANSI
        return bool(
            os.environ.get("WT_SESSION")
            or os.environ.get("ANSICON")
            or os.environ.get("TERM_PROGRAM")
            or _enable_windows_ansi()
        )
    return True


def _enable_windows_ansi() -> bool:
    if os.name != "nt":
        return True
    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]
        handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False
        ENABLE_VIRTUAL_TERMINAL_PROCESSING = 0x0004
        return bool(kernel32.SetConsoleMode(handle, mode.value | ENABLE_VIRTUAL_TERMINAL_PROCESSING))
    except Exception:
        return False


class _Style:
    def __init__(self, enabled: bool) -> None:
        self.enabled = enabled

    def _wrap(self, code: str, text: str) -> str:
        return f"\033[{code}m{text}\033[0m" if self.enabled else text

    def red_bold(self, text: str) -> str:
        return self._wrap("1;31", text)

    def green_bold(self, text: str) -> str:
        return self._wrap("1;32", text)

    def yellow_bold(self, text: str) -> str:
        return self._wrap("1;33", text)

    def cyan_bold(self, text: str) -> str:
        return self._wrap("1;36", text)

    def dim(self, text: str) -> str:
        return self._wrap("2", text)


@dataclass
class ExportConfig:
    """从 configs.py 加载后的规范化配置。"""

    base_dir: str
    tables: Dict[str, List[str]]
    protocol_languages: List[str]
    data_tables_dir: str
    data_output_dir: str
    protocols_output_dir: str
    validator_module: str = "validators"
    sheet_validators: Dict[Any, Sequence[Any]] = field(default_factory=dict)
    global_validators: Sequence[Any] = field(default_factory=tuple)
    allow_empty_number_as_zero: bool = False
    require_protocol_formula: bool = True
    excel_engine: str = "auto"


@dataclass
class ExportSummary:
    results: List[SheetExportResult] = field(default_factory=list)
    total_elapsed_ms: float = 0.0
    fatal_error: Optional[str] = None

    @property
    def exported_count(self) -> int:
        return sum(1 for r in self.results if r.status == "exported")

    @property
    def skipped_count(self) -> int:
        return sum(1 for r in self.results if r.status == "skipped_cached")

    @property
    def failed_count(self) -> int:
        return sum(1 for r in self.results if r.status == "failed")

    @property
    def has_errors(self) -> bool:
        return self.fatal_error is not None or self.failed_count > 0


def load_config_from_file(config_path: str) -> ExportConfig:
    """从指定 configs.py 文件动态加载导出配置。"""
    abs_cfg = os.path.abspath(config_path)
    if not os.path.isfile(abs_cfg):
        raise FileNotFoundError(f"找不到配置文件: {abs_cfg}")

    base_dir = os.path.dirname(abs_cfg)
    spec = importlib.util.spec_from_file_location("_excel_exporter_user_configs", abs_cfg)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法读取配置文件: {abs_cfg}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    tables = getattr(mod, "TABLES", None)
    if not isinstance(tables, dict):
        raise ValueError("configs.py 中必须定义字典 `TABLES`（键为不含后缀的 Excel 文件名，值为工作表名列表）")

    normalized_tables: Dict[str, List[str]] = {}
    for wb_name, sheets in tables.items():
        if not isinstance(wb_name, str) or not wb_name.strip():
            raise ValueError(f"TABLES 中的工作簿名不合法: {wb_name!r}")
        if not isinstance(sheets, (list, tuple)):
            raise ValueError(f"TABLES[{wb_name!r}] 必须是工作表名列表")
        normalized_tables[wb_name.strip()] = [str(s).strip() for s in sheets if str(s).strip()]

    raw_langs = getattr(mod, "PROTOCOL_LANGUAGES", [])
    if not isinstance(raw_langs, (list, tuple)):
        raise ValueError("configs.py 中的 `PROTOCOL_LANGUAGES` 必须是列表")
    # 去重并规范化语言名
    langs: List[str] = []
    seen_langs = set()
    for lang in raw_langs:
        spec_obj = resolve_language_spec(str(lang))
        if spec_obj.canonical_name not in seen_langs:
            langs.append(spec_obj.canonical_name)
            seen_langs.add(spec_obj.canonical_name)

    def _resolve_dir(attr: str, default_rel: str) -> str:
        val = getattr(mod, attr, default_rel)
        return val if os.path.isabs(val) else os.path.join(base_dir, val)

    return ExportConfig(
        base_dir=base_dir,
        tables=normalized_tables,
        protocol_languages=langs,
        data_tables_dir=_resolve_dir("DATA_TABLES_DIR", "DataTables"),
        data_output_dir=_resolve_dir("DATA_OUTPUT_DIR", "Data"),
        protocols_output_dir=_resolve_dir("PROTOCOLS_OUTPUT_DIR", "Protocols"),
        validator_module=str(getattr(mod, "VALIDATOR_MODULE", "validators")),
        sheet_validators=dict(getattr(mod, "SHEET_VALIDATORS", {}) or {}),
        global_validators=tuple(getattr(mod, "GLOBAL_VALIDATORS", ()) or ()),
        allow_empty_number_as_zero=bool(getattr(mod, "ALLOW_EMPTY_NUMBER_AS_ZERO", False)),
        require_protocol_formula=bool(getattr(mod, "REQUIRE_PROTOCOL_FORMULA", True)),
        excel_engine=str(getattr(mod, "EXCEL_ENGINE", "auto")),
    )


def _print_error_box(
    style: _Style,
    workbook_name: str,
    sheet_name: str,
    issues: List[ValidationIssue],
) -> None:
    title = f" 校验失败 / 已跳过导出（保留上次成功结果）: {workbook_name}.xlsm -> [{sheet_name}] "
    bar = "=" * max(74, len(title) + 4)
    print("")
    print(style.red_bold(bar))
    print(style.red_bold(f"!! {title}"))
    print(style.red_bold(bar))
    for idx, issue in enumerate(issues, start=1):
        print(style.yellow_bold(f"  {idx}. {issue.format_line()}"))
    print(style.red_bold(bar))
    print("")


def _detect_duplicate_sheet_names(tables: Dict[str, List[str]]) -> Dict[str, List[Tuple[str, str]]]:
    """检查是否存在重名或仅大小写不同的导出工作表（Windows/macOS 下会互相覆盖 Data/<Sheet>.csv）。

    返回: {小写工作表名: [(工作簿名, 原始工作表名), ...]}
    """
    sheet_owners: Dict[str, List[Tuple[str, str]]] = {}
    for wb_name, sheet_names in tables.items():
        for sheet_name in sheet_names:
            sheet_owners.setdefault(sheet_name.lower(), []).append((wb_name, sheet_name))
    return {k: owners for k, owners in sheet_owners.items() if len(owners) > 1}


def run_export(
    config: ExportConfig,
    *,
    force: bool = False,
    verbose: bool = False,
    quiet: bool = False,
) -> ExportSummary:
    """执行完整导表流程。"""
    t0 = time.perf_counter()
    style = _Style(enabled=_supports_color())
    summary = ExportSummary()

    os.makedirs(config.data_output_dir, exist_ok=True)
    for lang in config.protocol_languages:
        spec = resolve_language_spec(lang)
        os.makedirs(os.path.join(config.protocols_output_dir, spec.dir_name), exist_ok=True)

    cache_path = os.path.join(config.base_dir, ".export_cache.json")
    cache = ExportCache(cache_path)

    options_fp = compute_options_fingerprint(
        languages=config.protocol_languages,
        allow_empty_number_as_zero=config.allow_empty_number_as_zero,
        require_protocol_formula=config.require_protocol_formula,
        excel_engine=config.excel_engine,
    )

    if not quiet:
        print(style.cyan_bold(f"=== Excel 配表导出工具 v{__version__} ==="))
        print(
            f"配表目录: {config.data_tables_dir}\n"
            f"输出 CSV: {config.data_output_dir}\n"
            f"输出协议: {config.protocols_output_dir} "
            f"({', '.join(config.protocol_languages) if config.protocol_languages else '未启用'})"
        )
        if force:
            print(style.yellow_bold("模式: 强制全量导出 (--force)"))
        print("")

    # 全局检测跨工作簿（或同工作簿内）重名及大小写冲突工作表，且同一次导出内缓存已加载的校验模块
    dup_sheets = _detect_duplicate_sheet_names(config.tables)
    validator_module_cache: Dict[str, Any] = {}

    for wb_name, sheet_names in config.tables.items():
        if not sheet_names:
            continue

        wb_path = os.path.join(config.data_tables_dir, f"{wb_name}.xlsm")
        if not os.path.isfile(wb_path):
            for sheet_name in sheet_names:
                issue = ValidationIssue(
                    message=f"找不到 Excel 文件: {wb_path}",
                    hint="请确认文件已放入 DataTables 文件夹，且扩展名为 .xlsm、文件名与 configs.py 一致。",
                )
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        errors=[issue],
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, [issue])
            continue

        file_sha = cache.get_workbook_sha256(wb_path)

        # 第一阶段：先做增量缓存筛选，找出本工作簿中真正需要读取的工作表
        sheets_to_process: List[Tuple[str, List[Any], str, List[str]]] = []
        for sheet_name in sheet_names:
            st_start = time.perf_counter()

            # 跨工作簿同名（含仅大小写不同）工作表冲突检查
            if sheet_name.lower() in dup_sheets:
                owners = ", ".join(f"{wb}.xlsm[{sn}]" for wb, sn in dup_sheets[sheet_name.lower()])
                issue = ValidationIssue(
                    message=(
                        f"工作表名 {sheet_name!r} 存在重复配置或大小写冲突（{owners}），"
                        f"在跨平台文件系统中导出到 Data/{sheet_name}.csv 会互相覆盖"
                    ),
                    hint="请确保所有需要导出的工作表在全局范围内名称唯一（不区分大小写）。",
                )
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=[issue],
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, [issue])
                continue

            # 解析扩展校验器并计算校验器源码指纹
            custom_fns, load_issues = resolve_sheet_validators(
                wb_name,
                sheet_name,
                validator_module_name=config.validator_module,
                sheet_validators_config=config.sheet_validators,
                global_validators_config=config.global_validators,
                base_dir=config.base_dir,
                module_cache=validator_module_cache,
            )
            if load_issues:
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=load_issues,
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, load_issues)
                continue

            validators_fp = compute_validators_fingerprint(custom_fns)
            csv_path = os.path.join(config.data_output_dir, f"{sheet_name}.csv")
            expected_outputs = [csv_path] + [
                get_protocol_output_path(config.protocols_output_dir, lang, sheet_name)
                for lang in config.protocol_languages
            ]

            if not force and cache.is_up_to_date(
                wb_name, sheet_name, file_sha, options_fp, validators_fp, expected_outputs
            ):
                elapsed_ms = (time.perf_counter() - st_start) * 1000
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="skipped_cached",
                        elapsed_ms=elapsed_ms,
                    )
                )
                if not quiet:
                    print(
                        style.dim(
                            f"  [跳过] {wb_name}.xlsm -> {sheet_name}（未修改，复用上次导出）"
                        )
                    )
                continue

            sheets_to_process.append((sheet_name, custom_fns, validators_fp, expected_outputs))

        if not sheets_to_process:
            continue

        # 第二阶段：一次性打开工作簿，读取所有待处理的工作表（避免重复解压大文件）
        target_names = [item[0] for item in sheets_to_process]
        try:
            raw_sheets = read_workbook_sheets(
                wb_path, wb_name, target_names, engine=config.excel_engine
            )
        except ExcelReadError as exc:
            # 若工作簿里缺少某一张表，尽量逐张降级读取，避免一张配错的表名拖垮同工作簿其他好表
            raw_sheets = {}
            for sname in target_names:
                try:
                    raw_sheets.update(
                        read_workbook_sheets(wb_path, wb_name, [sname], engine=config.excel_engine)
                    )
                except ExcelReadError as single_exc:
                    raw_sheets[sname] = single_exc  # type: ignore[assignment]

        # 第三阶段：逐表解析 -> 内置校验 -> 扩展校验 -> 内存渲染 -> 原子写盘
        for sheet_name, custom_fns, validators_fp, expected_outputs in sheets_to_process:
            st_start = time.perf_counter()
            raw_or_err = raw_sheets.get(sheet_name)

            if isinstance(raw_or_err, Exception) or raw_or_err is None:
                issue = ValidationIssue(
                    message=str(raw_or_err) if raw_or_err else f"读取工作表 {sheet_name} 失败",
                )
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=[issue],
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, [issue])
                continue

            sheet_data, builtin_issues = parse_and_validate_sheet(
                raw_or_err,
                wb_path,
                allow_empty_number_as_zero=config.allow_empty_number_as_zero,
                require_protocol_formula=config.require_protocol_formula,
            )

            if builtin_issues or sheet_data is None:
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=builtin_issues,
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, builtin_issues)
                continue

            # 运行扩展校验器
            custom_issues = run_custom_validators(sheet_data, custom_fns)
            if custom_issues:
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=custom_issues,
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, custom_issues)
                continue

            # 全部校验通过：在内存中渲染全部输出文本，最后批量原子落盘
            try:
                csv_text = render_csv(sheet_data)
                file_batch: Dict[str, str] = {
                    os.path.join(config.data_output_dir, f"{sheet_name}.csv"): csv_text
                }
                proto_batch = generate_protocols_for_sheet(
                    sheet_data, config.protocols_output_dir, config.protocol_languages
                )
                file_batch.update(proto_batch)
                atomic_write_batch(file_batch)
            except Exception as exc:
                issue = ValidationIssue(
                    message=f"生成或写入导出文件失败: {exc}",
                    hint="请检查输出目录是否被其他程序占用（例如 Excel 正在打开该 CSV 文件）。",
                )
                cache.invalidate_sheet(wb_name, sheet_name)
                summary.results.append(
                    SheetExportResult(
                        workbook_name=wb_name,
                        sheet_name=sheet_name,
                        status="failed",
                        elapsed_ms=(time.perf_counter() - st_start) * 1000,
                        errors=[issue],
                    )
                )
                if not quiet:
                    _print_error_box(style, wb_name, sheet_name, [issue])
                continue

            cache.mark_exported(
                wb_name, sheet_name, file_sha, options_fp, validators_fp, list(file_batch.keys())
            )
            elapsed_ms = (time.perf_counter() - st_start) * 1000
            summary.results.append(
                SheetExportResult(
                    workbook_name=wb_name,
                    sheet_name=sheet_name,
                    status="exported",
                    row_count=len(sheet_data.rows),
                    col_count=len(sheet_data.columns),
                    elapsed_ms=elapsed_ms,
                    written_files=list(file_batch.keys()),
                )
            )
            if not quiet:
                print(
                    style.green_bold("  [成功] ")
                    + f"{wb_name}.xlsm -> {sheet_name} "
                    + f"({len(sheet_data.columns)} 列, {len(sheet_data.rows)} 行, {elapsed_ms:.1f} ms)"
                )
                if verbose:
                    for written in file_batch:
                        rel = os.path.relpath(written, config.base_dir)
                        print(style.dim(f"         -> {rel}"))

    cache.save()
    summary.total_elapsed_ms = (time.perf_counter() - t0) * 1000

    if not quiet:
        print("")
        summary_line = (
            f"导出完成: 成功 {summary.exported_count} | "
            f"跳过(未修改) {summary.skipped_count} | "
            f"失败 {summary.failed_count} | "
            f"总耗时 {summary.total_elapsed_ms:.1f} ms"
        )
        if summary.failed_count > 0:
            print(style.red_bold(summary_line))
            print(style.yellow_bold("提示: 校验失败的表格已跳过，其上次成功导出的 CSV 与协议文件未被覆盖。"))
        else:
            print(style.green_bold(summary_line))

    return summary
