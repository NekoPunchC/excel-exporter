"""增量导出缓存管理模块。

通过组合以下维度计算精准指纹，在保证“绝不漏导”的前提下最大化跳过未变更表格：
1. 源 Excel 文件的 (size, mtime_ns) 快速命中 + SHA-256 内容哈希校验；
2. 导出语言配置与全局导出选项指纹；
3. 该工作表绑定的扩展校验函数源码指纹（修改校验规则后自动重跑校验与导出）；
4. 导出工具自身版本；
5. 磁盘产物完整性检查（若目标 .csv 或任一语言协议文件被手动删除，自动重新导出）。
"""

from __future__ import annotations

import hashlib
import inspect
import json
import os
from typing import Any, Callable, Dict, Iterable, List, Optional

from . import __version__


def compute_file_sha256(file_path: str) -> str:
    h = hashlib.sha256()
    with open(file_path, "rb") as fp:
        for chunk in iter(lambda: fp.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def compute_validators_fingerprint(validators: Iterable[Callable[..., Any]]) -> str:
    h = hashlib.sha256()
    seen_files: Dict[str, str] = {}
    for fn in validators:
        name = f"{getattr(fn, '__module__', '')}.{getattr(fn, '__qualname__', repr(fn))}"
        h.update(name.encode("utf-8"))
        # 同时纳入校验函数所在完整源文件的哈希，确保模块级常量或辅助函数改动也能触发缓存失效
        try:
            src_file = inspect.getsourcefile(fn)
        except TypeError:
            src_file = None
        if src_file and os.path.isfile(src_file):
            norm_file = os.path.normcase(os.path.abspath(src_file))
            if norm_file not in seen_files:
                seen_files[norm_file] = compute_file_sha256(norm_file)
            h.update(seen_files[norm_file].encode("utf-8"))
        try:
            src = inspect.getsource(fn)
            h.update(src.encode("utf-8"))
        except (OSError, TypeError):
            # 动态生成函数或内建函数退化为代码字节码摘要
            code = getattr(fn, "__code__", None)
            if code is not None:
                h.update(code.co_code)
    return h.hexdigest()


def compute_options_fingerprint(
    languages: List[str],
    allow_empty_number_as_zero: bool,
    require_protocol_formula: bool,
    excel_engine: str,
) -> str:
    payload = {
        "version": __version__,
        "languages": sorted(languages),
        "allow_empty_number_as_zero": allow_empty_number_as_zero,
        "require_protocol_formula": require_protocol_formula,
        "excel_engine": excel_engine,
    }
    raw = json.dumps(payload, sort_keys=True, ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


class ExportCache:
    """持久化于项目根目录 `.export_cache.json` 的轻量增量缓存。"""

    def __init__(self, cache_path: str) -> None:
        self.cache_path = cache_path
        self._data: Dict[str, Any] = {"version": __version__, "workbooks": {}, "sheets": {}}
        self._file_hash_memo: Dict[str, str] = {}
        self._load()

    def _load(self) -> None:
        if not os.path.isfile(self.cache_path):
            return
        try:
            with open(self.cache_path, "r", encoding="utf-8") as fp:
                loaded = json.load(fp)
            if isinstance(loaded, dict) and loaded.get("version") == __version__:
                self._data = {
                    "version": __version__,
                    "workbooks": dict(loaded.get("workbooks", {})),
                    "sheets": dict(loaded.get("sheets", {})),
                }
        except (OSError, ValueError):
            # 缓存文件损坏时安全退回全量导出
            self._data = {"version": __version__, "workbooks": {}, "sheets": {}}

    def save(self) -> None:
        tmp_path = f"{self.cache_path}.tmp.{os.getpid()}"
        parent = os.path.dirname(os.path.abspath(self.cache_path))
        os.makedirs(parent, exist_ok=True)
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as fp:
            json.dump(self._data, fp, ensure_ascii=False, indent=2, sort_keys=True)
            fp.write("\n")
        os.replace(tmp_path, self.cache_path)

    def get_workbook_sha256(self, file_path: str) -> str:
        """获取工作簿 SHA-256；同一次运行内记忆复用，跨次运行用 size+mtime_ns 快速命中。"""
        abs_path = os.path.abspath(file_path)
        if abs_path in self._file_hash_memo:
            return self._file_hash_memo[abs_path]

        stat = os.stat(abs_path)
        key = os.path.normcase(abs_path)
        cached_wb = self._data["workbooks"].get(key)
        if (
            isinstance(cached_wb, dict)
            and cached_wb.get("size") == stat.st_size
            and cached_wb.get("mtime_ns") == stat.st_mtime_ns
            and isinstance(cached_wb.get("sha256"), str)
        ):
            sha = cached_wb["sha256"]
        else:
            sha = compute_file_sha256(abs_path)
            self._data["workbooks"][key] = {
                "size": stat.st_size,
                "mtime_ns": stat.st_mtime_ns,
                "sha256": sha,
            }

        self._file_hash_memo[abs_path] = sha
        return sha

    @staticmethod
    def _sheet_key(workbook_name: str, sheet_name: str) -> str:
        return f"{workbook_name}::{sheet_name}"

    def is_up_to_date(
        self,
        workbook_name: str,
        sheet_name: str,
        file_sha256: str,
        options_fp: str,
        validators_fp: str,
        expected_outputs: List[str],
    ) -> bool:
        entry = self._data["sheets"].get(self._sheet_key(workbook_name, sheet_name))
        if not isinstance(entry, dict):
            return False
        if (
            entry.get("file_sha256") != file_sha256
            or entry.get("options_fp") != options_fp
            or entry.get("validators_fp") != validators_fp
        ):
            return False
        # 校验所有预期产出文件依然存在且非空（防止文件被误删或意外截断为 0 字节）
        for path in expected_outputs:
            try:
                if not os.path.isfile(path) or os.path.getsize(path) <= 0:
                    return False
            except OSError:
                return False
        return True

    def mark_exported(
        self,
        workbook_name: str,
        sheet_name: str,
        file_sha256: str,
        options_fp: str,
        validators_fp: str,
        outputs: List[str],
    ) -> None:
        self._data["sheets"][self._sheet_key(workbook_name, sheet_name)] = {
            "file_sha256": file_sha256,
            "options_fp": options_fp,
            "validators_fp": validators_fp,
            "outputs": [os.path.basename(p) for p in outputs],
        }

    def invalidate_sheet(self, workbook_name: str, sheet_name: str) -> None:
        self._data["sheets"].pop(self._sheet_key(workbook_name, sheet_name), None)
