"""Excel 配表导出工具完整单元测试与端到端集成测试。"""

from __future__ import annotations

import csv
import io
import os
import shutil
import sys
import tempfile
import unittest
import zipfile

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from exporter.excel_reader import read_workbook_sheets  # noqa: E402
from exporter.models import ValidationIssue  # noqa: E402
from exporter.parser import parse_and_validate_sheet  # noqa: E402
from exporter.protocol_generator import render_cpp, render_javascript, render_lua  # noqa: E402
from exporter.runner import ExportConfig, load_config_from_file, run_export  # noqa: E402
from scripts.generate_example_xlsm import (  # noqa: E402
    CellSpec,
    _make_config_sheet,
    build_xlsm,
    generate_default_example,
)


class ExporterEndToEndTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = tempfile.mkdtemp(prefix="excel_exporter_test_")
        self.tables_dir = os.path.join(self.tmp_dir, "DataTables")
        self.data_dir = os.path.join(self.tmp_dir, "Data")
        self.proto_dir = os.path.join(self.tmp_dir, "Protocols")
        os.makedirs(self.tables_dir, exist_ok=True)
        # 复制仓库默认 validators.py 到临时测试目录
        shutil.copy2(
            os.path.join(PROJECT_ROOT, "validators.py"),
            os.path.join(self.tmp_dir, "validators.py"),
        )

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _make_config(self, tables, languages=None, sheet_validators=None, global_validators=None):
        return ExportConfig(
            base_dir=self.tmp_dir,
            tables=tables,
            protocol_languages=languages
            if languages is not None
            else ["C++", "C#", "GDScript", "Lua", "JavaScript"],
            data_tables_dir=self.tables_dir,
            data_output_dir=self.data_dir,
            protocols_output_dir=self.proto_dir,
            validator_module=os.path.join(self.tmp_dir, "validators.py"),
            sheet_validators=sheet_validators or {},
            global_validators=global_validators if global_validators is not None else ("validate_primary_id_unique",),
        )

    def test_example_export_csv_protocols_and_defaults(self) -> None:
        xlsm_path = os.path.join(self.tables_dir, "Example.xlsm")
        generate_default_example(xlsm_path)

        cfg = self._make_config(
            {"Example": ["HeroConfig", "ItemConfig"]},
            sheet_validators={
                "HeroConfig": ["validate_hero_config"],
                ("Example", "ItemConfig"): ["validate_item_config"],
            },
        )

        summary = run_export(cfg, quiet=True)
        self.assertFalse(summary.has_errors)
        self.assertEqual(summary.exported_count, 2)
        self.assertEqual(summary.failed_count, 0)

        # 1. 验证未配置的 DesignNotes 未导出
        self.assertFalse(os.path.exists(os.path.join(self.data_dir, "DesignNotes.csv")))

        # 2. 验证 HeroConfig.csv（UTF-8 无 BOM + 纯 LF + 默认值 + 特殊字符转义 + 跳过废弃行列）
        hero_csv_path = os.path.join(self.data_dir, "HeroConfig.csv")
        raw_bytes = open(hero_csv_path, "rb").read()
        self.assertFalse(raw_bytes.startswith(b"\xef\xbb\xbf"), "CSV 不应含 UTF-8 BOM")
        self.assertNotIn(b"\r\n", raw_bytes, "CSV 必须统一为 LF 换行符")

        rows = list(csv.reader(io.StringIO(raw_bytes.decode("utf-8"))))
        self.assertEqual(
            rows[0],
            ["iId", "sName", "iAge", "fHeight", "iMinAttack", "iMaxAttack", "sBio"],
        )
        # 有效数据应为 3 行（跳过了废弃行和空行）
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[1][0], "1001")
        self.assertEqual(rows[1][6], '王国骑士，座右铭："荣耀即生命"')
        # 莉莉丝的 Age / Height 走默认值 18 / 1.75
        self.assertEqual(rows[2][1], "莉莉丝")
        self.assertEqual(rows[2][2], "18")
        self.assertEqual(rows[2][3], "1.75")
        self.assertEqual(rows[2][6], "元素法师, 擅长冰火双系")
        # 铁匠格林的 MinAttack / MaxAttack / Bio 走默认值
        self.assertEqual(rows[3][4], "10")
        self.assertEqual(rows[3][5], "20")
        self.assertEqual(rows[3][6], "暂无简介")

        # 3. 验证 5 种语言协议文件全部生成、纯 LF、无本机路径泄露
        expected_protos = [
            ("Cpp", "HeroConfig.h", "struct HeroConfigRow"),
            ("CSharp", "HeroConfig.cs", "public sealed class HeroConfigRow"),
            ("GDScript", "HeroConfig.gd", "class_name HeroConfigRow"),
            ("Lua", "HeroConfig.lua", "---@class HeroConfigRow"),
            ("JavaScript", "HeroConfig.js", "export class HeroConfigRow"),
            ("Cpp", "ItemConfig.h", "struct ItemConfigRow"),
            ("CSharp", "ItemConfig.cs", "public sealed class ItemConfigRow"),
            ("GDScript", "ItemConfig.gd", "class_name ItemConfigRow"),
            ("Lua", "ItemConfig.lua", "---@class ItemConfigRow"),
            ("JavaScript", "ItemConfig.js", "export class ItemConfigRow"),
        ]
        for sub_dir, filename, marker in expected_protos:
            p = os.path.join(self.proto_dir, sub_dir, filename)
            self.assertTrue(os.path.isfile(p), f"缺少协议文件: {p}")
            data = open(p, "rb").read()
            self.assertNotIn(b"\r\n", data, f"协议文件含 CRLF: {p}")
            text = data.decode("utf-8")
            self.assertIn(marker, text)
            self.assertNotIn(self.tmp_dir, text, "协议代码不应包含本机绝对路径")

    def test_incremental_cache_and_invalidation(self) -> None:
        xlsm_path = os.path.join(self.tables_dir, "Example.xlsm")
        generate_default_example(xlsm_path)
        cfg = self._make_config({"Example": ["HeroConfig", "ItemConfig"]})

        # 首次导出
        s1 = run_export(cfg, quiet=True)
        self.assertEqual(s1.exported_count, 2)
        self.assertEqual(s1.skipped_count, 0)

        # 二次导出应全部命中增量缓存
        s2 = run_export(cfg, quiet=True)
        self.assertEqual(s2.exported_count, 0)
        self.assertEqual(s2.skipped_count, 2)

        # 删掉其中一个协议文件后，仅该工作表应重新导出
        os.remove(os.path.join(self.proto_dir, "Lua", "HeroConfig.lua"))
        s3 = run_export(cfg, quiet=True)
        self.assertEqual(s3.exported_count, 1)
        self.assertEqual(s3.skipped_count, 1)

        # --force 强制全量重导
        s4 = run_export(cfg, force=True, quiet=True)
        self.assertEqual(s4.exported_count, 2)
        self.assertEqual(s4.skipped_count, 0)

    def test_builtin_validation_rules(self) -> None:
        # 构造多张错误工作表：同名列、非 ASCII 列名、第 4 行手写无公式、数值空且无默认值
        dup_col_sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "主键", None),
                ("*", "INT", "Score", "分数1", 0),
                ("*", "INT", "Score", "分数2", 0),
            ],
            [("*", [1, 10, 20])],
        )
        non_ascii_sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "主键", None),
                ("*", "STRING", "姓名", "非法中文列名", ""),
            ],
            [("*", [1, "张三"])],
        )
        no_formula_sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "主键", None),
                ("*", "INT", "Age", "年龄", 18),
            ],
            [("*", [1, 20])],
        )
        # 故意把 C4（Age 协议名）替换为手动输入的静态文本，无公式
        no_formula_sheet[3][2] = CellSpec("iAge", formula=None)

        empty_num_sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "主键", None),
                ("*", "INT", "Level", "等级（无默认值）", None),
            ],
            [("*", [1, None])],
        )

        bad_path = os.path.join(self.tables_dir, "BadTables.xlsm")
        build_xlsm(
            bad_path,
            [
                ("DupCol", dup_col_sheet),
                ("NonAscii", non_ascii_sheet),
                ("NoFormula", no_formula_sheet),
                ("EmptyNum", empty_num_sheet),
            ],
        )

        cfg = self._make_config(
            {"BadTables": ["DupCol", "NonAscii", "NoFormula", "EmptyNum"]},
            global_validators=(),
        )
        summary = run_export(cfg, quiet=True)
        self.assertEqual(summary.failed_count, 4)
        self.assertEqual(summary.exported_count, 0)

        err_map = {r.sheet_name: "\n".join(e.message for e in r.errors) for r in summary.results}
        self.assertIn("同名列", err_map["DupCol"])
        self.assertIn("非 ASCII", err_map["NonAscii"])
        self.assertIn("未使用公式", err_map["NoFormula"])
        self.assertIn("未配置默认值", err_map["EmptyNum"])

    def test_failed_sheet_preserves_previous_output_and_continues(self) -> None:
        xlsm_path = os.path.join(self.tables_dir, "Mixed.xlsm")

        good_hero = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "STRING", "Name", "名称", None),
                ("*", "INT", "MinAttack", "最小攻", 10),
                ("*", "INT", "MaxAttack", "最大攻", 20),
            ],
            [("*", [1, "初始英雄", 15, 30])],
        )
        good_item = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "STRING", "ItemName", "名称", None),
                ("*", "INT", "Rarity", "品质", 1),
            ],
            [("*", [101, "初始药水", 2])],
        )
        build_xlsm(xlsm_path, [("HeroConfig", good_hero), ("ItemConfig", good_item)])

        cfg = self._make_config(
            {"Mixed": ["HeroConfig", "ItemConfig"]},
            sheet_validators={
                "HeroConfig": ["validate_hero_config"],
                "ItemConfig": ["validate_item_config"],
            },
        )
        first = run_export(cfg, quiet=True)
        self.assertEqual(first.exported_count, 2)

        old_hero_csv = open(os.path.join(self.data_dir, "HeroConfig.csv"), "rb").read()
        old_hero_cpp = open(os.path.join(self.proto_dir, "Cpp", "HeroConfig.h"), "rb").read()

        # 第二次：把 HeroConfig 改错（MinAttack > MaxAttack 触发自定义校验失败），同时把 ItemConfig 改成新数据
        bad_hero = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "STRING", "Name", "名称", None),
                ("*", "INT", "MinAttack", "最小攻", 10),
                ("*", "INT", "MaxAttack", "最大攻", 20),
            ],
            [("*", [1, "改坏的英雄", 999, 10])],
        )
        updated_item = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "STRING", "ItemName", "名称", None),
                ("*", "INT", "Rarity", "品质", 1),
            ],
            [("*", [101, "升级版超级药水", 5])],
        )
        build_xlsm(xlsm_path, [("HeroConfig", bad_hero), ("ItemConfig", updated_item)])

        second = run_export(cfg, quiet=True)
        self.assertEqual(second.failed_count, 1)
        self.assertEqual(second.exported_count, 1)

        # 验证 HeroConfig 的旧产物分毫未改！
        self.assertEqual(open(os.path.join(self.data_dir, "HeroConfig.csv"), "rb").read(), old_hero_csv)
        self.assertEqual(open(os.path.join(self.proto_dir, "Cpp", "HeroConfig.h"), "rb").read(), old_hero_cpp)

        # 验证后面的 ItemConfig 依然正常完成最新导出！
        new_item_csv = open(os.path.join(self.data_dir, "ItemConfig.csv"), "r", encoding="utf-8").read()
        self.assertIn("升级版超级药水", new_item_csv)

    def test_cross_workbook_duplicate_sheet_name_rejected(self) -> None:
        sheet = _make_config_sheet(
            [("*", "INT", "Id", "ID", None)],
            [("*", [1])],
        )
        build_xlsm(os.path.join(self.tables_dir, "WbA.xlsm"), [("SharedSheet", sheet)])
        build_xlsm(os.path.join(self.tables_dir, "WbB.xlsm"), [("SharedSheet", sheet)])

        cfg = self._make_config({"WbA": ["SharedSheet"], "WbB": ["SharedSheet"]})
        summary = run_export(cfg, quiet=True)
        self.assertEqual(summary.failed_count, 2)
        self.assertIn("重复配置", summary.results[0].errors[0].message)

    def test_custom_validator_callable_and_exception_isolation(self) -> None:
        sheet = _make_config_sheet([("*", "INT", "Id", "ID", None)], [("*", [1])])
        build_xlsm(os.path.join(self.tables_dir, "Custom.xlsm"), [("OnlySheet", sheet)])

        def boom_validator(_sheet):
            raise RuntimeError("自定义规则内部异常")

        cfg = self._make_config(
            {"Custom": ["OnlySheet"]},
            sheet_validators={"OnlySheet": [boom_validator]},
        )
        summary = run_export(cfg, quiet=True)
        self.assertEqual(summary.failed_count, 1)
        self.assertIn("执行异常", summary.results[0].errors[0].message)

    def test_repo_default_configs_loads_cleanly(self) -> None:
        cfg = load_config_from_file(os.path.join(PROJECT_ROOT, "configs.py"))
        self.assertIn("Example", cfg.tables)
        self.assertEqual(cfg.protocol_languages, ["C++", "C#", "GDScript", "Lua", "JavaScript"])

    def test_ooxml_rph_phonetic_rels_path_and_implicit_col_coords(self) -> None:
        xlsm_path = os.path.join(self.tables_dir, "Phonetic.xlsm")
        with zipfile.ZipFile(xlsm_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                'Target="./worksheets/sheet1.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/sharedStrings.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">'
                '<si><t>亚瑟</t><rPh sb="0" eb="2"><t>YASE</t></rPh><phoneticPr fontId="1"/></si>'
                "</sst>",
            )
            # 测试省略单元格 r 属性的连续列定位 + inlineStr 内的 <rPh> 过滤
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                "<sheetData>"
                '<row><c t="s"><v>0</v></c><c t="inlineStr"><is><t>骑士</t><rPh><t>QISHI</t></rPh></is></c></row>'
                "</sheetData></worksheet>",
            )

        sheets = read_workbook_sheets(xlsm_path, "Phonetic", ["S1"])
        self.assertEqual(sheets["S1"].get(1, 1).value, "亚瑟")
        self.assertEqual(sheets["S1"].get(1, 2).value, "骑士")

    def test_formula_dollar_anchors_and_shared_formula_without_cached_value(self) -> None:
        sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "STRING", "Name", "名称", ""),
            ],
            [("*", [1, "亚瑟"])],
        )
        # B4 使用带 $ 锁行/锁列公式且无缓存值；C4 模拟共享公式从属单元格且无缓存值
        sheet[3][1] = CellSpec(None, formula='IF($B$2="INT","i","s")&B$3')
        sheet[3][2] = CellSpec(None, formula="<shared:0>")
        xlsm_path = os.path.join(self.tables_dir, "AnchorFormula.xlsm")
        build_xlsm(xlsm_path, [("AnchorCfg", sheet)])

        raw = read_workbook_sheets(xlsm_path, "AnchorFormula", ["AnchorCfg"])["AnchorCfg"]
        parsed, issues = parse_and_validate_sheet(raw, xlsm_path)
        self.assertEqual(issues, [])
        self.assertIsNotNone(parsed)
        self.assertEqual([c.protocol_name for c in parsed.columns], ["iId", "sName"])

    def test_int32_and_float32_overflow_rejected(self) -> None:
        int_overflow_sheet = _make_config_sheet(
            [("*", "INT", "Id", "超限ID", None)],
            [("*", [3_000_000_000])],
        )
        float_overflow_sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "FLOAT", "BigVal", "超限浮点", None),
            ],
            [("*", [1, "1e40"])],
        )
        xlsm_path = os.path.join(self.tables_dir, "Overflow.xlsm")
        build_xlsm(
            xlsm_path,
            [("IntOverflow", int_overflow_sheet), ("FloatOverflow", float_overflow_sheet)],
        )

        cfg = self._make_config(
            {"Overflow": ["IntOverflow", "FloatOverflow"]},
            global_validators=(),
        )
        summary = run_export(cfg, quiet=True)
        self.assertEqual(summary.failed_count, 2)
        err_map = {r.sheet_name: "\n".join(e.message for e in r.errors) for r in summary.results}
        self.assertIn("32 位有符号整数范围", err_map["IntOverflow"])
        self.assertIn("32 位单精度浮点数范围", err_map["FloatOverflow"])

    def test_protocol_js_comment_injection_and_cpp_lua_hardening(self) -> None:
        sheet = _make_config_sheet(
            [
                ("*", "INT", "Id", "ID", None),
                ("*", "FLOAT", "Rate", "倍率（例如 100*/秒）", 1.5),
            ],
            [("*", [1, 2.5])],
        )
        xlsm_path = os.path.join(self.tables_dir, "ProtoHardening.xlsm")
        build_xlsm(xlsm_path, [("RateCfg", sheet)])
        raw = read_workbook_sheets(xlsm_path, "ProtoHardening", ["RateCfg"])["RateCfg"]
        parsed, issues = parse_and_validate_sheet(raw, xlsm_path)
        self.assertEqual(issues, [])

        js_code = render_javascript(parsed)
        self.assertNotIn("100*/秒", js_code.split("export class")[0], "JSDoc 块注释内必须转义 */")
        self.assertIn("// 倍率（例如 100*/秒）", js_code)

        cpp_code = render_cpp(parsed)
        self.assertIn("std::locale::classic()", cpp_code)
        self.assertIn("ParseInt32", cpp_code)

        lua_code = render_lua(parsed)
        self.assertIn("local function _to_int", lua_code)
        self.assertIn("local function _to_float", lua_code)

    def test_case_insensitive_duplicate_sheet_names_rejected(self) -> None:
        sheet = _make_config_sheet([("*", "INT", "Id", "ID", None)], [("*", [1])])
        build_xlsm(os.path.join(self.tables_dir, "CaseA.xlsm"), [("HeroConfig", sheet)])
        build_xlsm(os.path.join(self.tables_dir, "CaseB.xlsm"), [("heroconfig", sheet)])

        cfg = self._make_config({"CaseA": ["HeroConfig"], "CaseB": ["heroconfig"]})
        summary = run_export(cfg, quiet=True)
        self.assertEqual(summary.failed_count, 2)
        self.assertIn("大小写冲突", summary.results[0].errors[0].message)

    def test_validator_constant_change_and_zero_byte_output_invalidate_cache(self) -> None:
        val_file = os.path.join(self.tmp_dir, "dyn_validators.py")
        with open(val_file, "w", encoding="utf-8") as fp:
            fp.write(
                "MAX_ID = 100\n"
                "def check_max_id(sheet):\n"
                "    return ['ID 超限'] if sheet.rows[0].by_name['iId'] > MAX_ID else []\n"
            )

        sheet = _make_config_sheet([("*", "INT", "Id", "ID", None)], [("*", [50])])
        build_xlsm(os.path.join(self.tables_dir, "CacheTest.xlsm"), [("ValSheet", sheet)])
        cfg = ExportConfig(
            base_dir=self.tmp_dir,
            tables={"CacheTest": ["ValSheet"]},
            protocol_languages=["Lua"],
            data_tables_dir=self.tables_dir,
            data_output_dir=self.data_dir,
            protocols_output_dir=self.proto_dir,
            validator_module=val_file,
            sheet_validators={"ValSheet": ["check_max_id"]},
            global_validators=(),
        )

        first = run_export(cfg, quiet=True)
        self.assertEqual(first.exported_count, 1)

        # 1. 将 CSV 意外截断为 0 字节，应自动触发重导而非跳过
        csv_out = os.path.join(self.data_dir, "ValSheet.csv")
        with open(csv_out, "wb"):
            pass
        second = run_export(cfg, quiet=True)
        self.assertEqual(second.exported_count, 1)
        self.assertGreater(os.path.getsize(csv_out), 0)

        # 2. 仅修改校验模块顶部的全局常量 MAX_ID=10，缓存必须失效并拦截报错
        with open(val_file, "w", encoding="utf-8") as fp:
            fp.write(
                "MAX_ID = 10\n"
                "def check_max_id(sheet):\n"
                "    return ['ID 超限'] if sheet.rows[0].by_name['iId'] > MAX_ID else []\n"
            )
        third = run_export(cfg, quiet=True)
        self.assertEqual(third.failed_count, 1)
        self.assertEqual(third.skipped_count, 0)

    def test_openpyxl_engine_dialog_hash_text_and_array_formula(self) -> None:
        """验证 openpyxl 引擎不会把 '#打折啦!' 普通文本误判为公式错误，且支持公式对象。"""
        import types
        from unittest import mock

        class FakeArrayFormula:
            def __init__(self, text: str) -> None:
                self.text = text

        class FakeCell:
            def __init__(self, value, data_type: str = "s") -> None:
                self.value = value
                self.data_type = data_type

        class FakeWorksheet:
            def __init__(self, rows) -> None:
                self._rows = rows

            def iter_rows(self, values_only: bool = False):
                return self._rows

        class FakeWorkbook:
            def __init__(self, sheets_dict) -> None:
                self._sheets = sheets_dict
                self.sheetnames = list(sheets_dict.keys())

            def __getitem__(self, name: str):
                return self._sheets[name]

            def close(self) -> None:
                pass

        val_rows = [
            [FakeCell("Config"), FakeCell("*"), FakeCell("*")],
            [FakeCell("*"), FakeCell("INT"), FakeCell("STRING")],
            [FakeCell(None, "n"), FakeCell("Id"), FakeCell("Slogan")],
            [FakeCell("*"), FakeCell("iId"), FakeCell("sSlogan")],
            [FakeCell(None, "n"), FakeCell("主键"), FakeCell("活动台词")],
            [FakeCell("默认值"), FakeCell(None, "n"), FakeCell("")],
            [FakeCell("*"), FakeCell(1, "n"), FakeCell("#限时大打折啦!", "s")],
        ]
        frm_rows = [
            [FakeCell("Config"), FakeCell("*"), FakeCell("*")],
            [FakeCell("*"), FakeCell("INT"), FakeCell("STRING")],
            [FakeCell(None, "n"), FakeCell("Id"), FakeCell("Slogan")],
            [
                FakeCell("*"),
                FakeCell('=IF(B2="INT","i","s")&B3', "f"),
                FakeCell(FakeArrayFormula('=IF(C2="STRING","s","")&C3'), "f"),
            ],
            [FakeCell(None, "n"), FakeCell("主键"), FakeCell("活动台词")],
            [FakeCell("默认值"), FakeCell(None, "n"), FakeCell("")],
            [FakeCell("*"), FakeCell(1, "n"), FakeCell("#限时大打折啦!", "s")],
        ]

        dummy_xlsm = os.path.join(self.tables_dir, "OpenpyxlMock.xlsm")
        with open(dummy_xlsm, "wb") as fp:
            fp.write(b"PK")

        def fake_load_workbook(_path, read_only=True, data_only=True):
            return FakeWorkbook({"ShopCfg": FakeWorksheet(val_rows if data_only else frm_rows)})

        fake_openpyxl = types.SimpleNamespace(load_workbook=fake_load_workbook)
        with mock.patch.dict(sys.modules, {"openpyxl": fake_openpyxl}):
            raw_map = read_workbook_sheets(dummy_xlsm, "OpenpyxlMock", ["ShopCfg"], engine="openpyxl")
            parsed, issues = parse_and_validate_sheet(raw_map["ShopCfg"], dummy_xlsm)
            self.assertEqual(issues, [])
            self.assertEqual(parsed.rows[0].by_name["sSlogan"], "#限时大打折啦!")


if __name__ == "__main__":
    unittest.main()
