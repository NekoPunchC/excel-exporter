"""Excel 配表导出工具完整单元测试与端到端集成测试。"""

from __future__ import annotations

import csv
import io
import os
import shutil
import sys
import tempfile
import unittest

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from exporter.models import ValidationIssue  # noqa: E402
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


if __name__ == "__main__":
    unittest.main()
