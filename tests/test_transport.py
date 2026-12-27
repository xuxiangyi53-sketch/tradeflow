"""Tests for the transport manifest pipeline (P0)."""
from __future__ import annotations

import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from fixtures.build_fixtures import build  # noqa: E402
from generate_manifest import build_manifest  # noqa: E402
from normalize_data import normalize_records  # noqa: E402
from read_excel import load_records  # noqa: E402
from tf_common import (  # noqa: E402
    ISSUE_ABNORMAL_QTY,
    ISSUE_AMOUNT_MISMATCH,
    ISSUE_CONFLICT,
    ISSUE_DUPLICATE,
    ISSUE_MISSING,
    ISSUE_DATE_OUT_OF_PERIOD,
)
from validate_transport import validate  # noqa: E402


class TransportPipelineTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.fx = build(cls.tmp / "fixtures")
        _, raw = load_records(cls.fx["records"])
        cls.records = normalize_records(raw)

    def test_header_mapping(self) -> None:
        headers, records = load_records(self.fx["records"])
        self.assertGreater(len(records), 0)
        self.assertIn("运单号", headers)

    def test_normalize_decimal_and_date(self) -> None:
        rec = self.records[0]
        self.assertEqual(rec["quantity"], Decimal("32.5"))
        self.assertEqual(rec["unit_price"], Decimal("80"))
        self.assertEqual(rec["transport_date"], "2026-12-01")
        self.assertEqual(rec["plate_no"], "湘A10001")

    def test_validation_flags_all_issue_types(self) -> None:
        _, second_raw = load_records(self.fx["records_second"])
        issues = validate(
            self.records,
            period_start="2026-12-01",
            period_end="2026-12-31",
            other_records=normalize_records(second_raw),
        )
        by_cat: dict[str, list[str]] = {}
        for it in issues:
            by_cat.setdefault(it["category"], []).append(it["message"])

        self.assertTrue(any("WB-001" in m for m in by_cat[ISSUE_DUPLICATE]))
        self.assertTrue(any("quantity" in it["field"] for it in issues if it["category"] == ISSUE_MISSING))
        self.assertTrue(any("非正数" in m for m in by_cat[ISSUE_ABNORMAL_QTY]))
        self.assertTrue(any("不符" in m for m in by_cat[ISSUE_AMOUNT_MISMATCH]))
        self.assertTrue(any("早于" in m for m in by_cat[ISSUE_DATE_OUT_OF_PERIOD]))
        self.assertTrue(any("WB-003" in m for m in by_cat[ISSUE_CONFLICT]))

    def test_manifest_build_blocks_errors_and_keeps_traceability(self) -> None:
        outdir = self.tmp / "manifest_out"
        result = build_manifest(
            self.fx["records"], outdir, other_path=self.fx["records_second"],
            period_start="2026-12-01", period_end="2026-12-31",
        )
        summary = result["summary"]
        self.assertEqual(summary["record_count"], 10)
        self.assertEqual(summary["valid_count"], 3)
        self.assertEqual(summary["blocked_count"], 7)

        agg = summary["aggregate"]
        self.assertEqual(agg["total_qty"], Decimal("179.0"))
        self.assertEqual(agg["total_freight"], Decimal("14740.00"))

        for key in ("manifest", "report", "cleaned", "raw_copy"):
            self.assertTrue(Path(result[key]).exists(), key)

    def test_manifest_does_not_touch_raw_copy(self) -> None:
        outdir = self.tmp / "manifest_out2"
        result = build_manifest(self.fx["records"], outdir)
        self.assertTrue(Path(result["raw_copy"]).exists())

    @staticmethod
    def _write_alias_workbook(path: Path, sheets: list[list[list]]) -> None:
        wb = Workbook()
        wb.remove(wb.active)
        for rows in sheets:
            ws = wb.create_sheet(title="路线")
            for row in rows:
                ws.append(row)
        wb.save(path)

    def test_multi_sheet_alias_header_and_summary_skip(self) -> None:
        path = self.tmp / "alias.xlsx"
        header = ["承运日期", "承运车辆牌照号", "货物名称", "起运地", "到达地",
                  "数量(吨)", "单价(元/吨)", "运费金额(元)"]
        row1 = ["2026-11-05", "湘A10001", "煤炭", "腾庆", "白水", 32.5, 168, 5460]
        row2 = ["2026-11-06", "湘A10002", "煤炭", "河边矿", "白水", 30.0, 168, 5040]
        total = ["合计", None, None, None, None, 62.5, None, 10500]
        self._write_alias_workbook(path, [
            [["结算清单（标题行）"], header, row1],
            [["另一条路线"], header, row2, total],
        ])
        headers, records = load_records(path)
        self.assertEqual(len(records), 2)
        rec = records[0]
        self.assertEqual(rec["transport_date"], "2026-11-05")
        self.assertEqual(rec["plate_no"], "湘A10001")
        self.assertEqual(rec["commodity"], "煤炭")
        self.assertEqual(rec["origin"], "腾庆")
        self.assertEqual(rec["destination"], "白水")
        self.assertEqual(rec["quantity"], 32.5)

    def test_external_price_and_mileage_are_distinct_fields(self) -> None:
        """台账同时有对外单价与内部运费单价、以及里程列时，三者不得互相覆盖。"""
        path = self.tmp / "external_price.xlsx"
        header = ["序号", "发货日期", "摘要", "发站", "到站", "对外单价", "里程",
                  "驾驶员姓名", "车牌号", "进厂数量（吨）", "运费单价（元/吨）", "应付运费金额（元）"]
        row = [1, "2026.12.01", "精煤", "腾庆", "白水", 158, 490, "张三", "贵B10001", 30.6, 95, 2907]
        self._write_alias_workbook(path, [[
            ["某某运输有限责任公司"], header, row,
        ]])
        _, records = load_records(path)
        self.assertEqual(len(records), 1)
        rec = records[0]
        self.assertEqual(rec["external_unit_price"], 158)
        self.assertEqual(rec["unit_price"], 95)
        self.assertEqual(rec["mileage"], 490)
        self.assertEqual(rec["quantity"], 30.6)

    def test_fallback_cross_file_match_without_waybill(self) -> None:
        local = self.tmp / "fallback_local.xlsx"
        other = self.tmp / "fallback_other.xlsx"
        header = ["承运日期", "承运车辆牌照号", "起运地", "到达地", "数量(吨)"]
        self._write_alias_workbook(local, [[header, ["2026-11-05", "湘A10001", "腾庆", "白水", 32.5]]])
        self._write_alias_workbook(other, [[header, ["2026-11-05", "湘A10001", "腾庆", "白水", 33.0]]])
        _, local_raw = load_records(local)
        _, other_raw = load_records(other)
        issues = validate(
            normalize_records(local_raw),
            period_start="2026-11-01", period_end="2026-11-30",
            other_records=normalize_records(other_raw),
        )
        conflict = [i for i in issues if i["category"] == ISSUE_CONFLICT]
        self.assertEqual(len(conflict), 1)
        self.assertIn("车牌", conflict[0]["message"])


if __name__ == "__main__":
    unittest.main()
