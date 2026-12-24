"""Tests for the transport manifest pipeline (P0)."""
from __future__ import annotations

import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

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


if __name__ == "__main__":
    unittest.main()
