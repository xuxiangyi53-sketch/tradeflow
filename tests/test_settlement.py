"""Tests for the freight settlement module (P1)."""
from __future__ import annotations

import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from fixtures.build_fixtures import build  # noqa: E402
from generate_settlement import build_settlement, load_rates, load_statement, parse_statement  # noqa: E402


class SettlementTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.fx = build(cls.tmp / "fixtures")

    def _settle(self, statement: dict, other: bool = True):
        rates = load_rates(self.fx["rates"])
        return build_settlement(
            self.fx["records"], rates, statement, self.tmp / "settle_out",
            other_path=self.fx["records_second"] if other else None,
        )

    def test_cross_file_scope_completed(self) -> None:
        statement = load_statement(self.fx["statement"])
        s = self._settle(statement)["summary"]
        self.assertEqual(s["validation_scope"], "cross_file")
        self.assertEqual(s["cross_file_check"], "completed")

    def test_single_file_scope_warns_not_verified(self) -> None:
        statement = load_statement(self.fx["statement"])
        s = self._settle(statement, other=False)["summary"]
        self.assertEqual(s["validation_scope"], "single_file")
        self.assertEqual(s["cross_file_check"], "not_requested")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("核验范围", kinds)
        # Without the second file the conflict record WB-003 is not detectable.
        self.assertNotIn("WB-003", {e["waybill_no"] for e in s["excluded"]})

    def test_excluded_records_carry_traceability(self) -> None:
        statement = load_statement(self.fx["statement"])
        s = self._settle(statement)["summary"]
        for entry in s["excluded"]:
            self.assertIsNotNone(entry["source_file"])
            self.assertTrue(entry["source_file"].endswith(".xlsx"))
            self.assertIsNotNone(entry["source_sheet"])
            self.assertIsInstance(entry["source_row"], int)
            self.assertTrue(entry["note"].strip(), entry)

    def test_payable_excludes_dirty_records(self) -> None:
        """Clean-record baseline: only WB-002/008/009 count toward payable."""
        statement = load_statement(self.fx["statement"])
        result = self._settle(statement)
        s = result["summary"]

        # Clean payable baseline: 2,480 + 9,600 + 2,660 = 14,740.00
        self.assertEqual(s["payable"], Decimal("14740.00"))
        self.assertEqual(s["priced_count"], 3)
        self.assertEqual(s["excluded_count"], 7)

        priced_waybills = {"WB-002", "WB-008", "WB-009"}
        excluded_waybills = {e["waybill_no"] for e in s["excluded"]}
        self.assertEqual(priced_waybills, {"WB-002", "WB-008", "WB-009"})
        # Duplicate, conflict, missing qty, negative, amount mismatch,
        # out-of-period records must not enter payable.
        self.assertIn("WB-001", excluded_waybills)   # duplicate
        self.assertIn("WB-003", excluded_waybills)   # cross-file conflict
        self.assertIn("WB-004", excluded_waybills)  # missing quantity
        self.assertIn("WB-005", excluded_waybills)   # negative quantity
        self.assertIn("WB-006", excluded_waybills)  # amount mismatch
        self.assertIn("WB-007", excluded_waybills)  # out of period

        # Every excluded record keeps a traceable reason; no silent drop.
        for entry in s["excluded"]:
            self.assertTrue(entry["note"].strip(), entry)

        # Overload warning (WB-008, 120t) is warning-level and stays recordable.
        self.assertNotIn("WB-008", excluded_waybills)

        self.assertTrue(Path(result["settlement"]).exists())
        self.assertTrue(Path(result["report"]).exists())

    def test_paid_status_and_outstanding(self) -> None:
        statement = load_statement(self.fx["statement"])  # paid 50000
        result = self._settle(statement)
        s = result["summary"]
        self.assertEqual(s["paid"], Decimal("50000"))
        self.assertEqual(s["paid_status"], "ok")
        self.assertEqual(s["outstanding"], Decimal("-35260.00"))
        self.assertEqual(s["status"], "超付待核实")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("超付", kinds)

    def test_balanced_settlement_status(self) -> None:
        statement = parse_statement({
            "period_start": "2026-12-01", "period_end": "2026-12-31",
            "paid_amount": 14740, "invoiced_amount": 14740,
        })
        result = self._settle(statement)
        s = result["summary"]
        self.assertEqual(s["payable"], Decimal("14740.00"))
        self.assertEqual(s["status"], "已结清")
        self.assertEqual(s["outstanding"], Decimal("0.00"))

    def test_missing_paid_amount_is_not_zero(self) -> None:
        statement = parse_statement({"period_start": "2026-12-01", "period_end": "2026-12-31", "invoiced_amount": 1000})
        s = self._settle(statement)["summary"]
        self.assertIsNone(s["paid"])
        self.assertEqual(s["paid_status"], "missing")
        self.assertIsNone(s["outstanding"])
        self.assertEqual(s["status"], "待人工核对")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("付款金额缺失", kinds)
        # Payable itself is still computed from valid transport records.
        self.assertEqual(s["payable"], Decimal("14740.00"))

    def test_missing_invoiced_amount_is_not_zero(self) -> None:
        statement = parse_statement({"period_start": "2026-12-01", "period_end": "2026-12-31", "paid_amount": 1000})
        s = self._settle(statement)["summary"]
        self.assertIsNone(s["invoiced"])
        self.assertEqual(s["invoiced_status"], "missing")
        self.assertEqual(s["status"], "待人工核对")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("开票金额缺失", kinds)

    def test_both_amounts_missing(self) -> None:
        statement = parse_statement({"period_start": "2026-12-01", "period_end": "2026-12-31"})
        s = self._settle(statement)["summary"]
        self.assertEqual(s["paid_status"], "missing")
        self.assertEqual(s["invoiced_status"], "missing")
        self.assertIsNone(s["outstanding"])
        self.assertEqual(s["status"], "待人工核对")

    def test_explicit_zero_is_valid_amount(self) -> None:
        statement = parse_statement({"period_start": "2026-12-01", "period_end": "2026-12-31", "paid_amount": 0, "invoiced_amount": 0})
        s = self._settle(statement)["summary"]
        self.assertEqual(s["paid_status"], "ok")
        self.assertEqual(s["paid"], Decimal("0"))
        self.assertEqual(s["invoiced_status"], "ok")
        self.assertEqual(s["outstanding"], Decimal("14740.00"))

    def test_invalid_amount_is_not_zero(self) -> None:
        statement = parse_statement({"period_start": "2026-12-01", "period_end": "2026-12-31", "paid_amount": "abc", "invoiced_amount": 0})
        s = self._settle(statement)["summary"]
        self.assertIsNone(s["paid"])
        self.assertEqual(s["paid_status"], "invalid")
        self.assertIsNone(s["outstanding"])
        self.assertEqual(s["status"], "待人工核对")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("付款金额解析失败", kinds)


if __name__ == "__main__":
    unittest.main()
