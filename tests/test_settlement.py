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
from generate_settlement import build_settlement, load_rates, load_statement  # noqa: E402


class SettlementTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.fx = build(cls.tmp / "fixtures")

    def test_settlement_payable_and_status(self) -> None:
        rates = load_rates(self.fx["rates"])
        statement = load_statement(self.fx["statement"])
        result = build_settlement(self.fx["records"], rates, statement,
                                  self.tmp / "settle_out")
        s = result["summary"]

        # One record lacks a parseable quantity -> unpriced.
        self.assertEqual(s["unpriced_count"], 1)
        # Deterministic payable over priced records: 27,654.00
        self.assertEqual(s["payable"], Decimal("27654.00"))
        self.assertEqual(s["paid"], Decimal("50000"))
        self.assertEqual(s["outstanding"], Decimal("-22346.00"))
        self.assertEqual(s["status"], "超付待核实")
        kinds = [d["类型"] for d in s["differences"]]
        self.assertIn("超付", kinds)

        self.assertTrue(Path(result["settlement"]).exists())
        self.assertTrue(Path(result["report"]).exists())

    def test_balanced_settlement_status(self) -> None:
        rates = load_rates(self.fx["rates"])
        statement = {
            "period_start": "2026-12-01", "period_end": "2026-12-31",
            "paid_amount": 27654, "invoiced_amount": 27654,
        }
        result = build_settlement(self.fx["records"], rates, statement,
                                  self.tmp / "settle_balanced")
        self.assertEqual(result["summary"]["status"], "已结清")
        self.assertEqual(result["summary"]["outstanding"], Decimal("0.00"))


if __name__ == "__main__":
    unittest.main()
