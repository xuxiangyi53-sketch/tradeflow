"""Tests for the contract drafting module (P2 scaffold)."""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from fixtures.build_fixtures import build  # noqa: E402
from generate_contract import build_contract, load_brief  # noqa: E402

TEMPLATE = ROOT / "templates" / "contract.docx"


def _all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


class ContractDraftTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.fx = build(cls.tmp / "fixtures")

    def test_complete_brief_is_ready(self) -> None:
        brief = load_brief(self.fx["brief"])
        result = build_contract(brief, TEMPLATE, self.tmp / "contract_ok")
        self.assertTrue(result["ready"])
        self.assertEqual(result["missing"], [])

        doc = Document(result["draft"])
        text = _all_text(doc)
        self.assertIn("A贸易有限公司", text)
        self.assertIn("12000000.00", text)
        self.assertNotIn("{{", text)
        self.assertTrue(Path(result["report"]).exists())

    def test_missing_brief_flags_required_fields(self) -> None:
        brief = load_brief(self.fx["brief_missing"])
        result = build_contract(brief, TEMPLATE, self.tmp / "contract_missing")
        self.assertFalse(result["ready"])
        self.assertEqual(
            set(result["missing"]),
            {"delivery_location", "delivery_date", "quality_standard",
             "acceptance_method", "payment_terms"},
        )
        doc = Document(result["draft"])
        text = _all_text(doc)
        self.assertIn("【待人工确认：交货地点】", text)


if __name__ == "__main__":
    unittest.main()
