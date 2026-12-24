"""Contract draft assistant.

Consumes a structured brief extracted by the LLM, checks required fields,
fills the DOCX template, and marks every unresolved clause for human review.
This module never signs, sends, or seals a contract.

CLI:
    python3 generate_contract.py --brief brief.json \
        --template templates/contract.docx --outdir output
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.shared import Pt

from tf_common import ensure_dir

# key -> (label, required)
CONTRACT_FIELDS: Dict[str, Tuple[str, bool]] = {
    "contract_type": ("合同类型", True),
    "contract_no": ("合同编号", False),
    "seller": ("卖方", True),
    "buyer": ("买方", True),
    "commodity": ("货物名称", True),
    "quantity": ("数量", True),
    "unit_price": ("单价", True),
    "delivery_location": ("交货地点", True),
    "delivery_date": ("交货时间", True),
    "quality_standard": ("质量标准", True),
    "acceptance_method": ("验收方式", True),
    "payment_terms": ("付款方式", True),
    "valid_period": ("合同期限", False),
    "remark": ("备注", False),
}

REQUIRED = [k for k, (_, req) in CONTRACT_FIELDS.items() if req]


def load_brief(path: str | Path) -> Dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def validate_brief(brief: Dict[str, Any]) -> Tuple[List[str], List[str]]:
    """Return (missing required fields, warnings)."""
    missing: List[str] = []
    warnings: List[str] = []
    for key in REQUIRED:
        val = brief.get(key)
        if val is None or str(val).strip() == "":
            missing.append(key)
    # Cross-check total amount consistency when both sides are present.
    qty, price = brief.get("quantity"), brief.get("unit_price")
    if qty and price:
        try:
            q = Decimal(str(qty))
            p = Decimal(str(price))
            amount = q * p
            declared = brief.get("amount")
            if declared:
                if Decimal(str(declared)) != amount:
                    warnings.append(f"申报总金额 {declared} 与数量×单价 {amount} 不一致")
        except (InvalidOperation, ValueError):
            warnings.append("数量或单价无法解析为数字，总金额未计算")
    return missing, warnings


def _build_mapping(brief: Dict[str, Any], missing: List[str]) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    for key, (label, _) in CONTRACT_FIELDS.items():
        val = brief.get(key)
        if val is not None and str(val).strip() != "":
            mapping[key] = str(val)
        else:
            mapping[key] = f"【待人工确认：{label}】"
    # Deterministic total amount.
    try:
        qty = Decimal(str(brief.get("quantity")))
        price = Decimal(str(brief.get("unit_price")))
        mapping["amount"] = str((qty * price).quantize(Decimal("0.01")))
    except (InvalidOperation, ValueError, TypeError):
        mapping["amount"] = "【待人工确认：总金额】"
    return mapping


def _replace_paragraph(paragraph, mapping: Dict[str, str]) -> None:
    if not any("{{" + k + "}}" in paragraph.text for k in mapping):
        return
    full = paragraph.text
    for key, val in mapping.items():
        full = full.replace("{{" + key + "}}", val)
    if paragraph.runs:
        paragraph.runs[0].text = full
        for run in paragraph.runs[1:]:
            run.text = ""


def fill_template(template_path: str | Path, mapping: Dict[str, str]) -> Document:
    doc = Document(str(template_path))
    for paragraph in doc.paragraphs:
        _replace_paragraph(paragraph, mapping)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _replace_paragraph(paragraph, mapping)
    return doc


def build_contract(brief: Dict[str, Any], template_path: str | Path,
                   outdir: str | Path,
                   draft_name: str = "合同初稿.docx",
                   report_name: str = "合同字段核对报告.docx") -> Dict[str, Any]:
    out = ensure_dir(outdir)
    missing, warnings = validate_brief(brief)
    mapping = _build_mapping(brief, missing)

    doc = fill_template(template_path, mapping)
    draft_path = out / draft_name
    doc.save(draft_path)

    # Field check report
    rdoc = Document()
    rdoc.add_heading("合同字段核对报告", level=1)
    rdoc.add_paragraph(f"生成时间：{datetime.now().isoformat(timespec='seconds')}")
    rdoc.add_heading("已填字段", level=2)
    table = rdoc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "字段"
    table.rows[0].cells[1].text = "内容"
    for key, (label, _) in CONTRACT_FIELDS.items():
        row = table.add_row().cells
        row[0].text = label
        row[1].text = mapping.get(key, "")

    rdoc.add_heading("缺失必填字段", level=2)
    if missing:
        for key in missing:
            rdoc.add_paragraph(f"· {CONTRACT_FIELDS[key][0]}（{key}）", style="List Bullet")
    else:
        rdoc.add_paragraph("无")

    rdoc.add_heading("提示", level=2)
    for w in warnings:
        rdoc.add_paragraph(f"· {w}", style="List Bullet")
    rdoc.add_paragraph("本报告与合同初稿仅为业务整理结果，不构成法律意见；正式签署前须经企业负责人与法务/人工审核。")

    report_path = out / report_name
    rdoc.save(report_path)

    return {
        "draft": str(draft_path),
        "report": str(report_path),
        "missing": missing,
        "warnings": warnings,
        "ready": len(missing) == 0,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate contract draft + field check report")
    parser.add_argument("--brief", required=True)
    parser.add_argument("--template", required=True)
    parser.add_argument("--outdir", required=True)
    args = parser.parse_args(argv)

    result = build_contract(load_brief(args.brief), args.template, args.outdir)
    state = "字段齐全" if result["ready"] else f"缺 {len(result['missing'])} 个必填字段"
    print(f"合同初稿: {result['draft']}（{state}）")
    print(f"核对报告: {result['report']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
