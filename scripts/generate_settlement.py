"""Freight settlement and reconciliation.

Reads transport records + agreed contract rates + payment/invoice statement,
computes payable deterministically, and reports differences.

CLI:
    python3 generate_settlement.py --records records.xlsx \
        --rates rates.json --statement statement.json --outdir output
"""
from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from calculate_freight import attach_computed_freight
from normalize_data import normalize_records
from read_excel import load_records
from tf_common import ensure_dir, money

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")

DETAIL_COLUMNS = [
    ("waybill_no", "运单号"),
    ("transport_date", "运输日期"),
    ("plate_no", "车牌号码"),
    ("contract_no", "合同编号"),
    ("commodity", "货物名称"),
    ("quantity", "数量(吨)"),
    ("unit_price", "结算单价(元/吨)"),
    ("computed_freight", "结算运费(元)"),
    ("note", "备注"),
]


def _style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def load_rates(path: str | Path) -> Dict[str, Decimal]:
    """Load contract_no -> agreed unit price from a JSON file."""
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    rates: Dict[str, Decimal] = {}
    for contract_no, info in data.items():
        price = info["unit_price"] if isinstance(info, dict) else info
        rates[contract_no.upper()] = Decimal(str(price))
    return rates


def load_statement(path: str | Path) -> Dict[str, Any]:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    data["paid_amount"] = Decimal(str(data.get("paid_amount", 0)))
    data["invoiced_amount"] = Decimal(str(data.get("invoiced_amount", 0)))
    return data


def build_settlement(records_path: str | Path, rates: Dict[str, Decimal],
                    statement: Dict[str, Any], outdir: str | Path,
                    settlement_name: str = "运输结算单.xlsx",
                    report_name: str = "结算差异报告.xlsx") -> Dict[str, Any]:
    out = ensure_dir(outdir)
    _, raw_records = load_records(records_path)
    records = normalize_records(raw_records)

    rate_map: Dict[str, Decimal] = {}
    for rec in records:
        contract = rec.get("contract_no") or ""
        if contract in rates:
            rate_map[contract] = rates[contract]
    records = attach_computed_freight(records, rate_map)

    unpriced: List[Dict[str, Any]] = []
    priced: List[Dict[str, Any]] = []
    for rec in records:
        rec["unit_price"] = rate_map.get(rec.get("contract_no") or "")
        rec["note"] = ""
        if rec.get("computed_freight") is None:
            rec["note"] = "缺少合同结算单价，待人工确认"
            unpriced.append(rec)
        else:
            priced.append(rec)

    total_qty = sum((r["quantity"] for r in priced if r.get("quantity")), Decimal("0"))
    payable = money(sum((r["computed_freight"] for r in priced), Decimal("0")))
    paid = money(Decimal(str(statement["paid_amount"])))
    invoiced = money(Decimal(str(statement["invoiced_amount"])))
    outstanding = money(payable - paid)

    differences: List[Dict[str, str]] = []
    if unpriced:
        differences.append({"类型": "缺少结算单价", "说明": f"{len(unpriced)} 条记录缺少合同单价，未计入应付金额"})
    if paid > payable:
        differences.append({"类型": "超付", "说明": f"已付 {paid} 元超过应付 {payable} 元，差额 {money(paid - payable)} 元"})
    if invoiced > payable:
        differences.append({"类型": "超开票", "说明": f"已开票 {invoiced} 元超过应付 {payable} 元，需核实"})
    if outstanding < 0:
        status = "超付待核实"
    elif outstanding == 0:
        status = "已结清"
    else:
        status = "待人工核对"

    # Settlement workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "结算明细"
    ws.append([label for _, label in DETAIL_COLUMNS])
    _style_header(ws, len(DETAIL_COLUMNS))
    for rec in priced + unpriced:
        ws.append([rec.get(f) for f, _ in DETAIL_COLUMNS])

    ws2 = wb.create_sheet("结算汇总")
    ws2.append(["项目", "数据"])
    _style_header(ws2, 2)
    ws2.append(["结算周期", f"{statement.get('period_start', '')} ~ {statement.get('period_end', '')}"])
    ws2.append(["运输总量(吨)", total_qty])
    ws2.append(["应付金额(元)", payable])
    ws2.append(["已付金额(元)", paid])
    ws2.append(["已开票金额(元)", invoiced])
    ws2.append(["待结算金额(元)", outstanding])
    ws2.append(["结算状态", status])
    wb.save(out / settlement_name)

    # Difference report workbook
    rwb = Workbook()
    rws = rwb.active
    rws.title = "差异与待办"
    rws.append(["类型", "说明"])
    _style_header(rws, 2)
    for d in differences:
        rws.append([d["类型"], d["说明"]])
    if not differences:
        rws.append(["无", "未发现金额差异，仍需人工复核后再对外确认"])
    rwb.save(out / report_name)

    return {
        "settlement": str(out / settlement_name),
        "report": str(out / report_name),
        "summary": {
            "total_qty": total_qty,
            "payable": payable,
            "paid": paid,
            "invoiced": invoiced,
            "outstanding": outstanding,
            "status": status,
            "priced_count": len(priced),
            "unpriced_count": len(unpriced),
            "differences": differences,
        },
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate freight settlement + difference report")
    parser.add_argument("--records", required=True)
    parser.add_argument("--rates", required=True, help="contract rate JSON")
    parser.add_argument("--statement", required=True, help="payment/invoice statement JSON")
    parser.add_argument("--outdir", required=True)
    args = parser.parse_args(argv)

    result = build_settlement(args.records, load_rates(args.rates),
                              load_statement(args.statement), args.outdir)
    s = result["summary"]
    print(f"结算单: {result['settlement']}")
    print(f"应付 {s['payable']} 元 / 已付 {s['paid']} 元 / 待结算 {s['outstanding']} 元 / 状态: {s['status']}")
    print(f"差异报告: {result['report']}（待确认单价 {s['unpriced_count']} 条）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
