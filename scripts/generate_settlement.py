"""Freight settlement and reconciliation.

Reads transport records + agreed contract rates + payment/invoice statement,
computes payable deterministically, and reports differences.

Validation is reused from the transport manifest pipeline: records flagged with
an error-severity issue are blocked from the payable summary and retained in
the excluded list with their reasons.

CLI:
    python3 generate_settlement.py --records records.xlsx \
        --rates rates.json --statement statement.json --outdir output \
        [--other records_second.xlsx]
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from calculate_freight import attach_computed_freight
from normalize_data import normalize_records
from read_excel import load_records
from tf_common import ISSUE_LABELS, ensure_dir, money
from validate_transport import validate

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
    """Load payment/invoice statement from a JSON file."""
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    return parse_statement(data)


def parse_statement(data: Dict[str, Any]) -> Dict[str, Any]:
    """Normalize statement data.

    Money fields are parsed into ``(amount, status)`` pairs where status is
    ``ok`` / ``missing`` / ``invalid``. An explicit zero is a valid amount;
    a missing or unparseable value is never converted to ``Decimal("0")``.
    """
    paid, paid_status = _parse_money(data, "paid_amount")
    invoiced, invoiced_status = _parse_money(data, "invoiced_amount")
    return {
        "period_start": data.get("period_start"),
        "period_end": data.get("period_end"),
        "paid_amount": paid,
        "paid_status": paid_status,
        "invoiced_amount": invoiced,
        "invoiced_status": invoiced_status,
    }


_MISSING_TOKENS = {"", "-", "—", "/", "未知", "待定", "null", "None"}


def _parse_money(data: Dict[str, Any], key: str) -> Tuple[Optional[Decimal], str]:
    """Return ``(amount, status)`` for one money field.

    status: ``ok`` (parsed, explicit 0 included), ``missing`` (absent / null /
    blank token), ``invalid`` (present but unparseable).
    """
    if key not in data or data[key] is None:
        return None, "missing"
    raw = data[key]
    if isinstance(raw, str) and raw.strip() in _MISSING_TOKENS:
        return None, "missing"
    try:
        value = Decimal(str(raw).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return None, "invalid"
    return value, "ok"


def _issue_label(issue: Dict[str, Any]) -> str:
    return f"[{ISSUE_LABELS.get(issue['category'], issue['category'])}] {issue['message']}"


def build_settlement(records_path: str | Path, rates: Dict[str, Decimal],
                    statement: Dict[str, Any], outdir: str | Path,
                    other_path: Optional[str | Path] = None,
                    settlement_name: str = "运输结算单.xlsx",
                    report_name: str = "结算差异报告.xlsx") -> Dict[str, Any]:
    out = ensure_dir(outdir)
    _, raw_records = load_records(records_path)
    records = normalize_records(raw_records)

    other_records: Optional[List[Dict[str, Any]]] = None
    cross_file = other_path is not None
    if other_path:
        _, other_raw = load_records(other_path)
        other_records = normalize_records(other_raw)
    validation_scope = "cross_file" if cross_file else "single_file"
    cross_file_check = "completed" if cross_file else "not_requested"

    # Reuse the manifest pipeline's rule validation (duplicate, missing,
    # abnormal quantity, amount mismatch, out-of-period, cross-file conflict).
    issues = validate(
        records,
        period_start=statement.get("period_start"),
        period_end=statement.get("period_end"),
        other_records=other_records,
    )
    issues_by_row: Dict[int, List[Dict[str, Any]]] = defaultdict(list)
    for issue in issues:
        issues_by_row[issue["row"]].append(issue)
    blocked_rows = {
        row for row, row_issues in issues_by_row.items()
        if any(i["severity"] == "error" for i in row_issues)
    }

    rate_map: Dict[str, Decimal] = {}
    for rec in records:
        contract = rec.get("contract_no") or ""
        if contract in rates:
            rate_map[contract] = rates[contract]
    records = attach_computed_freight(records, rate_map)

    priced: List[Dict[str, Any]] = []
    excluded: List[Dict[str, Any]] = []
    for rec in records:
        row_issues = issues_by_row.get(rec["_row"], [])
        reasons = [_issue_label(i) for i in row_issues]
        if rec["_row"] in blocked_rows:
            rec["note"] = "；".join(reasons) or "校验未通过，禁止计入应付"
            excluded.append(rec)
            continue
        if rec.get("computed_freight") is None:
            rec["note"] = "缺少合同结算单价，待人工确认"
            excluded.append(rec)
            continue
        rec["note"] = "；".join(reasons)  # warnings only; recordable
        priced.append(rec)

    total_qty = sum((r["quantity"] for r in priced if r.get("quantity")), Decimal("0"))
    payable = money(sum((r["computed_freight"] for r in priced), Decimal("0")))

    paid = statement["paid_amount"]
    paid_status = statement["paid_status"]
    invoiced = statement["invoiced_amount"]
    invoiced_status = statement["invoiced_status"]
    amounts_ready = paid_status == "ok" and invoiced_status == "ok"

    outstanding: Optional[Decimal] = money(payable - paid) if paid_status == "ok" else None

    differences: List[Dict[str, str]] = []
    if not cross_file:
        differences.append({
            "类型": "核验范围",
            "说明": "未提供其他运输记录文件，跨文件冲突尚未核验；本结果仅完成单文件校验。",
        })
    if excluded:
        differences.append({
            "类型": "未计入应付记录",
            "说明": f"{len(excluded)} 条记录被拦截或缺单价，未计入应付（详见结算明细备注与差异报告）",
        })
    if paid_status == "missing":
        differences.append({"类型": "付款金额缺失", "说明": "已付金额未提供，不得按 0 处理，付款状态待人工核对"})
    elif paid_status == "invalid":
        differences.append({"类型": "付款金额解析失败", "说明": "已付金额无法解析为数字，付款状态待人工核对"})
    if invoiced_status == "missing":
        differences.append({"类型": "开票金额缺失", "说明": "已开票金额未提供，不得按 0 处理，开票状态待人工核对"})
    elif invoiced_status == "invalid":
        differences.append({"类型": "开票金额解析失败", "说明": "已开票金额无法解析为数字，开票状态待人工核对"})
    if paid_status == "ok" and paid > payable:
        differences.append({"类型": "超付", "说明": f"已付 {paid} 元超过应付 {payable} 元，差额 {money(paid - payable)} 元"})
    if invoiced_status == "ok" and invoiced > payable:
        differences.append({"类型": "超开票", "说明": f"已开票 {invoiced} 元超过应付 {payable} 元，需核实"})

    if not amounts_ready:
        status = "待人工核对"
    elif outstanding is not None and outstanding < 0:
        status = "超付待核实"
    elif outstanding is not None and outstanding == 0:
        status = "已结清"
    else:
        status = "待人工核对"

    # Settlement workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "结算明细"
    ws.append([label for _, label in DETAIL_COLUMNS])
    _style_header(ws, len(DETAIL_COLUMNS))
    for rec in priced + excluded:
        ws.append([rec.get(f) for f, _ in DETAIL_COLUMNS])

    ws2 = wb.create_sheet("结算汇总")
    ws2.append(["项目", "数据"])
    _style_header(ws2, 2)
    ws2.append(["结算周期", f"{statement.get('period_start', '')} ~ {statement.get('period_end', '')}"])
    ws2.append(["核验范围", "跨文件核对" if cross_file else "单文件校验"])
    ws2.append(["跨文件核对", "已完成" if cross_file else "未提供其他文件，待核"])
    ws2.append(["运输总量(吨)", total_qty])
    ws2.append(["应付金额(元)", payable])
    ws2.append(["已付金额(元)", _money_display(paid, paid_status)])
    ws2.append(["已开票金额(元)", _money_display(invoiced, invoiced_status)])
    ws2.append(["待结算金额(元)", _money_display(outstanding, "ok" if outstanding is not None else "missing")])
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
    rws.append([])
    rws.append(["未计入应付记录明细", ""])
    for rec in excluded:
        source = f"{rec.get('_source_file') or '未知文件'}"
        if rec.get("_source_sheet"):
            source += f" / {rec['_source_sheet']}"
        rw = rec.get("waybill_no") or "（无运单号）"
        rws.append([f"{rw}（{source} 行{rec['_row']}）", rec.get("note", "")])
    if not differences and not excluded:
        rws.append(["无", "未发现金额差异，仍需人工复核后再对外确认"])
    rwb.save(out / report_name)

    return {
        "settlement": str(out / settlement_name),
        "report": str(out / report_name),
        "summary": {
            "total_qty": total_qty,
            "payable": payable,
            "paid": paid,
            "paid_status": paid_status,
            "invoiced": invoiced,
            "invoiced_status": invoiced_status,
            "outstanding": outstanding,
            "status": status,
            "validation_scope": validation_scope,
            "cross_file_check": cross_file_check,
            "priced_count": len(priced),
            "excluded_count": len(excluded),
            "excluded": [
                {
                    "waybill_no": rec.get("waybill_no"),
                    "source_file": rec.get("_source_file"),
                    "source_sheet": rec.get("_source_sheet"),
                    "source_row": rec["_row"],
                    "note": rec.get("note", ""),
                }
                for rec in excluded
            ],
            "differences": differences,
        },
    }


def _money_display(value: Optional[Decimal], status: str) -> str:
    if status == "missing":
        return "缺失（待核对）"
    if status == "invalid":
        return "解析失败（待核对）"
    return str(value) if value is not None else "缺失（待核对）"


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate freight settlement + difference report")
    parser.add_argument("--records", required=True)
    parser.add_argument("--rates", required=True, help="contract rate JSON")
    parser.add_argument("--statement", required=True, help="payment/invoice statement JSON")
    parser.add_argument("--outdir", required=True)
    parser.add_argument("--other", help="second workbook for cross-file conflict check")
    args = parser.parse_args(argv)

    result = build_settlement(
        args.records, load_rates(args.rates), load_statement(args.statement),
        args.outdir, other_path=args.other,
    )
    s = result["summary"]
    outstanding = s["outstanding"]
    outstanding_txt = str(outstanding) if outstanding is not None else "待核对"
    print(f"结算单: {result['settlement']}")
    print(f"应付 {s['payable']} 元 / 已付 {_money_display(s['paid'], s['paid_status'])} / "
          f"待结算 {outstanding_txt} 元 / 状态: {s['status']}")
    scope_txt = "跨文件核对" if s["validation_scope"] == "cross_file" else "单文件校验"
    print(f"差异报告: {result['report']}（计入 {s['priced_count']} 条，未计入 {s['excluded_count']} 条，核验范围：{scope_txt}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
