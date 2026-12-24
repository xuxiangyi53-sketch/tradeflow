"""End-to-end transport manifest builder.

Pipeline: read workbook -> normalize -> validate -> compute freight ->
export formal manifest + anomaly report + traceability copies.

CLI:
    python3 generate_manifest.py --input raw.xlsx --outdir output \
        [--other other.xlsx] [--period-start 2026-12-01] \
        [--period-end 2026-12-31]
"""
from __future__ import annotations

import argparse
import shutil
import sys
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from calculate_freight import aggregate, attach_computed_freight
from normalize_data import normalize_records
from read_excel import load_records
from tf_common import (
    ISSUE_LABELS,
    ISSUE_MISSING,
    ISSUE_DUPLICATE,
    ISSUE_AMOUNT_MISMATCH,
    ISSUE_MANUAL,
    ISSUE_ABNORMAL_QTY,
    ISSUE_DATE_OUT_OF_PERIOD,
    ISSUE_CONFLICT,
    ensure_dir,
)

MANIFEST_COLUMNS = [
    ("waybill_no", "运单号"),
    ("transport_date", "运输日期"),
    ("plate_no", "车牌号码"),
    ("driver_name", "司机姓名"),
    ("origin", "起运地"),
    ("destination", "目的地"),
    ("commodity", "货物名称"),
    ("quantity", "数量(吨)"),
    ("unit_price", "单价(元/吨)"),
    ("computed_freight", "运费(元)"),
    ("contract_no", "关联合同"),
]

REPORT_SHEETS = [
    (ISSUE_MISSING, "缺失字段"),
    (ISSUE_DUPLICATE, "重复记录"),
    (ISSUE_AMOUNT_MISMATCH, "金额差异"),
    (ISSUE_MANUAL, "待人工确认"),
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def _style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def _write_manifest(records: List[Dict[str, Any]], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "运输清单"
    ws.append([label for _, label in MANIFEST_COLUMNS])
    _style_header(ws, len(MANIFEST_COLUMNS))
    for rec in records:
        ws.append([rec.get(field) for field, _ in MANIFEST_COLUMNS])
    wb.save(path)


def _write_report(issues: List[Dict[str, Any]], summary: Dict[str, Any],
                  path: Path) -> None:
    wb = Workbook()
    first = True
    by_cat: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for it in issues:
        by_cat[it["category"]].append(it)

    for category, title in REPORT_SHEETS:
        ws = wb.active if first else wb.create_sheet(title)
        if first:
            ws.title = title
            first = False
        ws.append(["行号", "字段", "问题说明", "级别"])
        _style_header(ws, 4)
        for it in by_cat.get(category, []):
            ws.append([it["row"], it["field"], it["message"], it["severity"]])

    ws = wb.create_sheet("汇总")
    ws.append(["指标", "值"])
    _style_header(ws, 2)
    ws.append(["记录总数", summary["record_count"]])
    ws.append(["进入正式清单", summary["valid_count"]])
    ws.append(["被拦截记录", summary["blocked_count"]])
    ws.append(["问题总数", len(issues)])
    for category, label in ISSUE_LABELS.items():
        ws.append([label, len(by_cat.get(category, []))])
    wb.save(path)


def build_manifest(input_path: str | Path, outdir: str | Path,
                   other_path: Optional[str | Path] = None,
                   period_start: Optional[str] = None,
                   period_end: Optional[str] = None,
                   manifest_name: str = "运输清单.xlsx",
                   report_name: str = "异常核对报告.xlsx") -> Dict[str, Any]:
    from validate_transport import validate

    out = ensure_dir(outdir)
    headers, raw_records = load_records(input_path)
    records = normalize_records(raw_records)

    other_records = None
    if other_path:
        _, other_raw = load_records(other_path)
        other_records = normalize_records(other_raw)

    issues = validate(records, period_start=period_start, period_end=period_end,
                      other_records=other_records)
    records = attach_computed_freight(records)

    blocked_rows = {it["row"] for it in issues if it["severity"] == "error"}
    valid = [r for r in records if r["_row"] not in blocked_rows]
    blocked = [r for r in records if r["_row"] in blocked_rows]

    agg = aggregate(valid)
    summary = {
        "record_count": len(records),
        "valid_count": len(valid),
        "blocked_count": len(blocked),
        "issues": issues,
        "aggregate": agg,
    }

    manifest_path = out / manifest_name
    report_path = out / report_name
    _write_manifest(valid, manifest_path)
    _write_report(issues, summary, report_path)

    # Traceability copies: raw input + cleaned intermediate.
    raw_copy = out / "原始数据_副本.xlsx"
    shutil.copy2(input_path, raw_copy)
    cleaned_path = out / "中间数据_清洗后.xlsx"
    cwb = Workbook()
    cws = cwb.active
    cws.title = "清洗后记录"
    cws.append([f for f, _ in MANIFEST_COLUMNS])
    for rec in records:
        cws.append([rec.get(f) for f, _ in MANIFEST_COLUMNS])
    cwb.save(cleaned_path)

    return {
        "manifest": str(manifest_path),
        "report": str(report_path),
        "cleaned": str(cleaned_path),
        "raw_copy": str(raw_copy),
        "summary": summary,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate transport manifest + anomaly report")
    parser.add_argument("--input", required=True, help="raw transport workbook")
    parser.add_argument("--outdir", required=True, help="output directory")
    parser.add_argument("--other", help="second workbook for cross-file conflict check")
    parser.add_argument("--period-start", help="ISO date, inclusive")
    parser.add_argument("--period-end", help="ISO date, inclusive")
    args = parser.parse_args(argv)

    result = build_manifest(args.input, args.outdir, other_path=args.other,
                            period_start=args.period_start, period_end=args.period_end)
    s = result["summary"]
    print(f"正式清单: {result['manifest']}（{s['valid_count']} 条）")
    print(f"异常报告: {result['report']}（问题 {len(s['issues'])} 条，拦截 {s['blocked_count']} 条）")
    print(f"追溯文件: {result['raw_copy']} / {result['cleaned']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
