"""Deterministic validation for transport records.

Library API:
    validate(records, period_start=None, period_end=None,
             other_records=None, max_single_trip=100) -> list[issue]

All checks are rule-based; the LLM only explains anomalies afterwards.
"""
from __future__ import annotations

from decimal import Decimal
from typing import Any, Dict, List, Optional, Tuple

from tf_common import (
    ISSUE_ABNORMAL_QTY,
    ISSUE_AMOUNT_MISMATCH,
    ISSUE_CONFLICT,
    ISSUE_DATE_OUT_OF_PERIOD,
    ISSUE_DUPLICATE,
    ISSUE_MANUAL,
    ISSUE_MISSING,
    REQUIRED_FIELDS,
    issue,
)

AMOUNT_TOLERANCE = Decimal("0.01")
QTY_ZERO = Decimal("0")


def _missing_fields(rec: Dict[str, Any]) -> List[Tuple[str, str]]:
    missing: List[Tuple[str, str]] = []
    for field in REQUIRED_FIELDS:
        val = rec.get(field)
        if val is None or (isinstance(val, str) and val.strip() == ""):
            missing.append((field, val))
    return missing


def _check_missing(rec: Dict[str, Any], issues: List[Dict[str, Any]]) -> None:
    for field, _ in _missing_fields(rec):
        issues.append(issue(
            rec["_row"], ISSUE_MISSING, field,
            f"必填字段 {field} 为空，需补充后再进入正式清单",
        ))


def _check_abnormal_qty(rec: Dict[str, Any], issues: List[Dict[str, Any]],
                        max_single_trip: Decimal) -> None:
    qty = rec.get("quantity")
    if qty is None:
        return
    if qty <= QTY_ZERO:
        issues.append(issue(
            rec["_row"], ISSUE_ABNORMAL_QTY, "quantity",
            f"运输数量为 {qty}，非正数，需核实原始凭证",
        ))
    elif qty > max_single_trip:
        issues.append(issue(
            rec["_row"], ISSUE_ABNORMAL_QTY, "quantity",
            f"运输数量 {qty} 吨超过单车合理上限 {max_single_trip} 吨，需人工确认",
            severity="warning",
        ))


def _check_duplicates(records: List[Dict[str, Any]],
                      issues: List[Dict[str, Any]]) -> None:
    by_waybill: Dict[str, List[Dict[str, Any]]] = {}
    by_fallback: Dict[Tuple[Any, ...], List[Dict[str, Any]]] = {}
    for rec in records:
        wb = rec.get("waybill_no") or ""
        if wb:
            by_waybill.setdefault(wb, []).append(rec)
        else:
            key = (rec.get("transport_date"), rec.get("plate_no"),
                   rec.get("origin"), rec.get("destination"),
                   str(rec.get("quantity")))
            by_fallback.setdefault(key, []).append(rec)

    for wb, group in by_waybill.items():
        if len(group) > 1:
            rows = [str(r["_row"]) for r in group]
            for rec in group:
                issues.append(issue(
                    rec["_row"], ISSUE_DUPLICATE, "waybill_no",
                    f"运单号 {wb} 在第 {', '.join(rows)} 行重复出现",
                ))

    for key, group in by_fallback.items():
        if len(group) > 1:
            rows = [str(r["_row"]) for r in group]
            for rec in group:
                issues.append(issue(
                    rec["_row"], ISSUE_DUPLICATE, "waybill_no",
                    f"缺少运单号，按日期+车牌+装卸地+数量判断，第 {', '.join(rows)} 行疑似重复",
                    severity="warning",
                ))


def _check_amount(rec: Dict[str, Any], issues: List[Dict[str, Any]]) -> None:
    qty, price, freight = rec.get("quantity"), rec.get("unit_price"), rec.get("freight")
    if qty is None or price is None or freight is None:
        return
    computed = qty * price
    if abs(freight - computed) > AMOUNT_TOLERANCE:
        issues.append(issue(
            rec["_row"], ISSUE_AMOUNT_MISMATCH, "freight",
            f"运费 {freight} 元与按数量×单价计算的 {computed.quantize(AMOUNT_TOLERANCE)} 元不符",
        ))


def _check_period(rec: Dict[str, Any], issues: List[Dict[str, Any]],
                  period_start: Optional[str], period_end: Optional[str]) -> None:
    d = rec.get("transport_date")
    if not d or not (period_start or period_end):
        return
    if period_start and d < period_start:
        issues.append(issue(
            rec["_row"], ISSUE_DATE_OUT_OF_PERIOD, "transport_date",
            f"运输日期 {d} 早于结算周期起点 {period_start}",
        ))
    if period_end and d > period_end:
        issues.append(issue(
            rec["_row"], ISSUE_DATE_OUT_OF_PERIOD, "transport_date",
            f"运输日期 {d} 晚于结算周期终点 {period_end}",
        ))


def _fallback_key(rec: Dict[str, Any], include_qty: bool = True) -> Tuple[Any, ...]:
    """Match key when no waybill number is available.

    Cross-file comparison excludes quantity: a quantity conflict is exactly
    what we want to detect, so the two sides must still match on identity.
    Intra-file duplicate detection keeps quantity as an extra guard.
    """
    key: Tuple[Any, ...] = (
        rec.get("transport_date"),
        rec.get("plate_no"),
        rec.get("origin"),
        rec.get("destination"),
    )
    if include_qty:
        key = key + (str(rec.get("quantity")),)
    return key


def _check_cross_file(rec: Dict[str, Any],
                      wb_index: Dict[str, Any],
                      fb_index: Dict[Tuple[Any, ...], Any],
                      issues: List[Dict[str, Any]]) -> None:
    wb = rec.get("waybill_no") or ""
    other_qty: Optional[Decimal] = None
    if wb and wb in wb_index:
        other_qty = wb_index[wb]
        label = f"运单 {wb}"
    elif not wb:
        other_qty = fb_index.get(_fallback_key(rec, include_qty=False))
        label = "按车牌+日期+装卸地匹配的记录"
    else:
        return
    if rec.get("quantity") is not None and other_qty is not None and \
            rec["quantity"] != other_qty:
        issues.append(issue(
            rec["_row"], ISSUE_CONFLICT, "quantity",
            f"{label} 在另一文件中数量为 {other_qty} 吨，本文件为 {rec['quantity']} 吨",
        ))


def validate(records: List[Dict[str, Any]],
             period_start: Optional[str] = None,
             period_end: Optional[str] = None,
             other_records: Optional[List[Dict[str, Any]]] = None,
             max_single_trip: Decimal = Decimal("100")) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    other_wb: Dict[str, Any] = {}
    other_fb: Dict[Tuple[Any, ...], Any] = {}
    if other_records:
        for o in other_records:
            wb = o.get("waybill_no") or ""
            if wb:
                other_wb[wb] = o.get("quantity")
            else:
                other_fb[_fallback_key(o, include_qty=False)] = o.get("quantity")

    for rec in records:
        _check_missing(rec, issues)
        _check_abnormal_qty(rec, issues, max_single_trip)
        _check_amount(rec, issues)
        _check_period(rec, issues, period_start, period_end)
        _check_cross_file(rec, other_wb, other_fb, issues)

    _check_duplicates(records, issues)

    # Records that still look ambiguous after rule checks get a manual flag.
    for rec in records:
        if rec.get("transport_date") is None and rec.get("_raw"):
            issues.append(issue(
                rec["_row"], ISSUE_MANUAL, "transport_date",
                "日期无法解析为标准格式，需人工核对原始凭证",
                severity="warning",
            ))
    return issues
