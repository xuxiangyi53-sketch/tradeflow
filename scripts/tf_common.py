"""TradeFlow shared utilities.

Deterministic helpers only: header mapping, text normalization,
Decimal parsing, workbook reading. No LLM calls live in this module.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Standard transport record schema
# ---------------------------------------------------------------------------
STANDARD_FIELDS: List[str] = [
    "waybill_no",      # 运单号（首选唯一标识）
    "transport_date", # 运输日期 ISO YYYY-MM-DD
    "plate_no",        # 车牌号码
    "driver_name",     # 司机姓名
    "origin",         # 起运地
    "destination",     # 目的地
    "commodity",       # 货物名称
    "quantity",        # 运输数量（吨）
    "unit_price",      # 单价（元/吨）
    "external_unit_price",  # 对外单价（开票方→委托方，区别于内部运费单价）
    "mileage",         # 里程（公里）
    "freight",         # 运费（元，计算结果）
    "contract_no",     # 关联合同编号
]

# Header alias -> standard field. Keys are normalized (lowercase, stripped,
# non-alnum removed).
_FIELD_ALIASES: Dict[str, str] = {
    "waybillno": "waybill_no",
    "waybill": "waybill_no",
    "waybillnumber": "waybill_no",
    "运单号": "waybill_no",
    "运单编号": "waybill_no",
    "单号": "waybill_no",
    "运单号码": "waybill_no",
    "transportdate": "transport_date",
    "date": "transport_date",
    "shippingdate": "transport_date",
    "运输日期": "transport_date",
    "日期": "transport_date",
    "装车日期": "transport_date",
    "发运日期": "transport_date",
    "承运日期": "transport_date",
    "发货日期": "transport_date",
    "plate": "plate_no",
    "plateno": "plate_no",
    "licenplate": "plate_no",
    "车牌": "plate_no",
    "车牌号": "plate_no",
    "车牌号码": "plate_no",
    "牌照号": "plate_no",
    "承运车辆牌照号": "plate_no",
    "承运车俩牌照号": "plate_no",
    "driver": "driver_name",
    "drivername": "driver_name",
    "司机": "driver_name",
    "司机姓名": "driver_name",
    "驾驶员": "driver_name",
    "驾驶员姓名": "driver_name",
    "origin": "origin",
    "loadingplace": "origin",
    "起运地": "origin",
    "装货地": "origin",
    "出发地": "origin",
    "发站": "origin",
    "destination": "destination",
    "unloadingplace": "destination",
    "目的地": "destination",
    "卸货地": "destination",
    "到站": "destination",
    "到达地": "destination",
    "commodity": "commodity",
    "goods": "commodity",
    "品名": "commodity",
    "货物": "commodity",
    "货物名称": "commodity",
    "煤种": "commodity",
    "quantity": "quantity",
    "qty": "quantity",
    "weight": "quantity",
    "数量": "quantity",
    "运输数量": "quantity",
    "吨数": "quantity",
    "重量": "quantity",
    "发货数量": "quantity",
    "进厂数量": "quantity",
    "unitprice": "unit_price",
    "price": "unit_price",
    "rate": "unit_price",
    "单价": "unit_price",
    "运价": "unit_price",
    "运费单价": "unit_price",
    "对外单价": "external_unit_price",
    "对外运费单价": "external_unit_price",
    "开票单价": "external_unit_price",
    "freight": "freight",
    "freightamount": "freight",
    "运费": "freight",
    "运费金额": "freight",
    "应付运费金额": "freight",
    "里程": "mileage",
    "里程公里": "mileage",
    "公里数": "mileage",
    "contractno": "contract_no",
    "contract": "contract_no",
    "合同编号": "contract_no",
    "关联合同": "contract_no",
    "合同号": "contract_no",
}

# Required fields for a record to enter the formal manifest.
REQUIRED_FIELDS: List[str] = [
    "waybill_no",
    "transport_date",
    "plate_no",
    "origin",
    "destination",
    "commodity",
    "quantity",
]

# Issue categories
ISSUE_MISSING = "missing_field"
ISSUE_DUPLICATE = "duplicate_record"
ISSUE_ABNORMAL_QTY = "abnormal_quantity"
ISSUE_AMOUNT_MISMATCH = "amount_mismatch"
ISSUE_DATE_OUT_OF_PERIOD = "date_out_of_period"
ISSUE_CONFLICT = "cross_file_conflict"
ISSUE_MANUAL = "manual_review"

ISSUE_LABELS: Dict[str, str] = {
    ISSUE_MISSING: "缺失字段",
    ISSUE_DUPLICATE: "重复记录",
    ISSUE_ABNORMAL_QTY: "异常数量",
    ISSUE_AMOUNT_MISMATCH: "金额差异",
    ISSUE_DATE_OUT_OF_PERIOD: "超出结算周期",
    ISSUE_CONFLICT: "跨文件数量冲突",
    ISSUE_MANUAL: "待人工确认",
}


def normalize_header(text: Any) -> str:
    """Normalize a header cell for alias matching."""
    if text is None:
        return ""
    s = str(text).strip().lower()
    s = re.sub(r"[(（][^)）]*[)）]", "", s)  # drop parenthetical units
    s = re.sub(r"[\s_\-/()（）:：#]", "", s)
    return s


def map_header(header: Any) -> Optional[str]:
    """Map a raw header to a standard field name; None if unmapped."""
    return _FIELD_ALIASES.get(normalize_header(header))


def parse_decimal(text: Any) -> Optional[Decimal]:
    """Parse a number written with units/currency/commas. None if absent."""
    if text is None:
        return None
    if isinstance(text, (int, float, Decimal)):
        return Decimal(str(text))
    s = str(text).strip()
    if not s or s in {"-", "—", "/", "未知", "待定"}:
        return None
    s = s.replace(",", "").replace("¥", "").replace("￥", "")
    s = re.sub(r"[吨元/吨\s]", "", s)
    try:
        return Decimal(s)
    except (InvalidOperation, ValueError):
        return None


def parse_quantity(text: Any) -> Optional[Decimal]:
    return parse_decimal(text)


def normalize_date(text: Any) -> Optional[str]:
    """Return ISO YYYY-MM-DD or None."""
    if text is None:
        return None
    if isinstance(text, datetime):
        return text.date().isoformat()
    if isinstance(text, date):
        return text.isoformat()
    s = str(text).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def normalize_plate(text: Any) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", "", str(text).strip()).upper()


def money(value: Decimal) -> Decimal:
    """Quantize to 2 decimal places, half-up."""
    return value.quantize(Decimal("0.01"))


def _header_row_index(rows: List[Tuple[Any, ...]]) -> int:
    """Locate the header row among the first rows.

    Real workbooks often put a title / company / tax-id row above the header.
    The header row is the one whose cells match the most known aliases.
    """
    best_idx, best_score = 0, -1
    for i, row in enumerate(rows[:6]):
        if not row:
            continue
        score = sum(1 for cell in row if map_header(cell))
        if score > best_score:
            best_score, best_idx = score, i
    return best_idx if best_score >= 2 else 0


def read_workbook_rows(path: str | Path) -> tuple[List[str], List[Dict[str, Any]]]:
    """Read every worksheet in the workbook.

    Returns (raw_headers, rows) where each row is a dict with both the
    standard-field keys and a ``_raw`` dict preserving original cell values.
    ``_source_sheet`` records the originating worksheet; ``_row`` is the
    sheet-local row number.
    """
    wb = load_workbook(filename=str(path), data_only=True)
    source_file = Path(path).name
    records: List[Dict[str, Any]] = []
    all_headers: List[str] = []

    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header_idx = _header_row_index(rows)
        headers = [("" if h is None else str(h)) for h in rows[header_idx]]
        mapped = [map_header(h) for h in headers]
        all_headers.extend(headers)
        for idx, raw in enumerate(rows[header_idx + 1:], start=header_idx + 2):
            if raw is None or all(c is None or str(c).strip() == "" for c in raw):
                continue
            record: Dict[str, Any] = {
                "_row": idx,
                "_source_file": source_file,
                "_source_sheet": ws.title,
                "_raw": {},
            }
            for col, header in enumerate(headers):
                val = raw[col] if col < len(raw) else None
                record["_raw"][header] = val
                field = mapped[col]
                if field:
                    record[field] = val
            # Skip summary / total rows and formatted-but-empty rows: a data
            # row must carry at least one identifying standard field (plate,
            # party, commodity, origin or destination). Date/amount-only rows
            # are treated as summaries, not records.
            identifier_fields = ("waybill_no", "plate_no", "driver_name",
                                 "origin", "destination", "commodity")
            if all(
                record.get(f) is None or (isinstance(record.get(f), str) and not record.get(f).strip())
                for f in identifier_fields
            ):
                continue
            records.append(record)
    return all_headers, records


def ensure_dir(path: str | Path) -> Path:
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def issue(row: int, category: str, field: str, message: str,
          severity: str = "error") -> Dict[str, Any]:
    return {
        "row": row,
        "category": category,
        "field": field,
        "message": message,
        "severity": severity,
    }
