"""Normalize raw workbook records into the standard schema.

Library API:
    normalize_records(records) -> list[dict]

Rules:
- Text fields are stripped; plates are upper-cased.
- Dates become ISO strings; quantities/prices/freight become Decimal.
- Unparseable values stay None and are reported by the validator.
- Original cells remain under ``_raw`` for traceability.
"""
from __future__ import annotations

from decimal import Decimal
from typing import Any, Dict, List, Optional

from tf_common import (
    normalize_date,
    normalize_plate,
    parse_decimal,
)


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_record(raw: Dict[str, Any]) -> Dict[str, Any]:
    rec: Dict[str, Any] = {
        "_row": raw.get("_row"),
        "_source_file": raw.get("_source_file"),
        "_source_sheet": raw.get("_source_sheet"),
        "_raw": raw.get("_raw", {}),
        "waybill_no": _clean_text(raw.get("waybill_no")),
        "transport_date": normalize_date(raw.get("transport_date")),
        "plate_no": normalize_plate(raw.get("plate_no")),
        "driver_name": _clean_text(raw.get("driver_name")),
        "origin": _clean_text(raw.get("origin")),
        "destination": _clean_text(raw.get("destination")),
        "commodity": _clean_text(raw.get("commodity")),
        "quantity": parse_decimal(raw.get("quantity")),
        "unit_price": parse_decimal(raw.get("unit_price")),
        "freight": parse_decimal(raw.get("freight")),
        "contract_no": _clean_text(raw.get("contract_no")).upper(),
    }
    return rec


def normalize_records(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return [normalize_record(r) for r in records]
