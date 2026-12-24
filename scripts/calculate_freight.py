"""Freight calculation and aggregation.

Calculations are deterministic Decimal arithmetic; the LLM never sums money.
"""
from __future__ import annotations

from decimal import Decimal
from typing import Any, Dict, List, Optional

from tf_common import money


def compute_freight(rec: Dict[str, Any],
                     rate: Optional[Decimal] = None) -> Optional[Decimal]:
    """Return computed freight = quantity * unit price.

    ``rate`` overrides the record-level price (used by settlement rules).
    """
    qty = rec.get("quantity")
    price = rate if rate is not None else rec.get("unit_price")
    if qty is None or price is None:
        return None
    return money(qty * price)


def attach_computed_freight(records: List[Dict[str, Any]],
                            rate_map: Optional[Dict[str, Decimal]] = None
                            ) -> List[Dict[str, Any]]:
    """Attach ``computed_freight`` to each record.

    rate_map: contract_no -> agreed unit price. Falls back to record price.
    """
    rate_map = rate_map or {}
    for rec in records:
        rate = rate_map.get(rec.get("contract_no") or "")
        rec["computed_freight"] = compute_freight(rec, rate)
    return records


def aggregate(records: List[Dict[str, Any]]) -> Dict[str, Any]:
    total_qty = Decimal("0")
    total_freight = Decimal("0")
    priced = 0
    by_contract: Dict[str, Dict[str, Any]] = {}
    for rec in records:
        qty = rec.get("quantity")
        freight = rec.get("computed_freight")
        if qty is not None:
            total_qty += qty
        if freight is not None:
            total_freight += freight
            priced += 1
        contract = rec.get("contract_no") or "未关联合同"
        bucket = by_contract.setdefault(contract, {"qty": Decimal("0"), "freight": Decimal("0")})
        if qty is not None:
            bucket["qty"] += qty
        if freight is not None:
            bucket["freight"] += freight
    return {
        "record_count": len(records),
        "priced_count": priced,
        "total_qty": total_qty,
        "total_freight": money(total_freight),
        "by_contract": {
            k: {"qty": v["qty"], "freight": money(v["freight"])}
            for k, v in by_contract.items()
        },
    }
