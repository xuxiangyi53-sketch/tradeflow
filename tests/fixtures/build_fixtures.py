"""Build fully fictional, anonymized fixtures for tests and demos.

No real company, person, plate, or transaction data appears here.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List

from openpyxl import Workbook

HEADERS = [
    "运单号", "运输日期", "车牌号码", "司机姓名", "起运地", "目的地",
    "货物名称", "数量(吨)", "单价(元/吨)", "运费(元)", "关联合同",
]

# Each row mirrors HEADERS order; None means empty cell.
ROWS: List[List[Any]] = [
    ["WB-001", "2026-12-01", "湘A10001", "张某", "新疆A矿", "普洱B煤场", "煤炭", 32.5, 80, 2600.00, "HT-001"],
    ["WB-002", "2026-12-02", "湘A10002", "李某", "新疆A矿", "普洱B煤场", "煤炭", 31.0, 80, 2480.00, "HT-001"],
    ["WB-003", "2026-12-03", "湘A10003", "王某", "新疆A矿", "宁洱C货场", "煤炭", 33.2, 95, 3154.00, "HT-002"],
    ["WB-001", "2026-12-01", "湘A10001", "张某", "新疆A矿", "普洱B煤场", "煤炭", 32.5, 80, 2600.00, "HT-001"],  # duplicate
    ["WB-004", "2026-12-04", "湘A10004", "赵某", "新疆A矿", "普洱B煤场", "煤炭", None, 80, None, "HT-001"],     # missing qty
    ["WB-005", "2026-12-05", "湘A10005", "陈某", "新疆A矿", "普洱B煤场", "煤炭", -5.0, 80, -400.00, "HT-001"],  # negative qty
    ["WB-006", "2026-12-06", "湘A10006", "刘某", "新疆A矿", "普洱B煤场", "煤炭", 30.0, 80, 2500.00, "HT-001"],  # amount mismatch
    ["WB-007", "2026-11-20", "湘A10007", "周某", "新疆A矿", "普洱B煤场", "煤炭", 32.0, 80, 2560.00, "HT-001"],  # out of period
    ["WB-008", "2026-12-07", "湘A10008", "吴某", "新疆A矿", "普洱B煤场", "煤炭", 120.0, 80, 9600.00, "HT-001"], # oversized warning
    ["WB-009", "2026-12-08", "湘A10009", "郑某", "新疆D矿", "墨江E货场", "焦炭", 28.0, 95, 2660.00, "HT-002"],
]

# Second file: WB-003 with a conflicting quantity.
SECOND_ROWS: List[List[Any]] = [
    ["WB-003", "2026-12-03", "湘A10003", "王某", "新疆A矿", "宁洱C货场", "煤炭", 35.0, 95, 3325.00, "HT-002"],
]

RATES: Dict[str, Any] = {
    "HT-001": {"commodity": "煤炭", "unit_price": 80},
    "HT-002": {"commodity": "煤炭", "unit_price": 95},
}

STATEMENT: Dict[str, Any] = {
    "period_start": "2026-12-01",
    "period_end": "2026-12-31",
    "paid_amount": 50000,
    "invoiced_amount": 50000,
}

CONTRACT_BRIEF: Dict[str, Any] = {
    "contract_type": "煤炭采购合同",
    "contract_no": "HT-2026-001",
    "seller": "A贸易有限公司",
    "buyer": "B能源有限公司",
    "commodity": "动力煤",
    "quantity": "20000",
    "unit_price": "600",
    "delivery_location": "普洱B煤场",
    "delivery_date": "2026年12月31日前",
    "quality_standard": "发热量≥5500大卡",
    "acceptance_method": "到场过磅化验验收",
    "payment_terms": "货到验收合格后30日内付款",
    "valid_period": "2026-01-01 至 2026-12-31",
    "remark": "",
}

CONTRACT_BRIEF_MISSING: Dict[str, Any] = {
    "contract_type": "煤炭采购合同",
    "seller": "A贸易有限公司",
    "buyer": "B能源有限公司",
    "commodity": "动力煤",
    "quantity": "20000",
    "unit_price": "600",
    # delivery_location, delivery_date, quality_standard, acceptance_method, payment_terms missing
}


def _write_xlsx(path: Path, headers: List[str], rows: List[List[Any]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def build(fixture_dir: str | Path) -> Dict[str, str]:
    out = Path(fixture_dir)
    out.mkdir(parents=True, exist_ok=True)
    _write_xlsx(out / "raw_records.xlsx", HEADERS, ROWS)
    _write_xlsx(out / "raw_records_second.xlsx", HEADERS, SECOND_ROWS)
    (out / "rates.json").write_text(json.dumps(RATES, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "statement.json").write_text(json.dumps(STATEMENT, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "contract_brief.json").write_text(json.dumps(CONTRACT_BRIEF, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "contract_brief_missing.json").write_text(
        json.dumps(CONTRACT_BRIEF_MISSING, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "records": str(out / "raw_records.xlsx"),
        "records_second": str(out / "raw_records_second.xlsx"),
        "rates": str(out / "rates.json"),
        "statement": str(out / "statement.json"),
        "brief": str(out / "contract_brief.json"),
        "brief_missing": str(out / "contract_brief_missing.json"),
    }


if __name__ == "__main__":
    paths = build(Path(__file__).resolve().parent)
    for k, v in paths.items():
        print(f"{k}: {v}")
