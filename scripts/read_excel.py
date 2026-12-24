"""Read transport workbook and inspect mapped fields.

Library API:
    load_records(path) -> (headers, records)

CLI:
    python3 read_excel.py <input.xlsx>
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from tf_common import read_workbook_rows, map_header


def load_records(path: str | Path) -> Tuple[List[str], List[Dict[str, Any]]]:
    return read_workbook_rows(path)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Inspect a transport Excel file")
    parser.add_argument("input", help="input .xlsx/.csv-style workbook")
    args = parser.parse_args(argv)

    headers, records = load_records(args.input)
    print(f"文件: {args.input}")
    print(f"表头: {headers}")
    mapped = [(h, map_header(h)) for h in headers]
    print("字段映射:")
    for raw, std in mapped:
        print(f"  {raw!r} -> {std}")
    print(f"记录数: {len(records)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
