"""Unified audit report: trace every task to inputs, rules, issues, outputs.

Library API:
    write_audit_report(entries, out_path) -> Path

Each entry::

    {
      "module": "运输清单",
      "inputs": ["raw.xlsx"],
      "rules": ["运单号去重", "必填字段校验"],
      "issues": [...issue dicts],
      "outputs": ["运输清单.xlsx", "异常核对报告.xlsx"],
      "manual_items": ["补录运单 WT-009 数量"],
    }
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

from tf_common import ISSUE_LABELS, ensure_dir


def _format_issue(it: Dict[str, Any]) -> str:
    label = ISSUE_LABELS.get(it["category"], it["category"])
    return f"- [行{it['row']}][{label}] {it['message']}"


def write_audit_report(entries: List[Dict[str, Any]], out_path: str | Path) -> Path:
    out = ensure_dir(Path(out_path).parent)
    path = Path(out_path)
    lines: List[str] = [
        "# TradeFlow 业务处理审核报告",
        "",
        f"生成时间：{datetime.now().isoformat(timespec='seconds')}",
        "",
        "> 本报告由确定性脚本生成；所有金额由程序计算，原始数据未被静默修改。正式业务文件须经人工审核。",
        "",
    ]
    for entry in entries:
        lines += [
            f"## {entry['module']}",
            "",
            f"- **输入文件**：{', '.join(entry.get('inputs', [])) or '（无）'}",
            f"- **使用规则**：{', '.join(entry.get('rules', [])) or '（无）'}",
            f"- **输出文件**：{', '.join(entry.get('outputs', [])) or '（无）'}",
            "",
            "### 异常与问题",
            "",
        ]
        issues = entry.get("issues", [])
        lines += [_format_issue(it) for it in issues] or ["- 未发现规则层面的异常"]
        lines += ["", "### 待人工确认事项", ""]
        lines += [f"- {item}" for item in entry.get("manual_items", [])] or ["- 无"]
        lines.append("")

    path.write_text("\n".join(lines), encoding="utf-8")
    return path
