"""Build committed reference templates under templates/.

Run once after cloning:
    python3 build_templates.py
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from docx import Document
from docx.shared import Pt

ROOT = Path(__file__).resolve().parent.parent
TPL = ROOT / "templates"

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")

MANIFEST_HEADERS = [
    "运单号", "运输日期", "车牌号码", "司机姓名", "起运地", "目的地",
    "货物名称", "数量(吨)", "单价(元/吨)", "运费(元)", "关联合同",
]

SETTLEMENT_HEADERS = [
    "运单号", "运输日期", "车牌号码", "合同编号", "货物名称",
    "数量(吨)", "结算单价(元/吨)", "结算运费(元)", "备注",
]


def _style(ws, headers: list[str]) -> None:
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def build_xlsx(name: str, headers: list[str]) -> None:
    wb = Workbook()
    _style(wb.active, headers)
    wb.save(TPL / name)


def build_contract_docx() -> None:
    doc = Document()
    doc.add_heading("{{contract_type}}（{{contract_no}}）", level=1)

    p = doc.add_paragraph()
    p.add_run("卖方：").bold = True
    p.add_run("{{seller}}")
    p = doc.add_paragraph()
    p.add_run("买方：").bold = True
    p.add_run("{{buyer}}")

    doc.add_heading("一、货物明细", level=2)
    table = doc.add_table(rows=2, cols=4)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "货物名称"
    hdr[1].text = "数量"
    hdr[2].text = "单价"
    hdr[3].text = "总金额"
    row = table.rows[1].cells
    row[0].text = "{{commodity}}"
    row[1].text = "{{quantity}}"
    row[2].text = "{{unit_price}}"
    row[3].text = "{{amount}}"

    doc.add_heading("二、交货安排", level=2)
    doc.add_paragraph("交货地点：{{delivery_location}}")
    doc.add_paragraph("交货时间：{{delivery_date}}")
    doc.add_paragraph("质量标准：{{quality_standard}}")
    doc.add_paragraph("验收方式：{{acceptance_method}}")

    doc.add_heading("三、付款方式", level=2)
    doc.add_paragraph("{{payment_terms}}")

    doc.add_heading("四、其他约定", level=2)
    doc.add_paragraph("合同期限：{{valid_period}}")
    doc.add_paragraph("备注：{{remark}}")

    doc.add_paragraph("")
    doc.add_paragraph("卖方（盖章）：________________    买方（盖章）：________________")
    doc.save(TPL / "contract.docx")


def main() -> None:
    TPL.mkdir(parents=True, exist_ok=True)
    build_xlsx("transport_manifest.xlsx", MANIFEST_HEADERS)
    build_xlsx("settlement.xlsx", SETTLEMENT_HEADERS)
    build_contract_docx()
    print(f"模板已生成到 {TPL}")


if __name__ == "__main__":
    main()
