"""Generate the example workbook and report used by the DataShuttle walkthrough."""
from __future__ import annotations

from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


ROOT = Path(__file__).resolve().parent


def make_workbook() -> None:
    wb = Workbook()
    raw = wb.active
    raw.title = "原始数据"
    raw.sheet_properties.tabColor = "6B7280"
    headers = ["商品名称", "数量", "单价", "折扣率", "金额", "优惠", "实付", "税率", "税额", "价税合计", "开票日期"]
    raw.append(headers)
    raw.append(["打印纸（10箱装）", 10, 100, 0.10, "=B2*C2", "=E2*D2", "=E2-F2", 0.13, "=ROUND(G2*H2,2)", "=G2+I2", date(2026, 10, 15)])
    raw.append(["中性笔（黑色）", 20, 8, 0.05, "=B3*C3", "=E3*D3", "=E3-F3", 0.13, "=ROUND(G3*H3,2)", "=G3+I3", date(2026, 10, 18)])
    header_fill = PatternFill("solid", fgColor="1D4ED8")
    thin = Side(style="thin", color="D1D5DB")
    for col in range(1, len(headers) + 1):
        cell = raw.cell(row=1, column=col)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        raw.column_dimensions[cell.column_letter].width = 17
    raw.row_dimensions[1].height = 24
    for row in (2, 3):
        for col in range(1, 12):
            cell = raw.cell(row=row, column=col)
            cell.font = Font(name="微软雅黑", size=10)
            cell.border = Border(bottom=thin)
        for col in (3, 5, 6, 7, 9, 10):
            raw.cell(row=row, column=col).number_format = '¥#,##0.00'
        raw.cell(row=row, column=4).number_format = "0%"
        raw.cell(row=row, column=8).number_format = "0%"
        raw.cell(row=row, column=11).number_format = "yyyy年m月d日"
    raw.freeze_panes = "A2"

    ref = wb.create_sheet("引用数据")
    ref.sheet_properties.tabColor = "10B981"
    rows = [
        ("数量", "=原始数据!B2", "0"),
        ("单价", "=原始数据!C2", '¥#,##0.00'),
        ("金额", "=原始数据!E2", '¥#,##0.00'),
        ("折扣率", "=原始数据!D2", "0%"),
        ("优惠", "=原始数据!F2", '¥#,##0.00'),
        ("实付", "=原始数据!G2", '¥#,##0.00'),
        ("税率", "=原始数据!H2", "0%"),
        ("税额", "=原始数据!I2", '¥#,##0.00'),
        ("价税合计", "=原始数据!J2", '¥#,##0.00'),
        ("商品名称", "=原始数据!A2", "@"),
        ("开票日期", "=原始数据!K2", "yyyy年m月d日"),
        ("报告期间", "2026年10月", "@"),
    ]
    for r, (name, formula, number_format) in enumerate(rows, start=1):
        ref.cell(row=r, column=1, value=name)
        b = ref.cell(row=r, column=2, value=formula)
        b.number_format = number_format
        ref.cell(row=r, column=1).font = Font(name="微软雅黑", size=10.5)
        b.font = Font(name="微软雅黑", size=10.5)
        ref.cell(row=r, column=1).fill = PatternFill("solid", fgColor="F3F4F6")
    ref.column_dimensions["A"].width = 14
    ref.column_dimensions["B"].width = 22
    ref.freeze_panes = "A1"
    wb.save(ROOT / "示例数据.xlsx")


def set_run_font(run, name="微软雅黑", size=10.5, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def add_body(doc, segments):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.line_spacing = 1.6
    for text, kind in segments:
        run = p.add_run(text)
        if kind == "blank":
            set_run_font(run, size=10.5, color="1D4ED8")
            run.underline = True
        elif kind == "bold":
            set_run_font(run, size=10.5, bold=True)
        else:
            set_run_font(run, size=10.5, color="1F2937")
    return p


def shade_cell(cell, hex_color):
    from docx.oxml import OxmlElement
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def make_report() -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(2.4)

    normal = doc.styles["Normal"]
    normal.font.name = "微软雅黑"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    normal.font.size = Pt(10.5)

    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = header.add_run("数据穿梭 · 示例采购报告")
    set_run_font(run, size=8.5, color="9CA3AF")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(60)
    title.paragraph_format.space_after = Pt(8)
    set_run_font(title.add_run("2026年10月采购结算报告"), size=24, bold=True, color="1E3A8A")
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(26)
    set_run_font(subtitle.add_run("办公用品采购 · 数据联动演示"), size=11, color="6B7280")
    add_body(doc, [("本报告用于演示Word与Excel的数据联动。文中带下划线的空白处将由“数据穿梭”插件插入引用，Excel中的原始数据修改并保存后，在Word中点击“更新数据”，所有引用会一起刷新。", "normal")])
    add_body(doc, [("一、采购摘要", "bold")])
    add_body(doc, [("本次采购的商品为", "normal"), ("______", "blank"), ("，采购数量为", "normal"), ("______", "blank"), ("，单价为", "normal"), ("______", "blank"), ("，金额为", "normal"), ("______", "blank"), ("。", "normal")])
    add_body(doc, [("本次采购的折扣率为", "normal"), ("______", "blank"), ("，优惠金额为", "normal"), ("______", "blank"), ("，实际支付金额为", "normal"), ("______", "blank"), ("。", "normal")])
    add_body(doc, [("本次采购适用税率为", "normal"), ("______", "blank"), ("，税额为", "normal"), ("______", "blank"), ("，价税合计为", "normal"), ("______", "blank"), ("；开票日期为", "normal"), ("______", "blank"), ("。", "normal")])

    doc.add_page_break()
    add_body(doc, [("二、采购明细", "bold")])
    add_body(doc, [("下表列出本报告需要引用的全部数据。请把光标放在表格的空白单元格中，在右侧数据窗格双击对应的数值插入引用。", "normal")])
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    table.autofit = True
    headers = ["数据项", "引用数值", "取数说明"]
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(text)
        set_run_font(run, size=10, bold=True, color="FFFFFF")
        shade_cell(cell, "1D4ED8")
    rows = [
        ("商品名称", "由Excel中的“商品名称”引用"),
        ("数量", "由Excel公式计算"),
        ("单价", "由Excel中的单价引用"),
        ("金额", "数量 × 单价"),
        ("折扣率", "在Excel中设置百分比格式"),
        ("优惠", "金额 × 折扣率"),
        ("实付", "金额 − 优惠"),
        ("税率", "由Excel中的税率引用"),
        ("税额", "实付 × 税率"),
        ("价税合计", "实付 + 税额"),
        ("开票日期", "在Excel中设置日期格式"),
        ("报告期间", "由Excel中的文本引用"),
    ]
    for i, (name, note) in enumerate(rows):
        cells = table.add_row().cells
        for j, text in enumerate((name, "______", note)):
            cells[j].text = ""
            p = cells[j].paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            run = p.add_run(text)
            set_run_font(run, size=9.5, color="1D4ED8" if j == 1 else "1F2937")
            if j == 0:
                shade_cell(cells[j], "F3F4F6")
    for row in table.rows:
        row.cells[0].width = Cm(3.0)
        row.cells[1].width = Cm(4.5)
        row.cells[2].width = Cm(8.5)

    doc.add_page_break()
    add_body(doc, [("三、付款复核与确认", "bold")])
    add_body(doc, [("付款复核：本次实际支付金额为", "normal"), ("______", "blank"), ("。财务经办人应核对采购申请、发票与付款金额是否一致。", "normal")])
    add_body(doc, [("报告期间为", "normal"), ("______", "blank"), ("。如Excel中的数量由10调整为12，金额、优惠、实付、税额和价税合计都会随之变化。", "normal")])
    add_body(doc, [("复核结论：本次采购实付金额", "normal"), ("______", "blank"), ("，价税合计", "normal"), ("______", "blank"), ("，金额核对无误，同意按流程办理付款。", "normal")])
    sign = doc.add_paragraph()
    sign.paragraph_format.space_before = Pt(36)
    sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_run_font(sign.add_run("采购经办人：____________________\n日期：______年____月____日"), size=10.5, color="374151")
    doc.save(ROOT / "示例报告（待插入）.docx")


if __name__ == "__main__":
    make_workbook()
    make_report()
    print("Generated sample workbook and report.")
