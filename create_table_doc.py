# -*- coding: utf-8 -*-
"""根据表 2-9-2-25 生成可编辑 Word 文档"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_cell_vertical_text(cell):
    """设置单元格文字竖排（从上到下）"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    textDirection = OxmlElement("w:textDirection")
    textDirection.set(qn("w:val"), "tbRl")
    tcPr.append(textDirection)


def set_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    run = p.add_run(text)
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(10.5)
    run.bold = bold


def set_table_borders(table):
    """为表格设置全边框"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)


def main():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    # 表题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("表 2-9-2-25  飞控机电系统状态字 4")
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(12)
    run.bold = True

    # 主表：5 列
    # 列0=分区标签  列1=字段名/位  列2-4=内容
    content_rows = [
        ("信号名", "飞控机电系统状态字 4", "短名", ""),
        ("信号说明", "-", None, None),
        ("类型", "8位串行数据", None, None),
        ("源", "飞控计算机", None, None),
        ("目的", "C波段视距机载链路数据终端", None, None),
        ("符合标准", "RS-422", None, None),
        ("更新速率", "40ms", None, None),
        ("信号范围", "-", None, None),
        ("分辨率", "-", None, None),
        ("精度", "-", None, None),
        ("比例尺", "-", None, None),
        ("比例系数", "-", None, None),
    ]

    bit_rows = [
        ("0（低）", "IMC 机电接口单元 422 输入通信故障  0：正常  1：故障"),
        ("1", "IMC 高压电源管理器输入通信故障  0：正常  1：故障"),
        ("2", "IMC 右机轮速度传感器输入通信故障  0：正常  1：故障"),
        ("3", "IMC 左机轮速度传感器输入通信故障  0：正常  1：故障"),
        ("4", "机电接口单元应急刹车压力传感器输入通信故障  0：正常  1：故障"),
        ("5", "机电接口单元冷气压力传感器输入通信故障  0：正常  1：故障"),
        ("6", "机电接口单元液压压力传感器输入通信故障  0：正常  1：故障"),
        ("7（高）", "备用"),
    ]

    n_content = len(content_rows)
    n_bits = 1 + len(bit_rows)  # 含表头行
    n_note = 1
    total_rows = n_content + n_bits + n_note

    table = doc.add_table(rows=total_rows, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    # 列宽（近似原表比例）
    widths = [Cm(1.2), Cm(2.8), Cm(6.5), Cm(1.5), Cm(3.5)]
    for row in table.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w

    # --- 内容区 ---
    content_start = 0
    content_end = n_content - 1
    label_cell = table.cell(content_start, 0)
    label_cell.merge(table.cell(content_end, 0))
    set_cell_text(label_cell, "内容", align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_vertical_text(label_cell)

    for i, row_data in enumerate(content_rows):
        r = content_start + i
        label, value, extra_label, extra_value = row_data
        set_cell_text(table.cell(r, 1), label, align=WD_ALIGN_PARAGRAPH.CENTER)

        if extra_label is not None:
            set_cell_text(table.cell(r, 2), value)
            set_cell_text(table.cell(r, 3), extra_label, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_cell_text(table.cell(r, 4), extra_value or "")
        else:
            set_cell_text(table.cell(r, 2), value)
            table.cell(r, 2).merge(table.cell(r, 4))

    # --- 互连介质区 ---
    medium_start = n_content
    medium_end = medium_start + n_bits - 1
    medium_label = table.cell(medium_start, 0)
    medium_label.merge(table.cell(medium_end, 0))
    set_cell_text(medium_label, "互连介质", align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_vertical_text(medium_label)

    set_cell_text(table.cell(medium_start, 1), "位", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    hdr = table.cell(medium_start, 2)
    hdr.merge(table.cell(medium_start, 4))
    set_cell_text(hdr, "说明", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    for i, (bit, desc) in enumerate(bit_rows):
        r = medium_start + 1 + i
        set_cell_text(table.cell(r, 1), bit, align=WD_ALIGN_PARAGRAPH.CENTER)
        c = table.cell(r, 2)
        c.merge(table.cell(r, 4))
        set_cell_text(c, desc)

    # --- 附注区 ---
    note_row = medium_end + 1
    set_cell_text(table.cell(note_row, 0), "附注", align=WD_ALIGN_PARAGRAPH.CENTER)
    set_cell_vertical_text(table.cell(note_row, 0))
    note_content = table.cell(note_row, 1)
    note_content.merge(table.cell(note_row, 4))
    set_cell_text(note_content, "备用为 0")

    doc.add_paragraph()

    # 底部签审表
    footer = doc.add_table(rows=4, cols=4)
    footer.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(footer)

    footer_data = [
        ("单位", "源专业", "目标专业", "航电专业"),
        ("总师单位", "-", "-", "-"),
        ("源单位", "-", "-", "-"),
        ("目标单位", "-", "-", "-"),
    ]
    for i, row_data in enumerate(footer_data):
        for j, text in enumerate(row_data):
            align = WD_ALIGN_PARAGRAPH.CENTER
            set_cell_text(footer.rows[i].cells[j], text, bold=(i == 0), align=align)

    out_path = r"d:\doc2xls\表2-9-2-25_飞控机电系统状态字4.docx"
    out_path_ascii = r"d:\doc2xls\table_2-9-2-25_status_word_4.docx"
    doc.save(out_path)
    doc.save(out_path_ascii)
    print(f"已生成: {out_path}")
    print(f"已生成: {out_path_ascii}")


if __name__ == "__main__":
    main()
