# -*- coding: utf-8 -*-
"""将 RS-422 信号定义 Word 文档内容填入 422 子表 .xls 模板。"""

import argparse
import os
import re
import sys

import openpyxl
import xlwt
from docx import Document


DEFAULT_TEMPLATE = r"d:\doc2xls\sample\422sample\422sub-example.xlsx"
DEFAULT_DOCX = r"d:\doc2xls\sample\422sample\表2-9-2-25_飞控机电系统状态字4.docx"
DEFAULT_OUTPUT = r"d:\doc2xls\sample\422sample\表2-9-2-25_飞控机电系统状态字4.xls"

BOOL_TYPE = "布尔"
FAULT_SUFFIX_RE = re.compile(r"\s*0\s*[：:]\s*正常\s*1\s*[：:]\s*故障\s*$")
BIT_RE = re.compile(r"^(\d+)")


def load_template(template_path):
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    sheet_name = ws.title
    wb.close()
    return headers, sheet_name


def _unique_row_cells(row):
    seen = set()
    cells = []
    for cell in row.cells:
        tc_id = id(cell._tc)
        if tc_id in seen:
            continue
        seen.add(tc_id)
        cells.append(cell.text.replace("\n", " ").strip())
    return cells


def _parse_bit_position(bit_text):
    match = BIT_RE.match(bit_text.strip())
    if not match:
        return None
    return int(match.group(1))


def _clean_param_name(description):
    return FAULT_SUFFIX_RE.sub("", description.strip())


def _parse_signal_name(table):
    for row in table.rows:
        cells = _unique_row_cells(row)
        if len(cells) >= 3 and cells[1] == "信号名":
            return cells[2]
    return None


def _parse_bit_rows_from_table(table):
    bit_rows = []
    in_medium = False
    for row in table.rows:
        cells = _unique_row_cells(row)
        if not cells:
            continue
        section = cells[0]
        if section == "互连介质":
            in_medium = True
            if len(cells) >= 2 and cells[1] == "位":
                continue
        elif section in ("内容", "附注"):
            in_medium = False
            continue

        if not in_medium or len(cells) < 3:
            continue

        bit_pos = _parse_bit_position(cells[1])
        if bit_pos is None:
            continue

        description = cells[2]
        bit_rows.append((bit_pos, description))

    bit_rows.sort(key=lambda item: item[0])
    return bit_rows


def parse_docx(docx_path):
    doc = Document(docx_path)
    signal_name = None
    bit_rows = []

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text.startswith("表 ") and "状态字" in text:
            signal_name = text.split("表", 1)[-1].strip()
            signal_name = re.sub(r"^[\d\-\s]+", "", signal_name).strip()
            break

    for table in doc.tables:
        if signal_name is None:
            signal_name = _parse_signal_name(table)
        bit_rows.extend(_parse_bit_rows_from_table(table))

    if not bit_rows:
        raise ValueError(f"未能从文档解析到位定义: {docx_path}")

    if signal_name is None:
        signal_name = "飞控机电系统状态字4"

    signal_name = signal_name.replace(" ", "")
    return signal_name, bit_rows


def bit_row_to_xls_row(seq, bit_pos, description):
    return [
        seq,
        _clean_param_name(description),
        BOOL_TYPE,
        "",
        0,
        0,
        "",
        bit_pos,
        1,
        0,
        0,
        "N/A",
        0,
        "",
    ]


def write_xls(output_path, sheet_name, headers, data_rows):
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet(sheet_name)

    header_style = xlwt.easyxf("font: bold on; align: horiz center")
    cell_style = xlwt.easyxf("align: horiz left")

    for col, title in enumerate(headers):
        ws.write(0, col, title, header_style)
        ws.col(col).width = 256 * (14 if col == 1 else 10)

    for row_idx, row_data in enumerate(data_rows, start=1):
        for col_idx, value in enumerate(row_data):
            if value == "":
                continue
            ws.write(row_idx, col_idx, value, cell_style)

    wb.save(output_path)


def convert(docx_path, template_path, output_path):
    headers, default_sheet_name = load_template(template_path)
    signal_name, bit_rows = parse_docx(docx_path)

    data_rows = [
        bit_row_to_xls_row(seq, bit_pos, description)
        for seq, (bit_pos, description) in enumerate(bit_rows, start=1)
    ]

    sheet_name = default_sheet_name
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]

    write_xls(output_path, sheet_name, headers, data_rows)
    return signal_name, len(data_rows), output_path


def main():
    parser = argparse.ArgumentParser(description="将 RS-422 Word 信号表转换为 .xls 子表")
    parser.add_argument("--docx", default=DEFAULT_DOCX, help="输入 Word 文档")
    parser.add_argument("--template", default=DEFAULT_TEMPLATE, help="xlsx 模板文件")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="输出 .xls 文件")
    args = parser.parse_args()

    for path, label in (
        (args.docx, "Word 文档"),
        (args.template, "模板文件"),
    ):
        if not os.path.isfile(path):
            print(f"未找到{label}: {path}", file=sys.stderr)
            sys.exit(1)

    signal_name, row_count, output_path = convert(args.docx, args.template, args.output)
    print(f"信号名: {signal_name}")
    print(f"已写入 {row_count} 行")
    print(f"已生成: {output_path}")


if __name__ == "__main__":
    main()
