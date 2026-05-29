# -*- coding: utf-8 -*-
"""从 sub.xls 读取所有 Sheet 名称，汇总写入一个 .xls 文件。"""

import os
import sys

import xlrd
import xlwt


INPUT_XLS = r"d:\doc2xls\sample\422sample\sub.xls"
OUTPUT_XLS = r"d:\doc2xls\sub_sheet_names.xls"


def collect_sheet_names(input_path):
    wb = xlrd.open_workbook(input_path, on_demand=True)
    names = wb.sheet_names()
    wb.release_resources()
    return names


def write_sheet_index(output_path, sheet_names):
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Sheet名称")

    header_style = xlwt.easyxf("font: bold on; align: horiz center")
    cell_style = xlwt.easyxf("align: horiz left")

    headers = ("序号", "Sheet名称")
    for col, title in enumerate(headers):
        ws.write(0, col, title, header_style)

    ws.col(0).width = 256 * 8
    ws.col(1).width = 256 * 48

    for i, name in enumerate(sheet_names, start=1):
        ws.write(i, 0, i, cell_style)
        ws.write(i, 1, name, cell_style)

    wb.save(output_path)


def main():
    if not os.path.isfile(INPUT_XLS):
        print(f"未找到输入文件: {INPUT_XLS}", file=sys.stderr)
        sys.exit(1)

    names = collect_sheet_names(INPUT_XLS)
    write_sheet_index(OUTPUT_XLS, names)
    print(f"已从 {INPUT_XLS} 读取 {len(names)} 个 Sheet")
    print(f"已生成: {OUTPUT_XLS}")


if __name__ == "__main__":
    main()
