"""
Excel合并工具 - 将多个板块Excel合并为一份多sheet报告

用法:
    python merge_sheets.py 输出文件名.xlsx 输入文件1.xlsx 输入文件2.xlsx ...

示例:
    python merge_sheets.py 猫超周会分析_完整版.xlsx 市场概览.xlsx TOP500商品.xlsx 品牌流入流出.xlsx 渠道流量.xlsx 搜索词.xlsx
"""

import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook
from copy import copy


def copy_sheet(source_ws, target_wb, new_sheet_name=None):
    """将源worksheet复制到目标workbook"""
    if new_sheet_name is None:
        new_sheet_name = source_ws.title

    # 处理重名
    base_name = new_sheet_name
    counter = 1
    while new_sheet_name in target_wb.sheetnames:
        new_sheet_name = f"{base_name}_{counter}"
        counter += 1

    new_ws = target_wb.create_sheet(title=new_sheet_name)

    # 复制单元格值和样式
    for row in source_ws.iter_rows():
        for cell in row:
            new_cell = new_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.border = copy(cell.border)
                new_cell.fill = copy(cell.fill)
                new_cell.number_format = copy(cell.number_format)
                new_cell.protection = copy(cell.protection)
                new_cell.alignment = copy(cell.alignment)

    # 复制合并单元格
    for merged_cell in source_ws.merged_cells.ranges:
        new_ws.merge_cells(str(merged_cell))

    # 复制列宽
    for col_letter, dim in source_ws.column_dimensions.items():
        new_ws.column_dimensions[col_letter].width = dim.width

    # 复制行高
    for row_num, dim in source_ws.row_dimensions.items():
        new_ws.row_dimensions[row_num].height = dim.height

    return new_ws


def merge_files(output_path, input_paths):
    """合并多个Excel文件"""
    target_wb = Workbook()
    if "Sheet" in target_wb.sheetnames:
        target_wb.remove(target_wb["Sheet"])

    for file_path in input_paths:
        fp = Path(file_path)
        if not fp.exists():
            print(f"  [SKIP] File not found: {file_path}")
            continue

        try:
            source_wb = load_workbook(file_path)
            source_ws = source_wb.active
            copy_sheet(source_ws, target_wb)
            source_wb.close()
            print(f"  [OK] Merged: {fp.name} -> {source_ws.title}")
        except Exception as e:
            print(f"  [ERROR] {fp.name}: {e}")

    target_wb.save(output_path)
    print(f"\n[SAVED] {output_path}")
    print(f"Sheets: {target_wb.sheetnames}")
    return output_path


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("用法: python merge_sheets.py 输出.xlsx 输入1.xlsx 输入2.xlsx ...")
        sys.exit(1)

    output = sys.argv[1]
    inputs = sys.argv[2:]
    merge_files(output, inputs)
