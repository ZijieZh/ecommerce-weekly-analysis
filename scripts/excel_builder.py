"""
电商周会分析Excel生成器
提供统一的样式和构建函数，用于生成格式化分析Excel

用法:
    from excel_builder import *
    wb, ws = create_workbook("市场概览")
    write_sheet_title(ws, "猫超周会 - 市场概览分析")
    # ... 写入数据 ...
    save_workbook(wb, "市场概览分析.xlsx")
"""

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from copy import copy

# ===== 全局样式配置 =====
FONT_TITLE = Font(name="Microsoft YaHei", size=16, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Microsoft YaHei", size=13, bold=True, color="1F4E78")
FONT_HEADER = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
FONT_DATA = Font(name="Microsoft YaHei", size=11, color="000000")
FONT_INSIGHT_LABEL = Font(name="Microsoft YaHei", size=11, bold=True, color="C65911")
FONT_CONCLUSION_LABEL = Font(name="Microsoft YaHei", size=11, bold=True, color="375623")
FONT_NORMAL = Font(name="Microsoft YaHei", size=11, color="000000")
FONT_HIGHLIGHT = Font(name="Microsoft YaHei", size=11, bold=True, color="C00000")
FONT_GREEN = Font(name="Microsoft YaHei", size=11, bold=True, color="006100")

FILL_TITLE = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
FILL_HEADER = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
FILL_SECTION = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
FILL_INSIGHT = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
FILL_CONCLUSION = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
FILL_ALT = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)  # 洞察/结论内容行用

THIN_BORDER = Border(
    left=Side(style="thin", color="B4B4B4"),
    right=Side(style="thin", color="B4B4B4"),
    top=Side(style="thin", color="B4B4B4"),
    bottom=Side(style="thin", color="B4B4B4")
)


def create_workbook(sheet_name="analysis"):
    """创建新的工作簿并返回workbook和worksheet"""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    return wb, ws


def write_cell(ws, row, col, value, font=None, fill=None, alignment=None, border=None, number_format=None):
    """写入单元格并应用样式"""
    cell = ws.cell(row=row, column=col, value=value)
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border
    if number_format:
        cell.number_format = number_format
    return cell


def write_section_title(ws, row, title, max_col=7):
    """写入板块标题行"""
    write_cell(ws, row, 1, title, FONT_SECTION, FILL_SECTION, ALIGN_LEFT)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    ws.row_dimensions[row].height = 28


def write_table_header(ws, row, headers, max_col=None):
    """写入表头行"""
    max_col = max_col or len(headers)
    for i, h in enumerate(headers):
        write_cell(ws, row, i + 1, h, FONT_HEADER, FILL_HEADER, ALIGN_CENTER, THIN_BORDER)


def guess_number_format(value, col_header=None, row_header=None):
    """
    根据值和列标题/行标题推断数字格式
    规则:
      - 转化指数(列名或行名包含'转化指数'): 0.00
      - 排名/SKU: 0
      - 大于1的数值: #,##0 (千分位, 无小数)
      - 0: 0
      - 0-1之间的率值: 0.0%
      - 其他: 保持原样
    """
    if value is None or not isinstance(value, (int, float)):
        return "@"

    ch = str(col_header) if col_header else ""
    rh = str(row_header) if row_header else ""

    # 转化指数
    if "转化指数" in ch or "转化指数" in rh:
        return "0.00"

    # 排名 / SKU
    if "排名" in ch or "SKU" in ch:
        return "0"

    # 绝对文本列
    for pat in ["增幅", "占比", "倍数", "效率判断", "行动建议", "当前状态", "目标"]:
        if pat in ch:
            return "@"

    # 变化列特殊处理
    if "变化" in ch:
        if "转化指数" in rh:
            return "0.00"
        if abs(value) > 1:
            return "#,##0"
        if 0 < abs(value) <= 1:
            return "0.0%"
        return "0"

    # 差距列
    if "差距" in ch:
        if abs(value) > 1:
            return "#,##0"
        return "@"

    # 通用数值
    if value == 0:
        return "0"
    if abs(value) > 1:
        return "#,##0"
    if 0 < value <= 1:
        return "0.0%"

    return "0.00"


def write_data_row(ws, row, values, headers=None, highlight_brand=None, current_brand="金领冠", alt_row=False):
    """
    写入数据行
    highlight_brand: 如果某列值等于此值，则整行标红
    headers: 列标题列表，用于自动推断数字格式
    """
    fl = FILL_ALT if alt_row else None
    is_highlight = False
    if highlight_brand:
        for v in values:
            if v == highlight_brand or v == current_brand:
                is_highlight = True
                break

    for j, v in enumerate(values):
        f = FONT_HIGHLIGHT if is_highlight else FONT_DATA
        # 根据列标题自动推断格式
        if isinstance(v, (int, float)) and headers and j < len(headers):
            nf = guess_number_format(v, headers[j])
        elif isinstance(v, (int, float)):
            nf = numbers.FORMAT_NUMBER_COMMA_SEPARATED1
        else:
            nf = "@"
        align = ALIGN_CENTER if j > 0 else ALIGN_LEFT
        write_cell(ws, row, j + 1, v, f, fl, align, THIN_BORDER, nf)


def write_insight_block(ws, start_row, insight_text, conclusion_text, max_col=7):
    """写入洞察+结论块"""
    write_cell(ws, start_row, 1, "洞察：", FONT_INSIGHT_LABEL, FILL_INSIGHT, ALIGN_LEFT)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=max_col)

    write_cell(ws, start_row + 1, 1, insight_text, FONT_NORMAL, None, ALIGN_LEFT_WRAP)
    ws.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=max_col)
    ws.row_dimensions[start_row + 1].height = 60

    write_cell(ws, start_row + 2, 1, "结论：", FONT_CONCLUSION_LABEL, FILL_CONCLUSION, ALIGN_LEFT)
    ws.merge_cells(start_row=start_row + 2, start_column=1, end_row=start_row + 2, end_column=max_col)

    write_cell(ws, start_row + 3, 1, conclusion_text, FONT_NORMAL, None, ALIGN_LEFT_WRAP)
    ws.merge_cells(start_row=start_row + 3, start_column=1, end_row=start_row + 3, end_column=max_col)
    ws.row_dimensions[start_row + 3].height = 45


def write_sheet_title(ws, title, max_col=7):
    """写入sheet总标题"""
    write_cell(ws, 1, 1, title, FONT_TITLE, FILL_TITLE, ALIGN_CENTER)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.row_dimensions[1].height = 40


def set_column_widths(ws, widths_dict):
    """设置列宽，传入字典如 {'A': 22, 'B': 20}"""
    for col, width in widths_dict.items():
        ws.column_dimensions[col].width = width


def save_workbook(wb, path):
    """保存工作簿"""
    wb.save(path)
    print(f"Saved: {path}")


def copy_sheet_to_workbook(source_ws, target_wb, new_sheet_name=None):
    """
    将一个worksheet复制到另一个workbook中
    返回新的worksheet
    """
    if new_sheet_name is None:
        new_sheet_name = source_ws.title

    # 如果目标workbook已有同名sheet，追加数字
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


def merge_excel_files(output_path, *file_paths):
    """
    将多个Excel文件合并为一个多sheet文件
    每个源文件的第一个sheet被复制到目标文件中

    用法:
        merge_excel_files("完整报告.xlsx", "板块1.xlsx", "板块2.xlsx", "板块3.xlsx")
    """
    target_wb = Workbook()
    # 删除默认sheet
    if "Sheet" in target_wb.sheetnames:
        target_wb.remove(target_wb["Sheet"])

    for file_path in file_paths:
        try:
            source_wb = load_workbook(file_path)
            source_ws = source_wb.active
            copy_sheet_to_workbook(source_ws, target_wb)
            source_wb.close()
            print(f"  Merged: {file_path} -> {source_ws.title}")
        except Exception as e:
            print(f"  Error merging {file_path}: {e}")

    target_wb.save(output_path)
    print(f"\nMerged workbook saved: {output_path}")
    return output_path
