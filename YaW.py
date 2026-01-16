# YaW.py
# Modified for Web Backend use (GUI removed)

import os
import re
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font as XLFont, Alignment as XLAlignment

def process_txt_file(input_file_path, output_folder, task_id):
    """
    核心处理函数
    :param input_file_path: 输入的txt文件路径
    :param output_folder: 输出文件夹路径
    :param task_id: 任务ID，用于生成文件名
    :return: 字典 (包含统计信息、错误列表、生成的文件路径)
    """
    
    # 定义输出文件名
    docx_name = f"result_{task_id}.docx"
    excel_name = f"result_{task_id}.xlsx"
    docx_path = os.path.join(output_folder, docx_name)
    excel_path = os.path.join(output_folder, excel_name)
    
    doc_title = "PRODUCTS" # 默认标题

    # --- Word 初始化 ---
    doc = Document()
    title = doc.add_heading('', level=1)
    run = title.add_run(doc_title.upper())
    run.bold = True
    run.font.size = Pt(14)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Name'
    hdr_cells[1].text = 'Quantity'
    hdr_cells[2].text = 'Price'

    excel_rows = []
    pattern_full = re.compile(r"(.+?)\s+([\d.]+(?:kg|pcs|set|p)?\.?)\s*\$([\d.]+)")
    pattern_short = re.compile(r"(.+?)\s*\$([\d.]+)")

    # 读取文件
    try:
        with open(input_file_path, "r", encoding="utf-8") as f:
            lines = f.readlines()
    except Exception as e:
        return {
            "success": False,
            "errors": [f"无法读取文件: {str(e)}"],
            "files": []
        }

    total_lines = 0
    valid_lines = 0
    grand_total = 0.0
    error_lines = [] # 收集错误信息

    def insert_category_title(name: str):
        row = table.add_row()
        cell = row.cells[0].merge(row.cells[1]).merge(row.cells[2])
        p = cell.paragraphs[0]
        r = p.add_run(name)
        r.bold = True
        r.font.size = Pt(12)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        excel_rows.append(('category', name))

    # --- 逐行处理 ---
    for idx, line in enumerate(lines, 1):
        total_lines += 1
        text = line.strip()
        if not text:
            continue

        if text.count('$') > 1:
            error_lines.append(f"[Line {idx}] ❌ 含有多个 $，无法处理：{text}")
            continue

        m_full = pattern_full.match(text)
        m_short = pattern_short.match(text)

        if not m_full and not m_short and ('$' not in text):
            insert_category_title(text)
            continue

        if m_full:
            name, qty, price = m_full.groups()
        elif m_short:
            name, price = m_short.groups()
            qty = ""
        else:
            error_lines.append(f"[Line {idx}] ❌ 格式无法解析：{text}")
            continue

        # Word 插入
        row_cells = table.add_row().cells
        row_cells[0].text = name.strip()
        row_cells[1].text = qty.strip()
        row_cells[2].text = f"${price.strip()}"
        
        excel_rows.append(('item', name.strip(), qty.strip(), price.strip()))

        try:
            price_val = float(price)
            grand_total += price_val
            valid_lines += 1
        except Exception:
            error_lines.append(f"[Line {idx}] ⚠️ 价格转换失败：{price}")

    # --- Word 收尾 ---
    row = table.add_row()
    cell = row.cells[0].merge(row.cells[1]).merge(row.cells[2])
    p = cell.paragraphs[0]
    r = p.add_run(f"Grand Total: ${grand_total:.2f}")
    r.bold = True
    r.font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.LEFT
    footer_run = footer.add_run(
        "This bill was made by Sophia\nGenerated on: " +
        datetime.now().strftime("%B %d, %Y")
    )
    footer_run.font.size = Pt(10)
    doc.save(docx_path)

    # --- Excel 生成 ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Order List"

    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    title_cell = ws.cell(row=1, column=1, value=doc_title.upper())
    title_cell.font = XLFont(name="Times New Roman", bold=True, size=14)
    title_cell.alignment = XLAlignment(horizontal='center', vertical='center')

    headers = ['Name', 'Quantity', 'Price']
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = XLFont(name="Times New Roman", bold=True)
        c.alignment = XLAlignment(horizontal='center', vertical='center')

    row_idx = 3
    for entry in excel_rows:
        typ = entry[0]
        if typ == 'category':
            name = entry[1]
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=3)
            c = ws.cell(row=row_idx, column=1, value=name)
            c.font = XLFont(name="Times New Roman", bold=True)
            c.alignment = XLAlignment(horizontal='center', vertical='center')
            row_idx += 1
        elif typ == 'item':
            _, name, qty, price_str = entry
            c1 = ws.cell(row=row_idx, column=1, value=name)
            c2 = ws.cell(row=row_idx, column=2, value=qty)
            c3 = ws.cell(row=row_idx, column=3, value=f"${price_str}")
            for c in (c1, c2, c3):
                c.font = XLFont(name="Times New Roman")
                c.alignment = XLAlignment(horizontal='center', vertical='center')
            row_idx += 1

    # Excel Grand Total
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx+1, end_column=3)
    gt_cell = ws.cell(row=row_idx, column=1, value=f"Grand Total: ${grand_total:.2f}")
    gt_cell.font = XLFont(name="Times New Roman", bold=True, size=12)
    gt_cell.alignment = XLAlignment(horizontal='center', vertical='center')
    row_idx += 2

    # Excel Footer
    footer_text = (
        "Invoice prepared by Sophia\n"
        f"Invoice date: {datetime.now().strftime('%d %B %Y')}\n"
        "If you have any queries regarding this invoice, please contact us.\n"
        "Many thanks for your custom."
    )
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx+1, end_column=3)
    footer_cell = ws.cell(row=row_idx, column=1, value=footer_text)
    footer_cell.font = XLFont(name="Times New Roman", bold=True)
    footer_cell.alignment = XLAlignment(horizontal='left', vertical='top', wrap_text=True)
    ws.row_dimensions[row_idx].height = 30
    ws.row_dimensions[row_idx+1].height = 30

    wb.save(excel_path)

    # 返回给前端的数据结构
    return {
        "success": True,
        "total_lines": total_lines,
        "valid_lines": valid_lines,
        "grand_total": grand_total,
        "errors": error_lines, # 这里就是你需要展示给前端的报错信息
        "files": [docx_path, excel_path]
    }