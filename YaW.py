# YaW.py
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
    核心处理函数 (Web 后端版)
    整合了新的正则规则、Footer文案和Excel样式，去除了GUI依赖。
    """
    
    # === 1. 文件名生成 (保持时间戳格式) ===
    # 格式：Sophia_20231027_142030.xlsx (年月日_时分秒)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    excel_name = f"Sophia_{timestamp}.xlsx"
    
    # Word 文件名保持带 ID 防止冲突
    docx_name = f"Sophia_doc_{task_id[:4]}.docx" 
    
    docx_path = os.path.join(output_folder, docx_name)
    excel_path = os.path.join(output_folder, excel_name)
    
    doc_title = "PRODUCTS"

    # === 2. Word 初始化 ===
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
    
    # === 3. 更新后的正则 (支持 bag/bags 等单位) ===
    pattern_full = re.compile(r"(.+?)\s+([\d.]+(?:kg|pcs|set|p|bag|bags)?\.?)\s*\$([\d.]+)")
    pattern_short = re.compile(r"(.+?)\s*\$([\d.]+)")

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
    error_lines = []

    def insert_category_title(name: str):
        row = table.add_row()
        cell = row.cells[0].merge(row.cells[1]).merge(row.cells[2])
        p = cell.paragraphs[0]
        r = p.add_run(name)
        r.bold = True
        r.font.size = Pt(12)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        excel_rows.append(('category', name))

    # === 4. 逐行处理逻辑 ===
    for idx, line in enumerate(lines, 1):
        total_lines += 1
        text = line.strip()
        if not text:
            continue

        # 如果包含多个 '$'，报错
        if text.count('$') > 1:
            error_lines.append(f"[Line {idx}] ❌ 含有多个 $，无法处理：{text}")
            continue

        m_full = pattern_full.match(text)
        m_short = pattern_short.match(text)

        # 分类标题判断规则：不是完整/简短商品行，且不含 '$'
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

        # 写入 Word 表格
        row_cells = table.add_row().cells
        row_cells[0].text = name.strip()
        row_cells[1].text = qty.strip()
        row_cells[2].text = f"${price.strip()}"
        
        # 缓存 Excel 数据
        excel_rows.append(('item', name.strip(), qty.strip(), price.strip()))

        # 金额计算
        try:
            price_val = float(price)
            grand_total += price_val
            valid_lines += 1
        except Exception:
            error_lines.append(f"[Line {idx}] ⚠️ 价格转换失败：{price}")

    # === 5. Word 收尾 ===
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

    # === 6. Excel 生成 (应用新样式) ===
    wb = Workbook()
    ws = wb.active
    try:
        ws.title = doc_title[:31]
    except Exception:
        pass

    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15

    # 表头
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    title_cell = ws.cell(row=1, column=1, value=doc_title.upper())
    title_cell.font = XLFont(name="Times New Roman", bold=True, size=14)
    title_cell.alignment = XLAlignment(horizontal='center', vertical='center')

    headers = ['Name', 'Quantity', 'Price']
    header_row_idx = 2
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row_idx, column=col, value=h)
        c.font = XLFont(name="Times New Roman", bold=True)
        c.alignment = XLAlignment(horizontal='center', vertical='center')

    row_idx = header_row_idx + 1

    # 写入数据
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

    # Grand Total
    start_gt_row = row_idx
    end_gt_row = row_idx + 1
    ws.merge_cells(start_row=start_gt_row, start_column=1, end_row=end_gt_row, end_column=3)
    gt_cell = ws.cell(row=start_gt_row, column=1, value=f"Grand Total: ${grand_total:.2f}")
    gt_cell.font = XLFont(name="Times New Roman", bold=True, size=12)
    gt_cell.alignment = XLAlignment(horizontal='center', vertical='center')
    row_idx = end_gt_row + 1

    # === 7. 新的 Footer 文案和样式 ===
    footer_text = (
        "Invoice prepared by Sophia\n"
        f"Invoice date: {datetime.now().strftime('%d %B %Y')}\n"
        "Thank you for supporting me — it means a lot. Wishing you all the best.\n"
        "If you have any queries regarding this invoice, please contact us.\n"
    )
    
    start_footer_row = row_idx
    end_footer_row = row_idx + 1
    ws.merge_cells(
        start_row=start_footer_row,
        start_column=1,
        end_row=end_footer_row,
        end_column=3
    )
    footer_cell = ws.cell(row=start_footer_row, column=1, value=footer_text)
    footer_cell.font = XLFont(name="Times New Roman", bold=True)
    footer_cell.alignment = XLAlignment(
        horizontal='left',
        vertical='top',
        wrap_text=True
    )
    
    # 调整行高防止文字被遮挡
    for r in range(start_footer_row, end_footer_row + 1):
        ws.row_dimensions[r].height = 30

    wb.save(excel_path)

    # === 8. 返回数据 (保持 app.py 兼容性) ===
    return {
        "success": True,
        "total_lines": total_lines,
        "valid_lines": valid_lines,
        "grand_total": grand_total,
        "errors": error_lines,
        "files": [docx_path, excel_path],
        "final_excel_name": excel_name
    }