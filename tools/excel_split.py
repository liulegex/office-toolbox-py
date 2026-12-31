# -*- coding: utf-8 -*-
"""Excel/Word 文档拆分（菜单 2）。

仅支持 .xlsx / .docx；旧格式 .xls / .doc 请先用菜单 5 转换。
"""
import copy
import os

def get_file_type(file_path):
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.docx':
        return 'word'
    elif ext == '.xlsx':
        return 'excel'
    return None

def split_excel_by_sheets(file_path, output_dir):
    import openpyxl
    
    print(f"\n{'='*50}")
    print("正在读取Excel文件...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet_names = wb.sheetnames
    print(f"共找到 {len(sheet_names)} 个Sheet")
    
    for idx, sheet_name in enumerate(sheet_names, 1):
        print(f"  {idx}. {sheet_name}")
    
    wb.close()
    
    print(f"\n{'='*50}")
    print("开始按Sheet拆分...")
    
    for idx, sheet_name in enumerate(sheet_names, 1):
        folder_name = sheet_name
        folder_path = os.path.join(output_dir, folder_name)
        os.makedirs(folder_path, exist_ok=True)
        
        wb = openpyxl.load_workbook(file_path)
        ws = wb[sheet_name]
        
        new_wb = openpyxl.Workbook()
        new_ws = new_wb.active
        new_ws.title = sheet_name
        
        for row in ws.iter_rows():
            for cell in row:
                new_cell = new_ws[cell.coordinate]
                new_cell.value = cell.value
                if cell.has_style:
                    new_cell.font = copy.copy(cell.font)
                    new_cell.border = copy.copy(cell.border)
                    new_cell.fill = copy.copy(cell.fill)
                    new_cell.number_format = cell.number_format
                    new_cell.protection = copy.copy(cell.protection)
                    new_cell.alignment = copy.copy(cell.alignment)
        
        for rng in list(ws.merged_cells.ranges):
            try:
                new_ws.merge_cells(str(rng))
            except Exception:
                pass

        col_widths = []
        for col in ws.column_dimensions:
            col_widths.append((col, ws.column_dimensions[col].width))
        for col, width in col_widths:
            new_ws.column_dimensions[col].width = width
        
        row_heights = []
        for row in ws.row_dimensions:
            row_heights.append((row, ws.row_dimensions[row].height))
        for row, height in row_heights:
            new_ws.row_dimensions[row].height = height
        
        new_file_path = os.path.join(folder_path, f"{sheet_name}.xlsx")
        new_wb.save(new_file_path)
        new_wb.close()
        wb.close()
        
        print(f"  [{idx}/{len(sheet_names)}] 已创建: {new_file_path}")
    
    print(f"\n按Sheet拆分完成！共创建 {len(sheet_names)} 个文件")
    print(f"输出目录: {output_dir}")

def split_excel_by_pages(file_path, output_dir, pages_per_file):
    import openpyxl
    from openpyxl.utils import get_column_letter
    
    print(f"\n{'='*50}")
    print("正在读取Excel文件...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet_names = wb.sheetnames
    print(f"共找到 {len(sheet_names)} 个Sheet")
    wb.close()
    
    print(f"\n{'='*50}")
    rows_per_file = 50 * pages_per_file
    print(f"开始拆分Excel：每文件约 {pages_per_file} 页（按每页约 50 行估算，即每文件 {rows_per_file} 行）...")
    
    total_files = 0
    
    for sheet_name in sheet_names:
        print(f"\n正在处理Sheet: {sheet_name}")
        
        folder_path = os.path.join(output_dir, sheet_name)
        os.makedirs(folder_path, exist_ok=True)
        
        wb = openpyxl.load_workbook(file_path)
        ws = wb[sheet_name]
        
        max_row = ws.max_row
        max_col = ws.max_column
        
        print(f"  Sheet '{sheet_name}' 最大行数: {max_row}, 最大列数: {max_col}")
        
        total_parts = (max_row + rows_per_file - 1) // rows_per_file

        print(f"  预计拆分为 {total_parts} 个文件 (每文件 {rows_per_file} 行)")
        
        wb.close()
        
        wb = openpyxl.load_workbook(file_path)
        ws = wb[sheet_name]
        
        for page_start in range(1, max_row + 1, rows_per_file):
            page_end = min(page_start + rows_per_file - 1, max_row)
            page_num = (page_start - 1) // rows_per_file + 1
            
            new_wb = openpyxl.Workbook()
            new_ws = new_wb.active
            new_ws.title = sheet_name
            
            new_row = 1
            for row_idx in range(page_start, page_end + 1):
                for col_idx in range(1, max_col + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    new_cell = new_ws.cell(row=new_row, column=col_idx)
                    new_cell.value = cell.value
                    if cell.has_style:
                        new_cell.font = copy.copy(cell.font)
                        new_cell.border = copy.copy(cell.border)
                        new_cell.fill = copy.copy(cell.fill)
                        new_cell.number_format = cell.number_format
                        new_cell.protection = copy.copy(cell.protection)
                        new_cell.alignment = copy.copy(cell.alignment)
                
                new_row += 1
            
            for col_idx in range(1, max_col + 1):
                col_letter = get_column_letter(col_idx)
                if col_letter in ws.column_dimensions:
                    new_ws.column_dimensions[col_letter].width = ws.column_dimensions[col_letter].width
            
            new_file_name = f"{sheet_name}_第{page_num}部分.xlsx"
            new_file_path = os.path.join(folder_path, new_file_name)
            new_wb.save(new_file_path)
            new_wb.close()
            
            print(f"    已创建: {new_file_name}")
            total_files += 1
        
        wb.close()
    
    print(f"\n按页面拆分完成！共创建 {total_files} 个文件")
    print(f"输出目录: {output_dir}")

def split_word_by_pages(file_path, output_dir, elements_per_file):
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import _Cell, Table
    from docx.text.paragraph import Paragraph
    
    print(f"\n{'='*50}")
    print("正在分析Word文档结构...")
    
    doc = Document(file_path)
    total_paragraphs = len(doc.paragraphs)
    total_tables = len(doc.tables)
    
    print(f"  文档包含 {total_paragraphs} 个段落")
    print(f"  文档包含 {total_tables} 个表格")
    
    print(f"\n{'='*50}")
    print(f"开始拆分文档：每文件 {elements_per_file} 个段落/表格元素（Word 页数取决于排版渲染，无法精确按页拆分）...")
    
    os.makedirs(output_dir, exist_ok=True)
    
    body_elements = []
    for element in doc.element.body:
        if isinstance(element, CT_P):
            paragraph = Paragraph(element, doc)
            body_elements.append(('paragraph', paragraph))
        elif isinstance(element, CT_Tbl):
            table = Table(element, doc)
            body_elements.append(('table', table))
    
    total_elements = len(body_elements)
    print(f"  文档共有 {total_elements} 个元素（段落+表格）")
    
    elements_per_file = max(1, int(elements_per_file))
    total_parts = (total_elements + elements_per_file - 1) // elements_per_file

    print(f"  预计拆分为 {total_parts} 个文件")
    
    file_count = 0
    
    for page_start in range(0, total_elements, elements_per_file):
        page_end = min(page_start + elements_per_file, total_elements)
        page_num = page_start // elements_per_file + 1
        
        new_doc = Document()
        
        for idx in range(page_start, page_end):
            elem_type, elem = body_elements[idx]
            
            if elem_type == 'paragraph':
                if elem.text.strip():
                    new_para = new_doc.add_paragraph()
                    try:
                        new_para.style = elem.style
                    except Exception:
                        pass
                    for run in elem.runs:
                        new_run = new_para.add_run(run.text)
                        if run.bold:
                            new_run.bold = True
                        if run.italic:
                            new_run.italic = True
                        if run.underline:
                            new_run.underline = True
                        if run.font.size:
                            new_run.font.size = run.font.size
                        if run.font.name:
                            new_run.font.name = run.font.name
                    if elem.alignment:
                        new_para.alignment = elem.alignment
            
            elif elem_type == 'table':
                new_table = new_doc.add_table(rows=elem.rows.__len__(), cols=elem.columns.__len__())
                for i, row in enumerate(elem.rows):
                    for j, cell in enumerate(row.cells):
                        new_table.rows[i].cells[j].text = cell.text
        
        new_file_name = f"第{page_num}部分.docx"
        new_file_path = os.path.join(output_dir, new_file_name)
        new_doc.save(new_file_path)
        
        print(f"  已创建: {new_file_name}")
        file_count += 1
    
    print(f"\n按页面拆分完成！共创建 {file_count} 个文件")
    print(f"输出目录: {output_dir}")

def _ask_positive_int(prompt):
    while True:
        raw = input(prompt).strip()
        try:
            value = int(raw)
        except ValueError:
            print("请输入有效的整数")
            continue
        if value > 0:
            return value
        print("请输入大于0的整数")


def run():
    """统一菜单入口（菜单 2）。"""
    print("=" * 60)
    print("文档拆分工具 - 支持 .xlsx / .docx（旧格式 .xls/.doc 请先用菜单 5 转换）")
    print("=" * 60)
    file_path = input("请输入文档路径（q 返回主菜单）: ").strip().strip('"').strip("'")
    if file_path.lower() in ("q", "quit", "exit", ""):
        return
    file_path = os.path.expanduser(file_path)
    if not os.path.exists(file_path):
        print(f"错误: 文件不存在 - {file_path}")
        return
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".xls", ".doc"):
        print(f"错误: 不支持旧格式 {ext}，请先用菜单 5 转换为 .xlsx/.docx 后再拆分。")
        return
    file_type = get_file_type(file_path)
    if file_type is None:
        print(f"错误: 不支持的文件类型 - {file_path}（仅支持 .xlsx/.docx）")
        return

    file_name = os.path.splitext(os.path.basename(file_path))[0]
    default_output = os.path.join(os.path.dirname(os.path.abspath(file_path)), f"{file_name}_拆分结果")
    output_dir = input(f"输出目录（回车使用默认: {default_output}）: ").strip().strip('"').strip("'")
    output_dir = os.path.expanduser(output_dir) if output_dir else default_output
    os.makedirs(output_dir, exist_ok=True)

    print("=" * 60)
    print(f"文件类型: {'Word文档' if file_type == 'word' else 'Excel文档'}")
    print(f"文件路径: {file_path}")
    print(f"输出目录: {output_dir}")
    print("=" * 60)

    try:
        if file_type == 'excel':
            try:
                import openpyxl
            except ImportError:
                print("❌ 缺少依赖，请先安装：pip install openpyxl")
                return
            wb = openpyxl.load_workbook(file_path, data_only=True)
            sheet_names = wb.sheetnames
            wb.close()
            print(f"\n该Excel文件包含 {len(sheet_names)} 个Sheet:")
            for i, name in enumerate(sheet_names, 1):
                print(f"  {i}. {name}")
            print("\n请选择拆分方式:")
            print("  1. 按Sheet拆分为多个文件（每个Sheet一个文件）")
            print("  2. 按行数拆分（每文件约 N 页，每页按 50 行估算）")
            while True:
                choice = input("\n请输入选项 (1 或 2，q 返回): ").strip().lower()
                if choice in ('1', '2', 'q'):
                    break
                print("请输入 1、2 或 q")
            if choice == 'q':
                return
            if choice == '1':
                split_excel_by_sheets(file_path, output_dir)
            else:
                pages_per = _ask_positive_int("\n请输入每文件约几页 (如 1, 2, 3): ")
                split_excel_by_pages(file_path, output_dir, pages_per)
        else:
            try:
                import docx  # noqa: F401
            except ImportError:
                print("❌ 缺少依赖，请先安装：pip install python-docx")
                return
            print("\nWord 无法在不渲染排版的情况下精确按页拆分，改为按段落/表格元素个数拆分。")
            elements_per = _ask_positive_int("请输入每文件包含多少个段落/表格元素 (如 50, 100): ")
            split_word_by_pages(file_path, output_dir, elements_per)
    except Exception as e:
        print(f"❌ 拆分失败: {e}")
        return
    print("\n" + "=" * 60)
    print("拆分完成！")
    print("=" * 60)


if __name__ == "__main__":
    run()
