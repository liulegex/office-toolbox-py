#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Office 批量处理工具箱 V2.0.1（单文件整合版）

全部功能合并在本文件 office_toolbox.py 中，一个菜单入口，六项功能：
  1. Word/Excel 批量查找替换（按 Excel 规则表，自动备份）
  2. Excel/Word 文档拆分（按工作表 / 按行数 / 按元素个数）
  3. 解除 Excel 工作表保护
  4. 批量重命名 Excel 工作表（带校验并同步更新公式引用）
  5. Office 元数据查看/修改与旧格式转换
  6. Office/图片转 PDF

依赖（第三方库惰性导入，缺库时主菜单仍可打开）：
    pip install -r requirements.txt
    # openpyxl、python-docx、Pillow；pywin32 仅 Windows 需要
    # 可选 aspose-words-foss：菜单 1 中 .doc 转换的备选方案

用法：
    python office_toolbox.py
"""

import copy
import html
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional, Tuple
from xml.sax.saxutils import escape as _xml_escape

VERSION = "V2.0.1"


# ════════════════════════════════════════════════════════════════
# 菜单 1：Word/Excel 批量查找替换
# ════════════════════════════════════════════════════════════════
# 批量替换 Office 文档内容工具
# 从 Excel 文件读取替换规则（文件路径 / 查找内容 / 替换内容），
# 支持 Word(.doc/.docx) 和 Excel(.xls/.xlsx) 文件，提供终端交互界面。
#
# 依赖：
#   pip install openpyxl python-docx pywin32
#
# 可选依赖：
#   pip install aspose-words-foss（Word 转换，无需安装 Word）
#
# 特性：
#   • Word: .docx 直接处理，.doc 自动转换
#   • Excel: .xlsx 直接处理，.xls 自动转换
#   • 自动备份原文件到 _backup 目录
#   • 支持段落、表格、单元格内容替换

# ─── 配置选项 ────────────────────────────────────────────────
BACKUP_ENABLED = True          # 是否启用备份
BACKUP_DIR_NAME = "_backup"    # 备份目录名称
KEEP_CONVERTED_FILE = True     # 转换后是否保留新格式文件

# ─── 依赖（惰性导入：缺库时主菜单仍可打开） ──────────────────
br_openpyxl = None
Document = None
aw = None
win32 = None
ASPOSE_WORDS_AVAILABLE = False
WIN32_AVAILABLE = False


def _load_dependencies() -> bool:
    """首次真正使用本功能时才导入第三方库；缺库时给出安装提示。"""
    global br_openpyxl, Document, aw, win32
    global ASPOSE_WORDS_AVAILABLE, WIN32_AVAILABLE
    if br_openpyxl is not None and Document is not None:
        return True
    missing = []
    try:
        import openpyxl as _openpyxl
        br_openpyxl = _openpyxl
    except ImportError:
        missing.append("openpyxl")
    try:
        from docx import Document as _Document
        Document = _Document
    except ImportError:
        missing.append("python-docx")
    if missing:
        print("❌ 缺少依赖，请先安装：pip install " + " ".join(missing))
        return False
    try:
        import aspose.words_foss as _aw
        aw = _aw
        ASPOSE_WORDS_AVAILABLE = True
    except ImportError:
        ASPOSE_WORDS_AVAILABLE = False
    try:
        import win32com.client as _win32
        win32 = _win32
        WIN32_AVAILABLE = True
    except ImportError:
        WIN32_AVAILABLE = False
    return True


# ─── 颜色输出 ────────────────────────────────────────────────
def green(text):
    return f"\033[92m{text}\033[0m"

def red(text):
    return f"\033[91m{text}\033[0m"

def yellow(text):
    return f"\033[93m{text}\033[0m"

def cyan(text):
    return f"\033[96m{text}\033[0m"

def bold(text):
    return f"\033[1m{text}\033[0m"


# ─── 备份功能 ────────────────────────────────────────────────
def br_backup_file(file_path: str, base_dir: str) -> str | None:
    """
    备份文件到备份目录，返回备份文件路径。
    """
    if not BACKUP_ENABLED:
        return None

    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        return None

    backup_dir = Path(base_dir) / BACKUP_DIR_NAME
    backup_dir.mkdir(exist_ok=True)

    original_name = Path(file_path).stem
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    ext = Path(file_path).suffix
    backup_name = f"{original_name}_{timestamp}{ext}.bak"
    backup_path = backup_dir / backup_name

    try:
        shutil.copy2(file_path, str(backup_path))
        print(green(f"  ✓ 已备份：{backup_path}"))
        return str(backup_path)
    except Exception as e:
        print(yellow(f"  ⚠ 备份失败：{e}"))
        return None


# ─── 读取规则 ────────────────────────────────────────────────
def read_rules(xlsx_path: str) -> list[dict]:
    """
    读取 Excel 文件，返回规则列表。
    每条规则: {"file": str, "find": str, "replace": str}
    """
    wb = br_openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.active
    rules = []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if i == 1:  # 跳过标题行
            continue
        row = (tuple(row) + (None, None, None))[:3]
        file_path, find_text, replace_text = row
        if not file_path or not find_text:
            continue
        rules.append({
            "file": str(file_path).strip(),
            "find": str(find_text),
            "replace": str(replace_text) if replace_text is not None else "",
        })
    wb.close()
    return rules


def resolve_path(file_path: str, base_dir: str) -> str:
    """解析文件路径（支持绝对路径和相对路径）"""
    p = Path(file_path)
    if p.is_absolute():
        return str(p)
    return str(Path(base_dir) / p)


# ════════════════════════════════════════════════════════════
# Word 文档处理模块
# ════════════════════════════════════════════════════════════

def convert_doc_to_docx(doc_path: str) -> str | None:
    """将 .doc 转为 .docx"""
    docx_path = os.path.splitext(doc_path)[0] + ".docx"

    if os.path.exists(docx_path):
        print(yellow(f"  ⚠ .docx 文件已存在，跳过转换：{docx_path}"))
        return docx_path

    # 优先使用 Aspose.Words FOSS
    if ASPOSE_WORDS_AVAILABLE:
        return _convert_doc_with_aspose(doc_path, docx_path)

    # 备选：使用 Microsoft Word COM
    if WIN32_AVAILABLE:
        print(yellow("  ℹ Aspose 不可用，使用 Microsoft Word COM 转换..."))
        return _convert_doc_with_win32com(doc_path, docx_path)

    print(red("  ✗ 无法转换 .doc 文件，缺少转换工具"))
    print(yellow("  💡 方案1（推荐）：pip install aspose-words-foss"))
    print(yellow("  💡 方案2（备选）：pip install pywin32（需安装 Microsoft Word）"))
    return None


def _convert_doc_with_aspose(doc_path: str, docx_path: str) -> str | None:
    """使用 Aspose.Words FOSS 转换"""
    try:
        doc = aw.Document(doc_path)
        doc.save(docx_path, aw.SaveFormat.DOCX)
        print(green(f"  ✓ Aspose 转换成功：{doc_path} → {docx_path}"))
        return docx_path
    except Exception as e:
        print(red(f"  ✗ Aspose 转换失败：{e}"))
        return None


def _convert_doc_with_win32com(doc_path: str, docx_path: str) -> str | None:
    """使用 Microsoft Word COM 转换"""
    word = None
    doc = None
    try:
        word = win32.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        doc = word.Documents.Open(os.path.abspath(doc_path))
        doc.SaveAs(os.path.abspath(docx_path), FileFormat=16)
        print(green(f"  ✓ Word COM 转换成功：{doc_path} → {docx_path}"))
        return docx_path
    except Exception as e:
        print(red(f"  ✗ Word COM 转换失败：{e}"))
        return None
    finally:
        if doc:
            doc.Close()
        if word:
            word.Quit()
        time.sleep(0.5)


def replace_in_docx(docx_path: str, find_text: str, replace_text: str) -> int:
    """在 docx 中查找并替换文本"""
    doc = Document(docx_path)
    count = 0

    def _replace_in_paragraph(para):
        nonlocal count
        full_text = para.text
        if find_text not in full_text:
            return
        for run_batch_replace in para.runs:
            if find_text in run_batch_replace.text:
                run_batch_replace.text = run_batch_replace.text.replace(find_text, replace_text)
                count += 1
                return
        combined = "".join(r.text for r in para.runs)
        if find_text in combined:
            new_text = combined.replace(find_text, replace_text)
            if para.runs:
                para.runs[0].text = new_text
                for r in para.runs[1:]:
                    r.text = ""
                count += 1

    for para in doc.paragraphs:
        _replace_in_paragraph(para)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _replace_in_paragraph(para)

    if count > 0:
        doc.save(docx_path)
    return count


def process_word_file(file_path: str, find_text: str, replace_text: str, base_dir: str) -> int:
    """处理 Word 文件"""
    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        print(red(f"  ✗ 文件不存在：{file_path}"))
        return 0

    ext = Path(file_path).suffix.lower()

    if ext == ".docx":
        br_backup_file(file_path, base_dir)
        return replace_in_docx(file_path, find_text, replace_text)

    elif ext == ".doc":
        print(yellow(f"  ⚠ .doc 格式，正在转换..."))
        br_backup_file(file_path, base_dir)

        converted = convert_doc_to_docx(file_path)
        if not converted:
            return 0

        count = replace_in_docx(converted, find_text, replace_text)

        if count > 0:
            print(green(f"  ✓ 已生成 .docx 文件：{converted}"))
            if KEEP_CONVERTED_FILE:
                print(yellow(f"  ℹ 原文件保留：{file_path}"))
            else:
                try:
                    os.remove(file_path)
                    print(yellow(f"  ℹ 已删除原文件：{file_path}"))
                except OSError:
                    print(yellow(f"  ⚠ 无法删除原文件：{file_path}"))

        return count

    else:
        print(red(f"  ✗ 不支持的文件格式：{ext}（仅支持 .doc / .docx）"))
        return 0


# ════════════════════════════════════════════════════════════
# Excel 文档处理模块
# ════════════════════════════════════════════════════════════

def convert_xls_to_xlsx(xls_path: str) -> str | None:
    """将 .xls 转为 .xlsx"""
    xlsx_path = os.path.splitext(xls_path)[0] + ".xlsx"

    if os.path.exists(xlsx_path):
        print(yellow(f"  ⚠ .xlsx 文件已存在，跳过转换：{xlsx_path}"))
        return xlsx_path

    if not WIN32_AVAILABLE:
        print(red("  ✗ 无法转换 .xls 文件，缺少 pywin32"))
        print(yellow("  💡 安装方法：pip install pywin32（需安装 Microsoft Excel）"))
        return None

    return _convert_xls_with_excel_com(xls_path, xlsx_path)


def _convert_xls_with_excel_com(xls_path: str, xlsx_path: str) -> str | None:
    """使用 Microsoft Excel COM 转换"""
    excel = None
    wb = None
    try:
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(os.path.abspath(xls_path))
        wb.SaveAs(os.path.abspath(xlsx_path), FileFormat=51)
        print(green(f"  ✓ Excel COM 转换成功：{xls_path} → {xlsx_path}"))
        return xlsx_path
    except Exception as e:
        print(red(f"  ✗ Excel COM 转换失败：{e}"))
        return None
    finally:
        if wb:
            wb.Close()
        if excel:
            excel.Quit()
        time.sleep(0.5)


def replace_in_xlsx(xlsx_path: str, find_text: str, replace_text: str) -> int:
    """在 xlsx 中查找并替换文本"""
    wb = br_openpyxl.load_workbook(xlsx_path)
    count = 0

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue

                cell_value_str = str(cell.value)
                if find_text in cell_value_str:
                    new_value = cell_value_str.replace(find_text, replace_text)

                    # 尝试保持原数据类型
                    if isinstance(cell.value, (int, float)):
                        try:
                            new_value = type(cell.value)(new_value)
                        except ValueError:
                            pass

                    cell.value = new_value
                    count += 1

    if count > 0:
        wb.save(xlsx_path)

    wb.close()
    return count


def process_excel_file(file_path: str, find_text: str, replace_text: str, base_dir: str) -> int:
    """处理 Excel 文件"""
    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        print(red(f"  ✗ 文件不存在：{file_path}"))
        return 0

    ext = Path(file_path).suffix.lower()

    if ext == ".xlsx":
        br_backup_file(file_path, base_dir)
        return replace_in_xlsx(file_path, find_text, replace_text)

    elif ext == ".xls":
        print(yellow(f"  ⚠ .xls 格式，正在转换..."))
        br_backup_file(file_path, base_dir)

        converted = convert_xls_to_xlsx(file_path)
        if not converted:
            return 0

        count = replace_in_xlsx(converted, find_text, replace_text)

        if count > 0:
            print(green(f"  ✓ 已生成 .xlsx 文件：{converted}"))
            if KEEP_CONVERTED_FILE:
                print(yellow(f"  ℹ 原文件保留：{file_path}"))
            else:
                try:
                    os.remove(file_path)
                    print(yellow(f"  ℹ 已删除原文件：{file_path}"))
                except OSError:
                    print(yellow(f"  ⚠ 无法删除原文件：{file_path}"))

        return count

    else:
        print(red(f"  ✗ 不支持的文件格式：{ext}（仅支持 .xls / .xlsx）"))
        return 0


# ════════════════════════════════════════════════════════════
# 统一处理接口
# ════════════════════════════════════════════════════════════

def br_get_file_type(file_path: str) -> str:
    """判断文件类型：word / excel / unknown"""
    ext = Path(file_path).suffix.lower()
    if ext in (".doc", ".docx"):
        return "word"
    elif ext in (".xls", ".xlsx"):
        return "excel"
    return "unknown"


def process_file(file_path: str, find_text: str, replace_text: str, base_dir: str) -> int:
    """统一处理文件入口"""
    file_type = br_get_file_type(file_path)

    if file_type == "word":
        return process_word_file(file_path, find_text, replace_text, base_dir)
    elif file_type == "excel":
        return process_excel_file(file_path, find_text, replace_text, base_dir)
    else:
        ext = Path(file_path).suffix.lower()
        print(red(f"  ✗ 不支持的文件格式：{ext}"))
        print(yellow("  ℹ 支持的格式：.doc, .docx, .xls, .xlsx"))
        return 0


# ─── 主流程 ───────────────────────────────────────────────────
def run_rules(xlsx_path: str):
    """读取 Excel 并执行批量替换"""
    if not _load_dependencies():
        return
    xlsx_path = os.path.abspath(xlsx_path)
    if not os.path.exists(xlsx_path):
        print(red(f"❌ 文件不存在：{xlsx_path}"))
        return

    # 检查转换能力
    if not ASPOSE_WORDS_AVAILABLE and not WIN32_AVAILABLE:
        print(yellow("⚠ 提示：无法转换 .doc 文件（缺少转换工具）"))
        print(yellow("   推荐：pip install aspose-words-foss"))
        print()

    if not WIN32_AVAILABLE:
        print(yellow("⚠ 提示：无法转换 .xls 文件（缺少 pywin32）"))
        print(yellow("   安装：pip install pywin32（需安装 Microsoft Excel）"))
        print()

    base_dir = os.path.dirname(xlsx_path)
    rules = read_rules(xlsx_path)

    if not rules:
        print(yellow("⚠ 未读取到任何替换规则（请检查 Excel 内容是否从第 2 行开始填写）"))
        return

    print(bold(f"\n📋 共读取 {len(rules)} 条替换规则"))
    print(f"   基准目录：{base_dir}\n")

    total_files = 0
    total_replacements = 0

    for i, rule in enumerate(rules, start=1):
        file_path = resolve_path(rule["file"], base_dir)
        find_text = rule["find"]
        replace_text = rule["replace"]

        print(cyan(f"[{i}/{len(rules)}] 文件：{rule['file']}"))
        print(f"       查找：{find_text!r}")
        print(f"       替换：{replace_text!r}")

        count = process_file(file_path, find_text, replace_text, base_dir)
        if count > 0:
            print(green(f"       ✓ 替换了 {count} 处"))
            total_files += 1
            total_replacements += count
        else:
            print(yellow(f"       - 未找到匹配内容或处理失败"))
        print()

    print(bold("=" * 50))
    print(green(f"✅ 完成！共修改 {total_files} 个文件，替换 {total_replacements} 处"))
    print(bold("=" * 50))


# ─── 终端交互 ─────────────────────────────────────────────────
def interactive():
    """交互式终端界面"""
    print(bold("\n" + "=" * 60))
    print(bold("   📄 Office 文档批量替换工具"))
    print(bold("=" * 60))
    print()
    print("Excel 规则文件格式（第 1 行为标题，数据从第 2 行开始）：")
    print(cyan("  A 列：待修改文件路径（支持绝对路径和相对路径）"))
    print(cyan("  B 列：查找内容"))
    print(cyan("  C 列：替换内容"))
    print()
    print(yellow("📋 支持的文件格式："))
    print("  • Word:  .doc, .docx（段落 + 表格）")
    print("  • Excel: .xls, .xlsx（所有工作表单元格）")
    print()
    print(yellow("📦 转换方案："))
    print("  • Word:  Aspose.Words FOSS（推荐）/ Microsoft Word COM")
    print("  • Excel: Microsoft Excel COM")
    print()
    print(yellow("💡 提示："))
    print("  • 自动备份原文件到 _backup 目录")
    print("  • 支持混合处理 Word 和 Excel 文件")
    print("  • 输入文件路径时，可直接拖拽文件到终端")
    print()

    while True:
        xlsx_path = input(bold("请输入 Excel 规则文件路径（q 退出）：")).strip()

        if xlsx_path.lower() in ("q", "quit", "exit"):
            print("返回主菜单。")
            break

        xlsx_path = xlsx_path.strip("'\"")

        if not xlsx_path:
            print(yellow("⚠ 路径不能为空，请重新输入"))
            continue

        xlsx_path = os.path.expanduser(xlsx_path)

        if not os.path.exists(xlsx_path):
            print(red(f"❌ 文件不存在：{xlsx_path}"))
            continue

        if not xlsx_path.lower().endswith(".xlsx"):
            print(yellow("⚠ 提示：文件扩展名不是 .xlsx，将尝试读取..."))

        print()
        run_rules(xlsx_path)
        print()

        again = input(bold("是否继续处理其他文件？(y/N)：")).strip().lower()
        if again not in ("y", "yes"):
            break
        print()


def run_batch_replace():
    """统一菜单入口（菜单 1）。"""
    interactive()


# ════════════════════════════════════════════════════════════════
# 菜单 2：Excel/Word 文档拆分
# ════════════════════════════════════════════════════════════════
# Excel/Word 文档拆分（菜单 2）。
#
# 仅支持 .xlsx / .docx；旧格式 .xls / .doc 请先用菜单 5 转换。

def es_get_file_type(file_path):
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
                    for run_excel_split in elem.runs:
                        new_run = new_para.add_run(run_excel_split.text)
                        if run_excel_split.bold:
                            new_run.bold = True
                        if run_excel_split.italic:
                            new_run.italic = True
                        if run_excel_split.underline:
                            new_run.underline = True
                        if run_excel_split.font.size:
                            new_run.font.size = run_excel_split.font.size
                        if run_excel_split.font.name:
                            new_run.font.name = run_excel_split.font.name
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


def run_excel_split():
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
    file_type = es_get_file_type(file_path)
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


# ════════════════════════════════════════════════════════════════
# 菜单 3：解除 Excel 工作表保护
# ════════════════════════════════════════════════════════════════
# 解除 Excel 工作表保护（菜单 3）。
#
# 支持 .xlsx / .xlsm（ZIP 结构，移除 sheetProtection 标签）；
# .xls 为实验性支持（BIFF 字节扫描，操作前自动备份）；
# .xlsb 为二进制格式，不支持，请先另存为 .xlsx/.xlsm。

def get_file_path():
    """终端交互：获取用户输入的 Excel 文件路径"""
    while True:
        path = input("\n请输入 Excel 文件路径（可直接拖拽文件到终端，q 返回主菜单）：").strip()
        if path.lower() in ("q", "quit", "exit"):
            return None

        # 去除 macOS/Linux 拖拽文件时可能带的引号和转义反斜杠
        path = path.strip('"').strip("'")
        path = path.replace("\\ ", " ")

        if not os.path.exists(path):
            print(f"[错误] 文件不存在：{path}")
            print("请检查路径是否正确，重新输入。")
            continue

        if path.lower().endswith('.xlsb'):
            print("[错误] 不支持 .xlsb（二进制工作簿格式），无法用 ZIP 方式处理。")
            print("请先在 Excel/WPS 中另存为 .xlsx 或 .xlsm 后再使用本工具。")
            return None
        if not path.lower().endswith(('.xlsx', '.xlsm', '.xls')):
            print(f"[错误] 不支持的文件格式：{os.path.splitext(path)[1]}")
            print("本工具支持 .xlsx / .xlsm 格式，.xls 为实验性支持。")
            continue

        return os.path.abspath(path)


def is_xls_file(path):
    """检测文件是否为 .xls 二进制格式"""
    return path.lower().endswith('.xls')


def remove_xls_protection(src_path, output_path=None):
    """
    移除 .xls 文件的工作表保护

    .xls 文件使用 BIFF (Binary Interchange File Format) 格式。
    工作表保护由 PROTECT 记录 (0x0012) 和 SHEETPROTECTION 记录控制。
    通过修改这些记录可以移除保护。

    BIFF 记录结构：类型(2字节) + 长度(2字节) + 数据
    PROTECT 记录: 0x0012, 长度2字节, 数据为 0x0000(未保护) 或 0x0001(已保护)
    """
    if output_path is None:
        output_path = src_path

    with open(src_path, 'rb') as f:
        data = bytearray(f.read())

    # 验证是否为有效的 .xls 文件（OLE 复合文档）
    # OLE 文件以 D0 CF 11 E0 A1 B1 1A E1 开头
    if data[:8] != b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1':
        print("[错误] 不是有效的 .xls 文件格式。")
        return False

    protect_count = 0
    sheet_protection_count = 0
    pos = 0
    total_size = len(data)

    # 扫描整个文件，查找并修改 PROTECT 记录 (0x0012)
    # 注意：.xls 文件可能嵌入在 OLE 复合文档中，所以需要扫描整个文件
    while pos < total_size - 4:
        # 查找 PROTECT 记录类型 0x0012
        if data[pos:pos+2] == b'\x12\x00':
            record_length = struct.unpack('<H', data[pos+2:pos+4])[0]
            if record_length == 2 and pos + 6 <= total_size:
                # 检查当前保护状态
                protect_value = struct.unpack('<H', data[pos+4:pos+6])[0]
                if protect_value == 0x0001:
                    # 修改为未保护状态
                    data[pos+4:pos+6] = struct.pack('<H', 0x0000)
                    protect_count += 1
                    print(f"  [PROTECT] 偏移 {pos}: 已移除保护标记")
        pos += 1

    # 同时查找 SHEETPROTECTION 记录 (0x0867)
    # 该记录包含密码哈希等信息，移除它可以清除保护
    pos = 0
    while pos < total_size - 4:
        if data[pos:pos+2] == b'\x67\x08':  # 0x0867 小端序
            record_length = struct.unpack('<H', data[pos+2:pos+4])[0]
            if pos + 4 + record_length <= total_size:
                # 将整个记录替换为空记录（或跳过）
                # 更安全的做法是清零记录内容
                for i in range(record_length):
                    data[pos+4+i] = 0
                sheet_protection_count += 1
                print(f"  [SHEETPROTECTION] 偏移 {pos}: 已清除保护信息")
        pos += 1

    if protect_count == 0 and sheet_protection_count == 0:
        print("[提示] 未在工作表中检测到保护设置。")
        return False

    # 写入修改后的文件
    with open(output_path, 'wb') as f:
        f.write(data)

    print(f"[完成] 共移除 {protect_count} 个 PROTECT 记录，清除 {sheet_protection_count} 个 SHEETPROTECTION 记录。")
    return True


def eu_backup_file(src_path):
    """备份原文件"""
    backup_path = src_path + ".backup"
    if os.path.exists(backup_path):
        resp = input(f"\n备份文件已存在：{backup_path}\n是否覆盖？(y/n): ").strip().lower()
        if resp != 'y':
            backup_path = src_path + f".backup_{time.strftime('%Y%m%d_%H%M%S')}"
    shutil.copy2(src_path, backup_path)
    print(f"[完成] 原文件已备份至：{backup_path}")
    return backup_path


def get_sheet_files(extracted_dir):
    """获取所有工作表 XML 文件"""
    worksheets_dir = os.path.join(extracted_dir, "xl", "worksheets")
    if not os.path.isdir(worksheets_dir):
        return []

    sheets = []
    for f in sorted(os.listdir(worksheets_dir)):
        if f.endswith('.xml'):
            sheets.append(os.path.join(worksheets_dir, f))
    return sheets


def get_sheet_names(extracted_dir):
    """从 workbook.xml 中读取工作表名称"""
    names = {}
    wb_path = os.path.join(extracted_dir, "xl", "workbook.xml")
    if not os.path.exists(wb_path):
        return names

    try:
        with open(wb_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # 匹配 <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
        pattern = r'<sheet\s+[^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"'
        for match in re.finditer(pattern, content):
            names[match.group(2)] = match.group(1)
    except Exception:
        pass

    return names


def map_rids_to_sheets(extracted_dir):
    """将 rId 映射到具体的 sheet XML 文件"""
    rid_map = {}
    rels_path = os.path.join(extracted_dir, "xl", "_rels", "workbook.xml.rels")
    if not os.path.exists(rels_path):
        return rid_map

    try:
        with open(rels_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # 匹配 Relationship Id="rId1" Target="worksheets/sheet1.xml"
        pattern = r'<Relationship\s+Id="(rId\d+)"[^>]*Target="([^"]*worksheets/[^"]+)"'
        for match in re.finditer(pattern, content):
            rid_map[match.group(1)] = match.group(2)
    except Exception:
        pass

    return rid_map


def analyze_protection(sheet_path):
    """分析单个工作表的保护状态"""
    with open(sheet_path, 'r', encoding='utf-8') as f:
        content = f.read()

    # 查找 <sheetProtection .../>、<sheetProtection/> 或成对标签
    match = re.search(r'<sheetProtection(?:\s[^>]*)?(?:/>|>.*?</sheetProtection>)', content, re.DOTALL)
    if match:
        return True, match.group(0)
    return False, None


def remove_protection(sheet_path):
    """移除单个工作表的保护标签"""
    with open(sheet_path, 'r', encoding='utf-8') as f:
        content = f.read()

    original = content

    # 移除 <sheetProtection .../>、<sheetProtection/> 或成对标签
    content = re.sub(r'\s*<sheetProtection(?:\s[^>]*)?(?:/>|>.*?</sheetProtection>)\s*', '\n', content, flags=re.DOTALL)

    if content == original:
        return False

    with open(sheet_path, 'w', encoding='utf-8') as f:
        f.write(content)

    return True


def repack_xlsx(extracted_dir, output_path):
    """将解压后的文件夹重新打包为 xlsx"""
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for root, dirs, files in os.walk(extracted_dir):
            for file in files:
                file_path = os.path.join(root, file)
                arcname = os.path.relpath(file_path, extracted_dir).replace(os.sep, '/')
                zout.write(file_path, arcname)


def run_excel_unprotect():
    print("=" * 56)
    print("       Excel 工作表保护移除工具")
    print("=" * 56)
    print()
    print("功能说明：")
    print("  - 移除 Excel 文件的工作表保护（编辑限制）")
    print("  - 支持 .xlsx / .xlsm；.xls 为实验性支持（字节扫描）")
    print("  - 不支持 .xlsb，请先另存为 .xlsx/.xlsm")
    print("  - 操作前会自动备份原文件")
    print("  - 仅移除保护标签，不影响其他内容")
    print()
    print("-" * 56)

    # ========== 步骤 1：获取文件路径 ==========
    src_path = get_file_path()
    if not src_path:
        return
    file_dir = os.path.dirname(src_path)
    file_name = os.path.basename(src_path)
    name_part, ext_part = os.path.splitext(file_name)

    print(f"\n[读取] 正在分析文件：{file_name}")

    # ========== 步骤 2：备份原文件 ==========
    backup_path = eu_backup_file(src_path)

    # ========== 步骤 3：处理 .xls 格式（二进制格式） ==========
    if is_xls_file(src_path):
        print("[格式] 检测到 .xls 二进制格式文件")
        print("[处理] 正在移除工作表保护...")

        try:
            success = remove_xls_protection(src_path)

            if success:
                print(f"\n[输出] 文件已修改：{src_path}")
                print(f"[备份] 原文件备份于：{backup_path}")
            else:
                # 如果没有需要移除的保护，删除备份
                if os.path.exists(backup_path):
                    os.remove(backup_path)
                    print("[清理] 已删除多余备份文件")

            print("\n" + "=" * 56)
            print("  操作完成！你可以用 Excel 打开文件验证。")
            print("=" * 56)

        except PermissionError:
            print("\n[错误] 文件被占用或无写入权限。")
            print("请关闭 Excel 后重试。")
        except Exception as e:
            print(f"\n[错误] 发生异常：{e}")
            print("原始文件未被修改，备份文件仍然可用。")

        return

    # ========== 步骤 4：解压 xlsx（ZIP 格式） ==========
    temp_dir = tempfile.mkdtemp(prefix="excel_unprotect_")
    print(f"[解压] 临时目录：{temp_dir}")

    try:
        with zipfile.ZipFile(src_path, 'r') as zin:
            zin.extractall(temp_dir)
        print("[解压] 完成")

        # ========== 步骤 4：查找并分析所有工作表 ==========
        sheet_files = get_sheet_files(temp_dir)
        if not sheet_files:
            print("\n[错误] 未找到任何工作表文件，文件可能已损坏。")
            return

        sheet_names = get_sheet_names(temp_dir)
        rid_map = map_rids_to_sheets(temp_dir)

        # 反向映射：文件名 -> 工作表名
        file_to_name = {}
        for rid, target in rid_map.items():
            sheet_file_name = os.path.basename(target)
            ws_name = sheet_names.get(rid, sheet_file_name)
            file_to_name[sheet_file_name] = ws_name

        print(f"\n[分析] 共发现 {len(sheet_files)} 个工作表：")
        print("-" * 56)

        protected_sheets = []

        for idx, sheet_path in enumerate(sheet_files, 1):
            sheet_file = os.path.basename(sheet_path)
            display_name = file_to_name.get(sheet_file, sheet_file)

            is_protected, protection_tag = analyze_protection(sheet_path)

            if is_protected:
                # 尝试提取密码哈希信息
                pwd_match = re.search(r'password="([^"]*)"', protection_tag)
                hash_info = f" (密码哈希: {pwd_match.group(1)})" if pwd_match else ""
                print(f"  {idx}. {display_name}  🔒 已保护{hash_info}")
                protected_sheets.append((idx, sheet_path, display_name))
            else:
                print(f"  {idx}. {display_name}  ✅ 未保护")

        # ========== 步骤 5：确认是否继续 ==========
        if not protected_sheets:
            print("\n[结果] 所有工作表均未设置保护，无需处理。")
            # 删除临时文件和备份
            shutil.rmtree(temp_dir, ignore_errors=True)
            if os.path.exists(backup_path):
                os.remove(backup_path)
                print("[清理] 已删除多余备份文件")
            return

        print(f"\n[提示] 共 {len(protected_sheets)} 个工作表设置了保护。")

        # ========== 步骤 6：选择移除方式 ==========
        print("\n请选择操作：")
        print("  1. 移除所有工作表的保护")
        print("  2. 选择特定工作表移除保护")

        while True:
            choice = input("\n请输入选项 (1/2): ").strip()
            if choice in ('1', '2'):
                break
            print("输入无效，请输入 1 或 2。")

        target_sheets = []

        if choice == '1':
            target_sheets = protected_sheets
        else:
            print("\n可移除保护的工作表：")
            for idx, path, name in protected_sheets:
                print(f"  [{idx}] {name}")

            while True:
                raw = input("\n请输入要移除保护的工作表编号（多个用逗号分隔，如 1,2,3）：").strip()
                try:
                    indices = [int(x.strip()) for x in raw.split(',')]
                    target_sheets = [
                        (idx, path, name) for idx, path, name in protected_sheets
                        if idx in indices
                    ]
                    if not target_sheets:
                        print("未匹配到有效编号，请重新输入。")
                        continue
                    break
                except ValueError:
                    print("输入格式错误，请输入数字，多个用逗号分隔。")

        # ========== 步骤 7：执行移除 ==========
        print("\n" + "-" * 56)
        print("[处理] 正在移除保护...")

        success_count = 0
        for idx, sheet_path, display_name in target_sheets:
            if remove_protection(sheet_path):
                print(f"  ✅ {display_name} — 保护已移除")
                success_count += 1
            else:
                print(f"  ⚠️  {display_name} — 移除失败")

        if success_count == 0:
            print("\n[结果] 未成功移除任何保护。")
            return

        # ========== 步骤 8：选择输出方式 ==========
        print(f"\n[完成] 成功移除 {success_count} 个工作表的保护。")
        print("\n请选择输出方式：")
        print(f"  1. 覆盖原文件（备份已保存在：{backup_path}）")
        print(f"  2. 保存为新文件：{name_part}_unprotected{ext_part}")

        while True:
            out_choice = input("\n请输入选项 (1/2): ").strip()
            if out_choice in ('1', '2'):
                break
            print("输入无效，请输入 1 或 2。")

        if out_choice == '1':
            output_path = src_path
        else:
            output_path = os.path.join(file_dir, f"{name_part}_unprotected{ext_part}")
            # 如果文件已存在，询问是否覆盖
            if os.path.exists(output_path):
                resp = input(f"\n文件 {os.path.basename(output_path)} 已存在，是否覆盖？(y/n): ").strip().lower()
                if resp != 'y':
                    output_path = os.path.join(file_dir, f"{name_part}_unprotected_{time.strftime('%Y%m%d_%H%M%S')}{ext_part}")

        repack_xlsx(temp_dir, output_path)
        print(f"\n[输出] 文件已保存至：{output_path}")

        # ========== 步骤 9：清理备份的确认 ==========
        if out_choice == '2':
            resp = input("\n是否删除备份文件？(y/n): ").strip().lower()
            if resp == 'y' and os.path.exists(backup_path):
                os.remove(backup_path)
                print("[清理] 备份文件已删除")

        print("\n" + "=" * 56)
        print("  操作完成！你可以用 Excel 打开文件验证。")
        print("=" * 56)

    except zipfile.BadZipFile:
        print("\n[错误] 文件不是有效的 ZIP/XLSX 格式，文件可能已损坏。")
        print("建议用 Excel 打开后重新另存为 .xlsx 格式再尝试。")
    except PermissionError:
        print("\n[错误] 文件被占用或无写入权限。")
        print("请关闭 Excel 后重试。")
    except Exception as e:
        print(f"\n[错误] 发生异常：{e}")
        print("原始文件未被修改，备份文件仍然可用。")
    finally:
        # 清理临时目录
        shutil.rmtree(temp_dir, ignore_errors=True)


# ════════════════════════════════════════════════════════════════
# 菜单 4：批量重命名 Excel 工作表
# ════════════════════════════════════════════════════════════════
# 批量重命名 Excel 工作表（菜单 4）。
#
# 直接改写 xlsx/xlsm 的 workbook.xml，并同步更新公式与定义名中的
# 工作表引用；保存前校验非法字符、31 字符上限与重名。

def load_workbook_info(file_path):
    info = {
        'sheets': [],
        'has_images': False,
        'image_count': 0
    }
    
    with zipfile.ZipFile(file_path, 'r') as z:
        wb_content = z.read('xl/workbook.xml').decode('utf-8')
        
        sheets = re.findall(r'<sheet[^>]*name="([^"]*)"[^>]*/>', wb_content)
        info['sheets'] = [html.unescape(s) for s in sheets]
        
        media_files = [n for n in z.namelist() if n.startswith('xl/media/') and n.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp'))]
        info['has_images'] = len(media_files) > 0
        info['image_count'] = len(media_files)
    
    return info


ILLEGAL_SHEET_CHARS = set("[]:*?/\\")


def validate_rename_map(sheets, rename_map):
    """校验重命名结果，返回错误信息列表（空列表表示通过）。"""
    errors = []
    final_names = [rename_map.get(s, s) for s in sheets]
    seen = {}
    for old, new in zip(sheets, final_names):
        if not new.strip():
            errors.append(f"'{old}' 的新名称为空")
            continue
        if len(new) > 31:
            errors.append(f"'{new}' 超过 31 个字符（{len(new)} 个）")
        bad = sorted(ILLEGAL_SHEET_CHARS.intersection(new))
        if bad:
            errors.append(f"'{new}' 含非法字符: {' '.join(bad)}")
        if new.startswith("'") or new.endswith("'"):
            errors.append(f"'{new}' 不能以单引号开头或结尾")
        if new.lower() == "history":
            errors.append("'History' 是 Excel 保留名称，不能使用")
        key = new.lower()
        if key in seen:
            errors.append(f"新名称 '{new}' 与 '{seen[key]}' 重名")
        else:
            seen[key] = new
    return errors


def _sheet_ref(name):
    """公式中引用工作表名：需要时加单引号（中文名可不加）。"""
    name = name or ""
    needs_quote = (
        not name
        or re.search(r"[\s'!:,\[\]*?/\\()+\-=<>&^%;\"{}]", name)
        or name[0].isdigit()
        or re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", name)  # 形似单元格引用
        or re.fullmatch(r"[Rr][0-9]+[Cc][0-9]+", name)
    )
    if not needs_quote:
        return name
    return "'" + name.replace("'", "''") + "'"


def _ncr_variants(text):
    """同一文本的 XML 数字字符引用写法（部分工具会把中文写成 &#25968; 形式）。"""
    dec = "".join(c if ord(c) < 128 else f"&#{ord(c)};" for c in text)
    hex_ = "".join(c if ord(c) < 128 else f"&#x{ord(c):X};" for c in text)
    return {text, dec, hex_}


def _update_sheet_references(content, rename_map):
    """同步更新公式/定义名中的工作表引用（旧名!、'旧名'!、三维引用等）。"""
    for old, new in sorted(rename_map.items(), key=lambda kv: len(kv[0]), reverse=True):
        if old == new:
            continue
        quoted_old = "'" + old.replace("'", "''") + "'"
        variants = set()
        for v in (quoted_old, html.escape(quoted_old, quote=False)):
            variants |= _ncr_variants(v)
        for variant in variants:
            content = content.replace(variant + "!", _sheet_ref(new) + "!")
            # 三维引用 'Sheet1:Sheet3'!
            content = content.replace(variant[:-1] + ":", "'" + new.replace("'", "''") + ":")
            content = content.replace(":" + variant[1:] + "!", ":" + new.replace("'", "''") + "'!")
        if _sheet_ref(old) == old:
            for variant in sorted(_ncr_variants(old), key=len, reverse=True):
                # 边界检查避免把新名中包含的旧名再次替换（如 数据表 -> 新数据表）
                lookbehind = r"(?<![\w.;])" if variant.startswith("&") else r"(?<![\w.])"
                content = re.sub(
                    lookbehind + re.escape(variant) + r"(?=[!:])",
                    lambda m: _sheet_ref(new),
                    content,
                )
    return content


def rename_sheets_in_xlsx(file_path, rename_map):
    rename_map = {o: n for o, n in rename_map.items() if o != n}
    if not rename_map:
        return
    info = load_workbook_info(file_path)
    errors = validate_rename_map(info['sheets'], rename_map)
    if errors:
        raise ValueError("工作表新名称校验不通过：\n  - " + "\n  - ".join(errors))

    temp_path = file_path + '.tmp'
    with zipfile.ZipFile(file_path, 'r') as z_in:
        with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.namelist():
                content = z_in.read(item)
                if item == 'xl/workbook.xml':
                    text = content.decode('utf-8')
                    for old_name, new_name in rename_map.items():
                        old_attr = _xml_escape(old_name, {'"': '&quot;'})
                        new_attr = _xml_escape(new_name, {'"': '&quot;'})
                        text = re.sub(
                            r'(<sheet[^>]*name=")' + re.escape(old_attr) + r'(")',
                            lambda m: m.group(1) + new_attr + m.group(2),
                            text,
                        )
                    # 定义名（definedNames）中的引用
                    text = _update_sheet_references(text, rename_map)
                    content = text.encode('utf-8')
                elif (
                    (item.startswith('xl/worksheets/') and item.endswith('.xml'))
                    or item == 'xl/calcChain.xml'
                ):
                    # 公式中的工作表引用（不处理 sharedStrings，避免改动单元格文本）
                    text = content.decode('utf-8')
                    text = _update_sheet_references(text, rename_map)
                    content = text.encode('utf-8')
                elif item.startswith('xl/externalLinks/') and item.endswith('.xml'):
                    text = content.decode('utf-8')
                    for old_name, new_name in rename_map.items():
                        old_attr = _xml_escape(old_name, {'"': '&quot;'})
                        new_attr = _xml_escape(new_name, {'"': '&quot;'})
                        text = text.replace(
                            f'<sheetName val="{old_attr}"/>',
                            f'<sheetName val="{new_attr}"/>',
                        )
                    content = text.encode('utf-8')
                z_out.writestr(item, content)
    os.replace(temp_path, file_path)


def batch_rename(sheets, old_prefix="", new_prefix="", old_suffix="", new_suffix="", replace_map=None):
    rename_map = {}
    print("\n=== 批量重命名 ===")
    
    for sheet in sheets:
        new_name = sheet
        if old_prefix and sheet.startswith(old_prefix):
            new_name = new_prefix + new_name[len(old_prefix):]
        if old_suffix and sheet.endswith(old_suffix):
            new_name = new_name[:-len(old_suffix)] + new_suffix
        if replace_map:
            for old_str, new_str in replace_map.items():
                new_name = new_name.replace(old_str, new_str)
        
        if new_name != sheet:
            rename_map[sheet] = new_name
            print(f"  '{sheet}' -> '{new_name}'")
    
    return rename_map


def batch_add_chars(sheets, position, chars, direction="before"):
    rename_map = {}
    print(f"\n=== 批量添加字符 ===")
    print(f"位置: {position}, 字符: '{chars}', 方向: {direction}")
    
    for sheet in sheets:
        if 0 <= position <= len(sheet):
            # before：在第 position 个字符前插入；after：在第 position 个字符后插入
            insert_at = position if direction == "before" else min(position + 1, len(sheet))
            new_name = sheet[:insert_at] + chars + sheet[insert_at:]
            if new_name != sheet:
                rename_map[sheet] = new_name
                print(f"  '{sheet}' -> '{new_name}'")
        else:
            print(f"  位置超出范围 '{sheet}' (长度: {len(sheet)})")
    
    return rename_map


def batch_delete_chars(sheets, position, count, direction="forward"):
    rename_map = {}
    print(f"\n=== 批量删除字符 ===")
    print(f"起始位置: {position}, 删除数量: {count}, 方向: {direction}")
    
    for sheet in sheets:
        if position < 0 or position >= len(sheet):
            print(f"  位置无效 '{sheet}' (长度: {len(sheet)})")
            continue
        
        if direction == "forward":
            end_pos = min(position + count, len(sheet))
            new_name = sheet[:position] + sheet[end_pos:]
        else:
            start_pos = max(0, position - count + 1)
            new_name = sheet[:start_pos] + sheet[position + 1:]
        
        if new_name != sheet:
            rename_map[sheet] = new_name
            print(f"  '{sheet}' -> '{new_name}'")
    
    return rename_map


def list_sheets(sheets):
    print("\n当前Sheet列表:")
    for i, name in enumerate(sheets):
        print(f"  {i + 1}. {name}")


def run_sheet_rename():
    print("=" * 50)
    print("Excel Sheet 批量重命名工具 (WPS兼容版)")
    print("=" * 50)
    
    file_path = input("\n请输入Excel文件路径（.xlsx/.xlsm，q 返回主菜单）: ").strip().strip('"').strip("'")
    if file_path.lower() in ("q", "quit", "exit", ""):
        return
    file_path = os.path.expanduser(file_path)
    if not file_path.lower().endswith((".xlsx", ".xlsm")):
        print("仅支持 .xlsx / .xlsm 格式。")
        return
    
    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return
    
    try:
        info = load_workbook_info(file_path)
    except Exception as e:
        print(f"加载文件失败: {e}")
        return
    
    sheets = info['sheets']
    
    if info['has_images']:
        print(f"\n检测到 {info['image_count']} 张图片，将使用安全模式保存")
    
    list_sheets(sheets)
    
    all_rename_map = {}
    
    while True:
        print("\n" + "-" * 40)
        print("请选择操作:")
        print("1. 批量重命名 (前缀/后缀/替换)")
        print("2. 批量在指定位置添加字符")
        print("3. 批量在指定位置删除字符")
        print("4. 查看当前Sheet列表")
        print("5. 撤销所有更改")
        print("6. 保存并退出")
        print("7. 不保存退出")
        
        choice = input("\n请输入选项 (1-7): ").strip()
        
        if choice == "1":
            print("\n重命名选项 (直接回车跳过):")
            old_prefix = input("  要替换的前缀: ").strip()
            new_prefix = input("  新的前缀: ").strip() if old_prefix else ""
            old_suffix = input("  要替换的后缀: ").strip()
            new_suffix = input("  新的后缀: ").strip() if old_suffix else ""
            
            replace_str = input("  要替换的字符串 (多个用逗号分隔，格式: 旧字符串=新字符串): ").strip()
            replace_map = {}
            if replace_str:
                for item in replace_str.split(","):
                    if "=" in item:
                        old, new = item.split("=", 1)
                        replace_map[old.strip()] = new.strip()
            
            current_sheets = [all_rename_map.get(s, s) for s in sheets]
            rename_map = batch_rename(current_sheets, old_prefix, new_prefix, old_suffix, new_suffix, replace_map if replace_map else None)
            
            for old, new in rename_map.items():
                original = [k for k, v in all_rename_map.items() if v == old]
                if original:
                    all_rename_map[original[0]] = new
                else:
                    for s in sheets:
                        if s == old and s not in all_rename_map:
                            all_rename_map[s] = new
                            break
            
            sheets = [all_rename_map.get(s, s) for s in info['sheets']]
            
        elif choice == "2":
            try:
                position = int(input("请输入插入位置 (从0开始): ").strip())
                chars = input("请输入要添加的字符: ").strip()
                direction = input("插入方向 (before=位置前/after=位置后) [before]: ").strip() or "before"
                
                rename_map = batch_add_chars(sheets, position, chars, direction)
                for old, new in rename_map.items():
                    original = [k for k, v in all_rename_map.items() if v == old]
                    if original:
                        all_rename_map[original[0]] = new
                    else:
                        for s in info['sheets']:
                            if s == old and s not in all_rename_map:
                                all_rename_map[s] = new
                                break
                
                sheets = [all_rename_map.get(s, s) for s in info['sheets']]
            except ValueError:
                print("请输入有效的数字!")
                
        elif choice == "3":
            try:
                position = int(input("请输入起始位置 (从0开始): ").strip())
                count = int(input("请输入要删除的字符数: ").strip())
                direction = input("删除方向 (forward=向后删除/backward=向前删除) [forward]: ").strip() or "forward"
                
                rename_map = batch_delete_chars(sheets, position, count, direction)
                for old, new in rename_map.items():
                    original = [k for k, v in all_rename_map.items() if v == old]
                    if original:
                        all_rename_map[original[0]] = new
                    else:
                        for s in info['sheets']:
                            if s == old and s not in all_rename_map:
                                all_rename_map[s] = new
                                break
                
                sheets = [all_rename_map.get(s, s) for s in info['sheets']]
            except ValueError:
                print("请输入有效的数字!")
                
        elif choice == "4":
            list_sheets(sheets)
            
        elif choice == "5":
            all_rename_map = {}
            sheets = info['sheets'].copy()
            print("已撤销所有更改")
            list_sheets(sheets)
            
        elif choice == "6":
            if not all_rename_map:
                print("没有更改需要保存")
                break
            
            errors = validate_rename_map(info['sheets'], all_rename_map)
            if errors:
                print("❌ 新名称校验不通过，未保存：")
                for err in errors:
                    print(f"  - {err}")
                continue
            print("提示：将同步更新公式与定义名中的工作表引用；图表、数据透视表等复杂引用建议保存后打开文件核对。")
            backup_path = file_path.rsplit('.', 1)[0] + '_backup.' + file_path.rsplit('.', 1)[1]
            shutil.copy(file_path, backup_path)
            print(f"已创建备份: {backup_path}")
            
            try:
                rename_sheets_in_xlsx(file_path, all_rename_map)
                print(f"文件已保存: {file_path}")
                print("操作完成!")
            except Exception as e:
                print(f"保存失败: {e}")
                print(f"可从备份恢复: {backup_path}")
            break
            
        elif choice == "7":
            if all_rename_map:
                confirm = input("确定不保存退出? (y/n): ").strip().lower()
                if confirm == "y":
                    print("已退出，未保存更改。")
                    break
            else:
                print("已退出")
                break
        else:
            print("无效选项，请重新输入!")


# ════════════════════════════════════════════════════════════════
# 菜单 5：Office 元数据与旧格式转换
# ════════════════════════════════════════════════════════════════
# Office 元数据查看/修改与旧格式转换（菜单 5）。
#
# 查看/修改 .docx/.xlsx 的作者与最后修改者；.doc/.xls 先经
# Microsoft Office COM / WPS COM / LibreOffice 转换为新格式再处理。
# 第三方库惰性导入：缺库时主菜单仍可打开。

def _load_docx():
    try:
        from docx import Document
    except ImportError as e:
        raise RuntimeError("缺少 python-docx，请先运行: pip install python-docx") from e
    return Document


def om_load_openpyxl():
    try:
        import openpyxl
    except ImportError as e:
        raise RuntimeError("缺少 openpyxl，请先运行: pip install openpyxl") from e
    return openpyxl


LEGACY_EXTS = {".doc", ".xls"}
MODERN_EXTS = {".docx", ".xlsx"}
ALL_EXTS = LEGACY_EXTS | MODERN_EXTS


def target_ext_for(src: Path) -> str:
    ext = src.suffix.lower()
    if ext in (".doc", ".docx"):
        return ".docx"
    if ext in (".xls", ".xlsx"):
        return ".xlsx"
    raise ValueError(f"不支持的文件格式: {ext}")


def get_docx_meta(file_path: Path) -> Tuple[Optional[str], Optional[str]]:
    doc = _load_docx()(str(file_path))
    props = doc.core_properties
    return props.author, props.last_modified_by


def set_docx_meta(
    file_path: Path,
    author: Optional[str],
    last_modified_by: Optional[str],
    output_path: Optional[Path] = None,
) -> None:
    doc = _load_docx()(str(file_path))
    props = doc.core_properties
    if author is not None:
        props.author = author
    if last_modified_by is not None:
        props.last_modified_by = last_modified_by
    target = output_path or file_path
    target.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(target))


def get_xlsx_meta(file_path: Path) -> Tuple[Optional[str], Optional[str]]:
    wb = om_load_openpyxl().load_workbook(str(file_path))
    props = wb.properties
    creator = props.creator
    last_mod_by = getattr(props, "lastModifiedBy", None)
    wb.close()
    return creator, last_mod_by


def set_xlsx_meta(
    file_path: Path,
    author: Optional[str],
    last_modified_by: Optional[str],
    output_path: Optional[Path] = None,
) -> None:
    wb = om_load_openpyxl().load_workbook(str(file_path))
    props = wb.properties
    if author is not None:
        props.creator = author
    if last_modified_by is not None:
        props.lastModifiedBy = last_modified_by
    target = output_path or file_path
    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(target))
    wb.close()


def read_meta(file_path: Path) -> Tuple[Optional[str], Optional[str]]:
    ext = file_path.suffix.lower()
    if ext == ".docx":
        return get_docx_meta(file_path)
    if ext == ".xlsx":
        return get_xlsx_meta(file_path)
    raise ValueError(f"需先转换为 .docx/.xlsx 再读取: {ext}")


def write_meta(
    file_path: Path,
    author: Optional[str],
    last_modified_by: Optional[str],
    output_path: Optional[Path] = None,
) -> None:
    ext = file_path.suffix.lower()
    if ext == ".docx":
        set_docx_meta(file_path, author, last_modified_by, output_path)
    elif ext == ".xlsx":
        set_xlsx_meta(file_path, author, last_modified_by, output_path)
    else:
        raise ValueError(f"不支持的文件格式: {ext}")


def find_libreoffice() -> Optional[str]:
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    if os.name == "nt":
        candidates = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for c in candidates:
            if Path(c).exists():
                return c
    return None


def has_com_app(prog_ids: Tuple[str, ...]) -> bool:
    if os.name != "nt":
        return False
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return False
    for prog_id in prog_ids:
        try:
            app = win32com.client.DispatchEx(prog_id)
            app.Quit()
            return True
        except Exception:
            continue
    return False


def convert_via_libreoffice(src: Path, dst: Path) -> None:
    soffice = find_libreoffice()
    if not soffice:
        raise RuntimeError("未检测到 LibreOffice (soffice)")
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        cmd = [
            soffice,
            "--headless",
            "--norestore",
            "--convert-to",
            dst.suffix.lstrip("."),
            "--outdir",
            str(tmp_dir),
            str(src),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        if res.returncode != 0:
            raise RuntimeError(f"LibreOffice 转换失败: {res.stderr.strip() or res.stdout.strip()}")
        produced = tmp_dir / f"{src.stem}{dst.suffix}"
        if not produced.exists():
            raise RuntimeError("LibreOffice 未生成目标文件")
        shutil.move(str(produced), str(dst))


def _convert_via_com(src: Path, dst: Path, prog_ids: Tuple[str, ...], kind: str) -> None:
    if os.name != "nt":
        raise RuntimeError("COM 转换仅支持 Windows")
    try:
        import win32com.client  # type: ignore
    except ImportError as e:
        raise RuntimeError("未安装 pywin32 (win32com)") from e

    dst.parent.mkdir(parents=True, exist_ok=True)
    app = None
    doc = None
    last_err = None
    for prog_id in prog_ids:
        try:
            app = win32com.client.DispatchEx(prog_id)
            app.DisplayAlerts = False
            if hasattr(app, "Visible"):
                app.Visible = False
            if kind == "word":
                doc = app.Documents.Open(str(src.resolve()), ReadOnly=True)
                # 16 = wdFormatXMLDocument (.docx)
                doc.SaveAs2(str(dst.resolve()), FileFormat=16)
                doc.Close(SaveChanges=False)
            elif kind == "excel":
                doc = app.Workbooks.Open(str(src.resolve()), ReadOnly=True)
                # 51 = xlOpenXMLWorkbook (.xlsx)
                doc.SaveAs(str(dst.resolve()), FileFormat=51)
                doc.Close(SaveChanges=False)
            else:
                raise ValueError(f"未知类型: {kind}")
            app.Quit()
            return
        except Exception as e:
            last_err = e
            try:
                if doc is not None:
                    doc.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
            doc = None
            app = None
    raise RuntimeError(f"COM ({'/'.join(prog_ids)}) 转换失败: {last_err}")


def convert_via_office(src: Path, dst: Path) -> None:
    ext = src.suffix.lower()
    if ext == ".doc":
        _convert_via_com(src, dst, ("Word.Application",), "word")
    elif ext == ".xls":
        _convert_via_com(src, dst, ("Excel.Application",), "excel")
    else:
        raise ValueError(f"不支持转换: {ext}")


def convert_via_wps(src: Path, dst: Path) -> None:
    ext = src.suffix.lower()
    if ext == ".doc":
        _convert_via_com(src, dst, ("KWPS.Application", "WPS.Application"), "word")
    elif ext == ".xls":
        _convert_via_com(src, dst, ("KET.Application", "ET.Application"), "excel")
    else:
        raise ValueError(f"不支持转换: {ext}")


def verify_converted(dst: Path) -> None:
    if not dst.exists() or dst.stat().st_size == 0:
        raise RuntimeError("转换后文件为空或不存在")
    ext = dst.suffix.lower()
    if ext == ".docx":
        doc = _load_docx()(str(dst))
        _ = doc.core_properties.author
    elif ext == ".xlsx":
        wb = om_load_openpyxl().load_workbook(str(dst), read_only=True)
        _ = wb.properties.creator
        wb.close()
    else:
        raise RuntimeError(f"校验不支持的格式: {ext}")


def build_backend_order(mode: str, src: Path) -> list[Tuple[str, Callable[[Path, Path], None]]]:
    backends = {
        "office": ("Microsoft Office COM", convert_via_office),
        "wps": ("WPS COM", convert_via_wps),
        "libreoffice": ("LibreOffice", convert_via_libreoffice),
    }
    if mode in backends:
        return [(mode, backends[mode][1])]

    # auto 模式：优先检测本机可用引擎，按兼容度排序
    order: list[Tuple[str, Callable[[Path, Path], None]]] = []
    if os.name == "nt":
        if src.suffix.lower() == ".doc":
            if has_com_app(("Word.Application",)):
                order.append(("office", convert_via_office))
            if has_com_app(("KWPS.Application", "WPS.Application")):
                order.append(("wps", convert_via_wps))
        elif src.suffix.lower() == ".xls":
            if has_com_app(("Excel.Application",)):
                order.append(("office", convert_via_office))
            if has_com_app(("KET.Application", "ET.Application")):
                order.append(("wps", convert_via_wps))
    if find_libreoffice():
        order.append(("libreoffice", convert_via_libreoffice))
    return order


def convert_legacy_file(src: Path, dst: Path, engine_mode: str = "auto") -> str:
    candidates = build_backend_order(engine_mode, src)
    if not candidates:
        raise RuntimeError("未找到可用的转换引擎（需安装 Microsoft Office/WPS COM 或 LibreOffice）")

    errors = []
    for name, fn in candidates:
        try:
            fn(src, dst)
            verify_converted(dst)
            return name
        except Exception as e:
            errors.append(f"{name}: {e}")
            if dst.exists():
                try:
                    dst.unlink()
                except Exception:
                    pass
    raise RuntimeError("所有转换引擎均失败 -> " + " | ".join(errors))


def clean_path_input(raw: str) -> Path:
    return Path(raw.strip().strip('"').strip("'")).expanduser()


def collect_files(target: Path, recursive: bool = False) -> list[Path]:
    if target.is_file():
        return [target] if target.suffix.lower() in ALL_EXTS else []
    if target.is_dir():
        iterator = target.rglob("*") if recursive else target.glob("*")
        return sorted(
            p for p in iterator if p.is_file() and p.suffix.lower() in ALL_EXTS and not p.name.startswith("~$")
        )
    return []


def prompt_meta_values(
    default_author: Optional[str] = None, default_modifier: Optional[str] = None
) -> Tuple[Optional[str], Optional[str]]:
    print("提示：直接回车表示【不修改】；输入 - 表示【清空】")
    author_in = input(f"新作者 (当前: {default_author or '无'}): ").strip()
    modifier_in = input(f"新修改者 (当前: {default_modifier or '无'}): ").strip()

    new_author = None if author_in == "" else ("" if author_in == "-" else author_in)
    new_modifier = None if modifier_in == "" else ("" if modifier_in == "-" else modifier_in)
    return new_author, new_modifier


def prompt_engine_mode() -> str:
    print("转换引擎: [1] auto(自动选+回退)  [2] office(MS COM)  [3] wps(WPS COM)  [4] libreoffice")
    sel = input("请选择 [默认 1]: ").strip() or "1"
    return {"1": "auto", "2": "office", "3": "wps", "4": "libreoffice"}.get(sel, "auto")


def process_one_file(
    src: Path,
    author: Optional[str],
    modifier: Optional[str],
    out_dir: Optional[Path],
    suffix: str,
    engine_mode: str,
) -> str:
    ext = src.suffix.lower()
    if ext in LEGACY_EXTS:
        new_ext = target_ext_for(src)
        base_dir = out_dir or src.parent
        converted_path = base_dir / f"{src.stem}{suffix}{new_ext}"
        used_engine = convert_legacy_file(src, converted_path, engine_mode=engine_mode)
        if author is not None or modifier is not None:
            write_meta(converted_path, author, modifier, converted_path)
        return f"{src.name} --({used_engine})--> {converted_path.name}"

    target = (out_dir or src.parent) / f"{src.stem}{suffix}{ext}"
    if author is not None or modifier is not None:
        write_meta(src, author, modifier, target)
    elif target != src:
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, target)
    return f"{src.name} -> {target.name}"


def action_view_single() -> None:
    path = clean_path_input(input("请输入文件路径 (.doc/.docx/.xls/.xlsx): "))
    if not path.exists() or path.suffix.lower() not in ALL_EXTS:
        print("❌ 文件不存在或格式不支持。")
        return
    if path.suffix.lower() in LEGACY_EXTS:
        print("⚠️ 该文件为旧格式，需先转换再读取完整元数据（可走菜单 2 转换并查看/修改）。")
        return
    try:
        author, modifier = read_meta(path)
        print(f"\n文件: {path}\n  作者: {author or '(空)'}\n  修改者: {modifier or '(空)'}\n")
    except Exception as e:
        print(f"❌ 读取失败: {e}")


def action_edit_single() -> None:
    path = clean_path_input(input("请输入文件路径 (.doc/.docx/.xls/.xlsx): "))
    if not path.exists() or path.suffix.lower() not in ALL_EXTS:
        print("❌ 文件不存在或格式不支持。")
        return

    cur_author = cur_modifier = None
    if path.suffix.lower() in MODERN_EXTS:
        try:
            cur_author, cur_modifier = read_meta(path)
        except Exception as e:
            print(f"❌ 读取原属性失败: {e}")
            return

    new_author, new_modifier = prompt_meta_values(cur_author, cur_modifier)
    engine_mode = prompt_engine_mode() if path.suffix.lower() in LEGACY_EXTS else "auto"

    mode = input("输出位置 [1] 原目录  [2] 指定新目录 (默认 1): ").strip() or "1"
    out_dir = clean_path_input(input("输出目录: ")) if mode == "2" else None
    suffix = input("可选文件名后缀（如 _new，回车跳过）: ").strip()

    try:
        info = process_one_file(path, new_author, new_modifier, out_dir, suffix, engine_mode)
        print(f"✅ 完成: {info}")
    except PermissionError:
        print("❌ 写入失败：文件可能正被 Office/WPS 占用。")
    except Exception as e:
        print(f"❌ 处理失败: {e}")


def action_batch_dir() -> None:
    folder = clean_path_input(input("请输入文件夹路径: "))
    if not folder.is_dir():
        print("❌ 不是有效的文件夹路径。")
        return
    recursive = input("包含子文件夹？[y/N]: ").strip().lower() == "y"
    files = collect_files(folder, recursive=recursive)
    if not files:
        print("⚠️ 未找到可处理文件。")
        return

    legacy_count = sum(1 for f in files if f.suffix.lower() in LEGACY_EXTS)
    print(f"共找到 {len(files)} 个文件（含旧格式: {legacy_count}）。")
    new_author, new_modifier = prompt_meta_values()
    engine_mode = prompt_engine_mode() if legacy_count else "auto"

    mode = input("输出位置 [1] 原目录  [2] 导出到新目录 (默认 1): ").strip() or "1"
    out_dir = clean_path_input(input("导出目录: ")) if mode == "2" else None
    suffix = input("可选文件名后缀（如 _converted，回车跳过）: ").strip()

    ok = fail = 0
    for f in files:
        try:
            info = process_one_file(f, new_author, new_modifier, out_dir, suffix, engine_mode)
            print(f"  ✅ {info}")
            ok += 1
        except Exception as e:
            print(f"  ❌ {f.name} 失败: {e}")
            fail += 1
    print(f"\n处理完成：成功 {ok} 个，失败 {fail} 个。")


def run_office_metadata() -> None:
    """统一菜单入口（菜单 5）。"""
    while True:
        print("=" * 54)
        print("  Office 元数据修改 + 旧格式兼容转换工具")
        print("=" * 54)
        print("  1. 查看单个现代格式文件属性 (.docx/.xlsx)")
        print("  2. 处理单个文件（旧格式自动转换 + 改属性）")
        print("  3. 批量处理文件夹（含 .doc/.xls 自动转换）")
        print("  0. 返回主菜单")
        print("-" * 54)
        try:
            choice = input("请选择 [0-3]: ").strip()
            if choice == "1":
                action_view_single()
            elif choice == "2":
                action_edit_single()
            elif choice == "3":
                action_batch_dir()
            elif choice == "0":
                return
            else:
                print("⚠️ 无效选项。")
        except (EOFError, KeyboardInterrupt):
            print()
            return


# ════════════════════════════════════════════════════════════════
# 菜单 6：Office/图片转 PDF
# ════════════════════════════════════════════════════════════════
# 文件转PDF转换器
# 支持：
# - Office文件（xlsx, xls, docx, doc）转PDF
# - 图片（jpg, jpeg, png, bmp, gif, tiff, webp）转PDF
#
# 特点：
# - Office转换自动检测并优先使用 WPS Office，备用 Microsoft Office 或 LibreOffice
# - 图片转换支持长图自动分页、大图自动压缩
# - 支持单文件和批量转换
# - 支持交互式操作，提供多种路径输入方式

# 可选依赖惰性导入：缺库时主菜单仍可打开，选到对应功能时再提示安装。
win32com = None
pdf_openpyxl = None
Image = None


def _load_win32com():
    """Windows COM（pywin32）；非 Windows 或未安装时返回 None。"""
    global win32com
    if win32com is not None:
        return win32com
    if os.name != "nt":
        return None
    try:
        import win32com.client as _client
        win32com = _client
    except ImportError:
        return None
    return win32com


def pdf_load_openpyxl():
    global pdf_openpyxl
    if pdf_openpyxl is None:
        try:
            import openpyxl as _openpyxl
            pdf_openpyxl = _openpyxl
        except ImportError:
            return None
    return pdf_openpyxl


def _load_pil():
    global Image
    if Image is None:
        try:
            from PIL import Image as _Image
            _Image.MAX_IMAGE_PIXELS = None  # 解除大图限制
            Image = _Image
        except ImportError:
            return None
    return Image


def _pdf_ok(path):
    path = Path(path)
    return path.exists() and path.stat().st_size > 0


# 支持的图片格式
IMAGE_FORMATS = ['.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff', '.webp']


class Colors:
    """终端颜色"""
    RED = '\033[91m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    BLUE = '\033[94m'
    CYAN = '\033[96m'
    WHITE = '\033[97m'
    BOLD = '\033[1m'
    DIM = '\033[2m'
    END = '\033[0m'

    @staticmethod
    def header(text):
        return f"{Colors.BOLD}{Colors.CYAN}{text}{Colors.END}"

    @staticmethod
    def success(text):
        return f"{Colors.GREEN}✓ {text}{Colors.END}"

    @staticmethod
    def error(text):
        return f"{Colors.RED}✗ {text}{Colors.END}"

    @staticmethod
    def warning(text):
        return f"{Colors.YELLOW}⚠ {text}{Colors.END}"

    @staticmethod
    def info(text):
        return f"{Colors.BLUE}ℹ {text}{Colors.END}"


class OfficeToPDFConverter:
    """Office文件转PDF转换器"""

    def __init__(self):
        self.script_dir = Path(__file__).resolve().parent  # 项目根目录（单文件版：脚本所在目录）
        self.default_output_dir = self.script_dir / "PDFOutput"
        self.word = None
        self.excel = None

    def __del__(self):
        """清理COM对象"""
        if self.word:
            try:
                self.word.Quit()
            except Exception:
                pass
        if self.excel:
            try:
                self.excel.Quit()
            except Exception:
                pass

    def init_word(self):
        """初始化Word COM对象（优先使用WPS）"""
        if not self.word and _load_win32com() is not None:
            wps_attempts = [
                ("Kwps.Application", "WPS文字"),
                ("Word.Application", "Microsoft Word")
            ]

            for app_name, display_name in wps_attempts:
                try:
                    self.word = _load_win32com().Dispatch(app_name)
                    self.word.Visible = False
                    print(Colors.info(f"使用 {display_name} 进行转换"))
                    return True
                except Exception:
                    continue

            print(Colors.error("无法启动Word或WPS"))
            return False
        return True

    def init_excel(self):
        """初始化Excel COM对象（优先使用WPS）"""
        if not self.excel and _load_win32com() is not None:
            wps_attempts = [
                ("Ket.Application", "WPS表格"),
                ("Excel.Application", "Microsoft Excel")
            ]

            for app_name, display_name in wps_attempts:
                try:
                    self.excel = _load_win32com().Dispatch(app_name)
                    self.excel.Visible = False
                    print(Colors.info(f"使用 {display_name} 进行转换"))
                    return True
                except Exception:
                    continue

            print(Colors.error("无法启动Excel或WPS"))
            return False
        return True

    def convert_word_to_pdf(self, input_path, output_path):
        """将Word文档转换为PDF"""
        if _load_win32com() is None:
            return self.convert_with_libreoffice(input_path, Path(output_path).parent)

        try:
            if not self.init_word():
                return False

            input_path = os.path.abspath(input_path)
            output_path = os.path.abspath(output_path)

            doc = self.word.Documents.Open(input_path)
            doc.SaveAs(output_path, FileFormat=17)  # 17 = PDF
            doc.Close()
            if not _pdf_ok(output_path):
                print(Colors.error("转换后未生成有效的 PDF 文件"))
                return False
            return True
        except Exception as e:
            print(Colors.error(f"转换失败: {e}"))
            return False

    def convert_excel_to_pdf(self, input_path, output_path):
        """将Excel文档转换为PDF"""
        if _load_win32com() is None:
            return self.convert_with_libreoffice(input_path, Path(output_path).parent)

        try:
            if not self.init_excel():
                return False

            input_path = os.path.abspath(input_path)
            output_path = os.path.abspath(output_path)

            wb = self.excel.Workbooks.Open(input_path)
            wb.ExportAsFixedFormat(0, output_path)  # 0 = PDF
            wb.Close()
            if not _pdf_ok(output_path):
                print(Colors.error("转换后未生成有效的 PDF 文件"))
                return False
            return True
        except Exception as e:
            print(Colors.error(f"转换失败: {e}"))
            return False

    def convert_with_libreoffice(self, input_path, output_dir):
        """使用LibreOffice转换（备用方案，支持 Windows/macOS/Linux）"""
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice and os.name == "nt":
            for path in (
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            ):
                if os.path.exists(path):
                    soffice = path
                    break
        if not soffice:
            print(Colors.error("未找到LibreOffice，请安装WPS/Microsoft Office或LibreOffice"))
            return False
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
        expected = output_dir / (Path(input_path).stem + ".pdf")
        try:
            subprocess.run(
                [soffice, "--headless", "--norestore", "--convert-to", "pdf",
                 "--outdir", str(output_dir), str(input_path)],
                check=True, capture_output=True, text=True, timeout=300,
            )
        except Exception as e:
            print(Colors.error(f"LibreOffice转换失败: {e}"))
            return False
        if not _pdf_ok(expected):
            print(Colors.error("LibreOffice未生成有效的PDF文件"))
            return False
        return True

    def convert_file(self, input_path, output_dir):
        """转换单个文件"""
        input_path = Path(input_path)
        if not input_path.exists():
            print(Colors.error(f"文件不存在: {input_path}"))
            return False

        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        output_path = output_dir / (input_path.stem + ".pdf")

        ext = input_path.suffix.lower()

        print(f"\n  输入文件: {input_path.name}")
        print(f"  输出文件: {output_path.name}")

        if ext in ['.doc', '.docx']:
            success = self.convert_word_to_pdf(str(input_path), str(output_path))
        elif ext in ['.xls', '.xlsx']:
            success = self.convert_excel_to_pdf(str(input_path), str(output_path))
        else:
            print(Colors.error(f"不支持的文件格式: {ext}"))
            return False

        if success and not _pdf_ok(output_path):
            print(Colors.error("转换后未生成有效的 PDF 文件"))
            return False
        if success:
            print(Colors.success(f"转换成功: {output_path}"))
        return success

    def convert_batch(self, file_list, output_dir):
        """批量转换文件"""
        total = len(file_list)
        success_count = 0

        print(Colors.info(f"\n开始批量转换，共 {total} 个文件"))
        print("=" * 60)

        for i, file_path in enumerate(file_list, 1):
            print(f"\n[{i}/{total}] 处理中...")
            if self.convert_file(file_path, output_dir):
                success_count += 1

        print("\n" + "=" * 60)
        print(Colors.info(f"转换完成: 成功 {success_count}/{total}"))
        return success_count

    def parse_dragged_path(self, path_str):
        """解析拖拽的文件路径（处理引号）"""
        path_str = path_str.strip()
        if path_str.startswith('"') and path_str.endswith('"'):
            path_str = path_str[1:-1]
        return path_str

    def get_files_from_excel(self, excel_path):
        """从Excel文件中读取待转换文件列表"""
        if pdf_load_openpyxl() is None:
            print(Colors.error("需要安装openpyxl库: pip install openpyxl"))
            return []

        try:
            excel_path = Path(excel_path)
            if not excel_path.exists():
                print(Colors.error(f"Excel文件不存在: {excel_path}"))
                return []

            wb = pdf_openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active

            file_list = []
            for row in ws.iter_rows(values_only=True):
                if row and row[0]:  # 假设文件路径在第一列
                    file_path = str(row[0]).strip()
                    file_path = self.parse_dragged_path(file_path)
                    if file_path in ("待转换文件路径", "文件路径"):
                        continue  # 跳过表头
                    candidate = Path(file_path).expanduser()
                    if not candidate.is_absolute():
                        candidate = excel_path.parent / candidate
                    if candidate.exists():
                        file_list.append(str(candidate))

            wb.close()
            return file_list
        except Exception as e:
            print(Colors.error(f"读取Excel失败: {e}"))
            return []

    def generate_template_excel(self):
        """生成模板Excel文件"""
        if pdf_load_openpyxl() is None:
            print(Colors.error("需要安装openpyxl库: pip install openpyxl"))
            return None

        try:
            template_path = self.script_dir / "待转换文件列表.xlsx"

            wb = pdf_openpyxl.Workbook()
            ws = wb.active
            ws.title = "文件列表"

            ws['A1'] = "待转换文件路径"
            ws['B1'] = "说明"
            ws['A2'] = "示例：D:\\文档\\示例.docx（请替换为真实路径）"
            ws['B2'] = "请将文件路径拖拽到此列，或手动输入路径"

            ws.column_dimensions['A'].width = 50
            ws.column_dimensions['B'].width = 40

            from openpyxl.styles import Font, PatternFill, Alignment
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font_white = Font(bold=True, size=12, color="FFFFFF")

            ws['A1'].font = header_font_white
            ws['A1'].fill = header_fill
            ws['A1'].alignment = Alignment(horizontal='center')
            ws['B1'].font = header_font_white
            ws['B1'].fill = header_fill
            ws['B1'].alignment = Alignment(horizontal='center')

            wb.save(template_path)
            print(Colors.success(f"模板文件已生成: {template_path}"))
            return template_path
        except Exception as e:
            print(Colors.error(f"生成模板失败: {e}"))
            return None


class ImageToPDFConverter:
    """图片转PDF转换器"""

    def __init__(self):
        self.script_dir = Path(__file__).resolve().parent  # 项目根目录（单文件版：脚本所在目录）
        self.default_output_dir = self.script_dir / "PDF"

    def scan_images_in_dir(self, directory):
        """扫描目录中的图片文件"""
        directory = Path(directory)
        if not directory.exists():
            return []

        images = []
        for file in directory.iterdir():
            if file.is_file() and file.suffix.lower() in IMAGE_FORMATS:
                images.append(file)
        return sorted(images)

    def display_image_list(self, images, directory):
        """显示图片列表"""
        if not images:
            print(f"\n在目录 {directory} 中未找到图片文件")
            return

        print(f"\n在目录 {directory} 中找到以下图片文件:")
        print("-" * 60)
        for idx, img in enumerate(images, 1):
            print(f"{idx:3}. {img.name}")
        print("-" * 60)

    def resolve_path(self, input_path, base_dir=None):
        """
        解析路径（支持绝对路径和相对路径）

        Args:
            input_path: 输入的路径字符串
            base_dir: 基准目录（用于解析相对路径）

        Returns:
            Path对象
        """
        path = Path(input_path)

        if path.is_absolute():
            return path

        if base_dir:
            return (Path(base_dir) / path).resolve()
        else:
            return path.resolve()

    def get_image_paths(self):
        """获取要转换的图片路径"""
        print("\n" + "=" * 60)
        print("选择图片输入方式:")
        print("1. 扫描项目根目录的图片")
        print("2. 手动输入图片路径（支持绝对/相对路径）")
        print("0. 返回主菜单")
        print("=" * 60)

        while True:
            choice = input("\n请选择 (0-2): ").strip()

            if choice == '0':
                return []

            elif choice == '1':
                images = self.scan_images_in_dir(self.script_dir)
                self.display_image_list(images, self.script_dir)

                if not images:
                    return []

                print("\n请选择要转换的图片:")
                print("- 输入编号（如: 1, 3, 5）或范围（如: 1-5）")
                print("- 输入 'all' 选择所有图片")
                print("- 输入 'back' 返回上一级菜单")

                while True:
                    selection = input("\n请输入选择: ").strip().lower()

                    if selection == 'back':
                        break

                    selected_images = []

                    if selection == 'all':
                        selected_images = images
                    elif '-' in selection:
                        try:
                            start, end = map(int, selection.split('-'))
                            if 1 <= start <= len(images) and 1 <= end <= len(images) and start <= end:
                                selected_images = images[start - 1:end]
                        except Exception:
                            pass
                    else:
                        try:
                            indices = [int(x.strip()) for x in selection.split(',')]
                            selected_images = [images[i - 1] for i in indices if 1 <= i <= len(images)]
                        except Exception:
                            pass

                    if selected_images:
                        print(f"\n已选择 {len(selected_images)} 个图片:")
                        for img in selected_images:
                            print(f"  - {img.name}")
                        return selected_images
                    else:
                        print("输入无效，请重新输入")

                continue

            elif choice == '2':
                print("\n请输入图片路径:")
                print("- 支持绝对路径（如: D:\\图片\\test.jpg）")
                print("- 支持相对路径（如: ./images/test.jpg）")
                print("- 支持多个图片，用逗号分隔")
                print("- 输入 'back' 返回上一级菜单")

                while True:
                    input_paths = input("\n请输入图片路径: ").strip()

                    if input_paths.lower() == 'back':
                        break

                    paths = [p.strip() for p in input_paths.split(',') if p.strip()]
                    valid_images = []
                    invalid_paths = []

                    for path_str in paths:
                        img_path = self.resolve_path(path_str, self.script_dir)
                        if img_path.exists() and img_path.is_file():
                            if img_path.suffix.lower() in IMAGE_FORMATS:
                                valid_images.append(img_path)
                            else:
                                invalid_paths.append((path_str, "不支持的图片格式"))
                        else:
                            invalid_paths.append((path_str, "文件不存在"))

                    if invalid_paths:
                        print("\n以下路径无效:")
                        for path, reason in invalid_paths:
                            print(f"  - {path}: {reason}")

                    if valid_images:
                        print(f"\n已找到 {len(valid_images)} 个有效图片:")
                        for img in valid_images:
                            print(f"  - {img.name}")
                        return valid_images
                    else:
                        print("没有找到有效的图片文件，请重新输入")

                continue

            else:
                print("输入无效，请选择 0-2")

    def get_output_path(self):
        """获取PDF输出路径"""
        print("\n" + "=" * 60)
        print("选择PDF输出方式:")
        print(f"1. 使用默认路径: {self.default_output_dir}")
        print("2. 自定义输出路径（支持绝对/相对路径）")
        print("0. 返回上一步")
        print("=" * 60)

        while True:
            choice = input("\n请选择 (0-2): ").strip()

            if choice == '0':
                return None

            elif choice == '1':
                if not self.default_output_dir.exists():
                    try:
                        self.default_output_dir.mkdir(parents=True, exist_ok=True)
                        print(f"\n已创建输出目录: {self.default_output_dir}")
                    except Exception as e:
                        print(f"\n创建目录失败: {e}")
                        continue

                while True:
                    filename = input("\n请输入PDF文件名（不需要.pdf后缀）: ").strip()
                    if filename:
                        if not filename.endswith('.pdf'):
                            filename += '.pdf'
                        output_path = self.default_output_dir / filename
                        print(f"\nPDF将输出到: {output_path}")
                        return output_path
                    else:
                        print("文件名不能为空")

            elif choice == '2':
                print("\n请输入输出路径:")
                print("- 支持绝对路径（如: D:\\输出\\test.pdf）")
                print("- 支持相对路径（如: ./output/test.pdf）")
                print("- 输入 'back' 返回上一级菜单")

                while True:
                    output_str = input("\n请输入输出路径: ").strip()

                    if output_str.lower() == 'back':
                        break

                    output_path = self.resolve_path(output_str, self.script_dir)

                    if not output_path.suffix.lower() == '.pdf':
                        output_path = output_path.with_suffix('.pdf')

                    output_dir = output_path.parent
                    if not output_dir.exists():
                        try:
                            output_dir.mkdir(parents=True, exist_ok=True)
                            print(f"\n已创建输出目录: {output_dir}")
                        except Exception as e:
                            print(f"\n创建目录失败: {e}")
                            continue

                    print(f"\nPDF将输出到: {output_path}")
                    return output_path

                continue

            else:
                print("输入无效，请选择 0-2")

    def split_long_image(self, img, max_height_ratio=1.5):
        """
        分割长图为多个页面

        Args:
            img: PIL Image对象
            max_height_ratio: 最大高度与宽度的比例（默认1.5倍宽度）

        Returns:
            分割后的图片列表
        """
        width, height = img.size
        max_page_height = int(width * max_height_ratio)

        if height <= max_page_height:
            return [img]

        images = []
        num_pages = (height + max_page_height - 1) // max_page_height

        print(f"  检测到长图 ({width}x{height})，将分割为 {num_pages} 页...")

        for i in range(num_pages):
            top = i * max_page_height
            bottom = min((i + 1) * max_page_height, height)

            page_img = img.crop((0, top, width, bottom))
            images.append(page_img)
            print(f"    第 {i + 1} 页: {width}x{bottom - top}")

        return images

    def optimize_image(self, img, max_pixels=50000000):
        """
        优化大图片，必要时进行压缩

        Args:
            img: PIL Image对象
            max_pixels: 最大像素数限制

        Returns:
            优化后的Image对象
        """
        width, height = img.size
        total_pixels = width * height

        if total_pixels <= max_pixels:
            return img

        scale = (max_pixels / total_pixels) ** 0.5
        new_width = int(width * scale)
        new_height = int(height * scale)

        print(f"  图片过大 ({width}x{height})，正在压缩到 {new_width}x{new_height}...")

        return img.resize((new_width, new_height), Image.Resampling.LANCZOS)

    def convert_images_to_pdf(self, image_paths, output_path):
        """
        将图片转换为PDF

        Args:
            image_paths: 图片路径列表
            output_path: 输出PDF路径
        """
        if not image_paths:
            print("没有要转换的图片")
            return False
        if _load_pil() is None:
            print(Colors.error("需要安装Pillow库: pip install Pillow"))
            return False

        try:
            print(f"\n开始转换...")

            images = []
            first_image = None

            for idx, img_path in enumerate(image_paths, 1):
                print(f"处理图片 {idx}/{len(image_paths)}: {img_path.name}")

                try:
                    img = Image.open(img_path)
                    print(f"  原始大小: {img.size[0]}x{img.size[1]}")

                    # 转换为RGB模式（PDF需要）
                    if img.mode in ('RGBA', 'LA', 'P'):
                        background = Image.new('RGB', img.size, (255, 255, 255))
                        if img.mode == 'P':
                            img = img.convert('RGBA')
                        background.paste(img, mask=img.split()[-1] if img.mode in ('RGBA', 'LA') else None)
                        img = background
                    elif img.mode != 'RGB':
                        img = img.convert('RGB')

                    # 优化大图片
                    img = self.optimize_image(img)

                    # 分割长图（如果需要）
                    img_pages = self.split_long_image(img)

                    for page_idx, page_img in enumerate(img_pages):
                        if first_image is None:
                            first_image = page_img
                        else:
                            images.append(page_img)

                        if len(img_pages) > 1:
                            print(f"    第 {page_idx + 1}/{len(img_pages)} 页已添加")

                    print(f"  处理完成")

                except Exception as e:
                    print(f"  警告: 无法处理图片 {img_path.name}: {e}")
                    continue

            if first_image is None:
                print("没有有效的图片可以转换")
                return False

            print(f"\n保存PDF到: {output_path}")
            print("正在生成PDF文件，请稍候...")

            try:
                first_image.save(
                    output_path,
                    "PDF",
                    resolution=100.0,
                    save_all=True,
                    append_images=images
                )
            except Exception as e:
                print(f"批量保存失败，尝试逐页保存...")
                if images:
                    temp_pdf = output_path.with_suffix('.tmp.pdf')
                    first_image.save(temp_pdf, "PDF", resolution=100.0)

                    for idx, img in enumerate(images, 2):
                        print(f"  追加第 {idx} 页...")
                        temp_img = Image.open(temp_pdf)
                        temp_img.save(
                            temp_pdf,
                            "PDF",
                            resolution=100.0,
                            save_all=True,
                            append_images=[img]
                        )

                    temp_pdf.rename(output_path)
                else:
                    raise e

            print(f"\n转换成功！")
            print(f"输出文件: {output_path}")
            file_size_mb = output_path.stat().st_size / (1024 * 1024)
            print(f"文件大小: {file_size_mb:.2f} MB")

            return True

        except Exception as e:
            print(f"\n转换失败: {e}")
            import traceback
            traceback.print_exc()
            return False

    def run_to_pdf(self):
        """运行图片转PDF流程"""
        if _load_pil() is None:
            print(Colors.error("需要安装Pillow库: pip install Pillow"))
            return

        image_paths = self.get_image_paths()

        if not image_paths:
            print("\n没有选择图片")
            return

        output_path = self.get_output_path()

        if not output_path:
            print("\n返回重新选择图片...")
            return

        self.convert_images_to_pdf(image_paths, output_path)


def print_header():
    """打印程序头部"""
    print(Colors.BOLD + Colors.CYAN)
    print("=" * 70)
    print("              文件转 PDF 转换器")
    print("=" * 70)
    print(Colors.END)
    print(Colors.DIM + "支持格式: .doc, .docx, .xls, .xlsx, .jpg, .jpeg, .png, .bmp, .gif, .tiff, .webp" + Colors.END)
    print(Colors.DIM + "提示: 可直接将文件拖拽到终端窗口输入路径" + Colors.END)
    print()


def pdf_print_menu():
    """打印主菜单"""
    print(Colors.BOLD + Colors.CYAN + "\n功能菜单:" + Colors.END)
    print("  " + Colors.WHITE + "[1]" + Colors.END + " 转换单个 Office 文件（Word/Excel）")
    print("  " + Colors.WHITE + "[2]" + Colors.END + " 批量转换 Office 文件（从Excel列表）")
    print("  " + Colors.WHITE + "[3]" + Colors.END + " 生成批量转换模板 Excel")
    print("  " + Colors.WHITE + "[4]" + Colors.END + " 图片转 PDF")
    print("  " + Colors.WHITE + "[0]" + Colors.END + " 返回主菜单")
    print()


def get_output_directory(default_dir):
    """获取输出目录"""
    print(Colors.info("请输入PDF输出目录（直接回车使用默认目录）:"))
    print(Colors.DIM + f"默认: {default_dir}" + Colors.END)

    output_dir = input(Colors.WHITE + "输出目录: " + Colors.END).strip()

    if not output_dir:
        output_dir = default_dir
        print(Colors.info(f"使用默认输出目录: {output_dir}"))

    return output_dir


def run_to_pdf():
    """统一菜单入口（菜单 6）。"""
    office_converter = OfficeToPDFConverter()
    image_converter = ImageToPDFConverter()

    while True:
        try:
            print_header()
            pdf_print_menu()

            choice = input(Colors.WHITE + "请选择功能 [0-4]: " + Colors.END).strip()

            if choice == '1':
                # 单个Office文件转换
                print(Colors.info("\n请输入文件路径（或直接将文件拖拽到此处）:"))
                file_path = input(Colors.WHITE + "文件路径: " + Colors.END).strip()
                file_path = office_converter.parse_dragged_path(file_path)

                if not file_path:
                    print(Colors.error("文件路径不能为空"))
                    continue

                if not os.path.exists(file_path):
                    print(Colors.error(f"文件不存在: {file_path}"))
                    continue

                output_dir = get_output_directory(office_converter.default_output_dir)
                office_converter.convert_file(file_path, output_dir)


            elif choice == '2':
                # 批量转换
                print(Colors.info("\n请输入包含文件列表的Excel文件路径:"))
                print(Colors.DIM + "提示: 请先使用功能[3]生成模板文件" + Colors.END)
                excel_path = input(Colors.WHITE + "Excel路径: " + Colors.END).strip()
                excel_path = office_converter.parse_dragged_path(excel_path)

                if not excel_path:
                    print(Colors.error("Excel路径不能为空"))
                    continue

                print(Colors.info("\n正在读取文件列表..."))
                file_list = office_converter.get_files_from_excel(excel_path)

                if not file_list:
                    print(Colors.error("未找到有效的文件路径"))
                    continue

                print(Colors.success(f"找到 {len(file_list)} 个文件"))

                print("\n待转换文件:")
                for i, f in enumerate(file_list[:10], 1):
                    print(f"  [{i}] {Path(f).name}")
                if len(file_list) > 10:
                    print(f"  ... 还有 {len(file_list) - 10} 个文件")

                print(Colors.warning("\n确定开始转换吗？[y/N]: "), end="")
                confirm = input().strip().lower()
                if confirm != 'y':
                    print(Colors.info("已取消"))
                    continue

                output_dir = get_output_directory(office_converter.default_output_dir)
                office_converter.convert_batch(file_list, output_dir)


            elif choice == '3':
                # 生成模板Excel
                print(Colors.info("\n正在生成批量转换模板..."))
                template_path = office_converter.generate_template_excel()

                if template_path:
                    print(Colors.info("\n使用说明:"))
                    print("  1. 打开生成的Excel文件")
                    print("  2. 在A列输入待转换文件的完整路径")
                    print("     （可以将文件拖拽到Excel单元格中获取路径）")
                    print("  3. 保存Excel文件")
                    print("  4. 使用功能[2]选择此Excel文件进行批量转换")


            elif choice == '4':
                # 图片转PDF
                image_converter.run()


            elif choice == '0':
                # 返回主菜单
                break

            else:
                print(Colors.error("无效选择，请输入0-4"))
                time.sleep(1)

        except (KeyboardInterrupt, EOFError):
            print()
            break
        except Exception as e:
            print(Colors.error(f"\n程序错误: {e}"))


# ════════════════════════════════════════════════════════════════
# 主菜单
# ════════════════════════════════════════════════════════════════

MENU = [
    ("1", "Word/Excel 批量查找替换", run_batch_replace),
    ("2", "Excel/Word 文档拆分", run_excel_split),
    ("3", "解除 Excel 工作表保护", run_excel_unprotect),
    ("4", "批量重命名 Excel 工作表", run_sheet_rename),
    ("5", "Office 元数据与旧格式转换", run_office_metadata),
    ("6", "Office/图片转 PDF", run_to_pdf),
]


def print_menu():
    print()
    print("=" * 60)
    print(f"        Office 批量处理工具箱 {VERSION}")
    print("=" * 60)
    for key, title, _ in MENU:
        print(f"  {key}. {title}")
    print("  0. 退出")
    print("-" * 60)


def main():
    while True:
        print_menu()
        try:
            choice = input("请选择功能 [0-6]: ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n再见！")
            return 0
        if choice == "0":
            print("再见！")
            return 0
        entry = next((m for m in MENU if m[0] == choice), None)
        if entry is None:
            print("⚠️ 无效选项，请输入 0-6。")
            continue
        _, title, func = entry
        print(f"\n>>> {title}")
        try:
            func()
        except (EOFError, KeyboardInterrupt):
            print("\n已取消，返回主菜单。")
        except Exception as e:
            print(f"❌ {title} 执行失败: {e}")
            print("   （如提示缺少库，请先运行 pip install -r requirements.txt）")


if __name__ == "__main__":
    sys.exit(main())
