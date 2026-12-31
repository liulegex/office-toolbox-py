#!/usr/bin/env python3
"""
批量替换 Office 文档内容工具
从 Excel 文件读取替换规则（文件路径 / 查找内容 / 替换内容），
支持 Word(.doc/.docx) 和 Excel(.xls/.xlsx) 文件，提供终端交互界面。

依赖：
  pip install openpyxl python-docx pywin32

可选依赖：
  pip install aspose-words-foss（Word 转换，无需安装 Word）

特性：
  • Word: .docx 直接处理，.doc 自动转换
  • Excel: .xlsx 直接处理，.xls 自动转换
  • 自动备份原文件到 _backup 目录
  • 支持段落、表格、单元格内容替换
"""

import os
import sys
import shutil
import time
from pathlib import Path
from datetime import datetime

# ─── 配置选项 ────────────────────────────────────────────────
BACKUP_ENABLED = True          # 是否启用备份
BACKUP_DIR_NAME = "_backup"    # 备份目录名称
KEEP_CONVERTED_FILE = True     # 转换后是否保留新格式文件

# ─── 依赖（惰性导入：缺库时主菜单仍可打开） ──────────────────
openpyxl = None
Document = None
aw = None
win32 = None
ASPOSE_WORDS_AVAILABLE = False
WIN32_AVAILABLE = False


def _load_dependencies() -> bool:
    """首次真正使用本功能时才导入第三方库；缺库时给出安装提示。"""
    global openpyxl, Document, aw, win32
    global ASPOSE_WORDS_AVAILABLE, WIN32_AVAILABLE
    if openpyxl is not None and Document is not None:
        return True
    missing = []
    try:
        import openpyxl as _openpyxl
        openpyxl = _openpyxl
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
def backup_file(file_path: str, base_dir: str) -> str | None:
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
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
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
        for run in para.runs:
            if find_text in run.text:
                run.text = run.text.replace(find_text, replace_text)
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
        backup_file(file_path, base_dir)
        return replace_in_docx(file_path, find_text, replace_text)

    elif ext == ".doc":
        print(yellow(f"  ⚠ .doc 格式，正在转换..."))
        backup_file(file_path, base_dir)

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
    wb = openpyxl.load_workbook(xlsx_path)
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
        backup_file(file_path, base_dir)
        return replace_in_xlsx(file_path, find_text, replace_text)

    elif ext == ".xls":
        print(yellow(f"  ⚠ .xls 格式，正在转换..."))
        backup_file(file_path, base_dir)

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

def get_file_type(file_path: str) -> str:
    """判断文件类型：word / excel / unknown"""
    ext = Path(file_path).suffix.lower()
    if ext in (".doc", ".docx"):
        return "word"
    elif ext in (".xls", ".xlsx"):
        return "excel"
    return "unknown"


def process_file(file_path: str, find_text: str, replace_text: str, base_dir: str) -> int:
    """统一处理文件入口"""
    file_type = get_file_type(file_path)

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


def run():
    """统一菜单入口（菜单 1）。"""
    interactive()


if __name__ == "__main__":
    if len(sys.argv) > 1:
        xlsx = sys.argv[1]
        if xlsx in ("-h", "--help"):
            print(__doc__)
            print("\n用法：")
            print(f"  python {sys.argv[0]}              # 交互模式")
            print(f"  python {sys.argv[0]} <excel路径>   # 直接执行")
        else:
            run_rules(xlsx)
    else:
        interactive()