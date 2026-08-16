#!/usr/bin/env python3
"""
批量替换 Word 文档内容工具
从 Excel 文件读取替换规则（文件路径 / 查找内容 / 替换内容），
支持 .doc 和 .docx 文件，提供终端交互界面。

依赖：
  pip install openpyxl python-docx aspose-words-foss

可选依赖（仅当 Aspose 不可用时作为备选）：
  pip install pywin32（需系统安装 Microsoft Word）

特性：
  • .docx 文件直接处理
  • .doc 文件自动转换（优先使用 Aspose.Words FOSS，无外部依赖）
  • 自动备份原文件
  • 支持段落和表格文本替换
"""

import os
import sys
import shutil
import time
from pathlib import Path
from datetime import datetime

# ─── 配置选项 ────────────────────────────────────────────────
BACKUP_ENABLED = True          # 是否启用备份
KEEP_DOCX_CONVERTED = True     # .doc转换后是否保留.docx文件
BACKUP_DIR_NAME = "_backup"    # 备份目录名称

try:
    import openpyxl
except ImportError:
    print("❌ 缺少依赖：pip install openpyxl")
    sys.exit(1)

try:
    from docx import Document
except ImportError:
    print("❌ 缺少依赖：pip install python-docx")
    sys.exit(1)

# 尝试导入 Aspose.Words FOSS（优先方案）
try:
    import aspose.words_foss as aw
    ASPOSE_AVAILABLE = True
except ImportError:
    ASPOSE_AVAILABLE = False
    aw = None

# 尝试导入 win32com（备选方案）
try:
    import win32com.client as win32
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False
    win32 = None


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
    备份目录结构：{base_dir}/_backup/{原文件名}_{时间戳}.bak
    """
    if not BACKUP_ENABLED:
        return None

    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        return None

    # 创建备份目录
    backup_dir = Path(base_dir) / BACKUP_DIR_NAME
    backup_dir.mkdir(exist_ok=True)

    # 生成备份文件名：原名_时间戳.bak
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


# ─── 读取 Excel 规则 ─────────────────────────────────────────
def read_rules(xlsx_path: str) -> list[dict]:
    """
    读取 Excel 文件，返回规则列表。
    每条规则: {"file": str, "find": str, "replace": str}
    跳过标题行和空行。
    """
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.active
    rules = []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        # 跳过标题行
        if i == 1:
            continue
        file_path, find_text, replace_text = row[0], row[1], row[2]
        # 跳过空行
        if not file_path or not find_text:
            continue
        rules.append({
            "file": str(file_path).strip(),
            "find": str(find_text),
            "replace": str(replace_text) if replace_text is not None else "",
        })
    wb.close()
    return rules


# ─── 解析文件路径（支持绝对路径 + 相对路径） ────────────────────
def resolve_path(file_path: str, base_dir: str) -> str:
    """
    解析文件路径：
    - 绝对路径直接返回
    - 相对路径基于 base_dir 解析
    """
    p = Path(file_path)
    if p.is_absolute():
        return str(p)
    return str(Path(base_dir) / p)


# ─── .doc 转 .docx ────────────────────────────────────────────
def convert_doc_to_docx(doc_path: str) -> str | None:
    """
    将 .doc 转为 .docx，返回转换后的路径。
    优先使用 Aspose.Words FOSS（纯Python，无依赖），
    如果不可用则回退到 Microsoft Word COM 接口。
    """
    docx_path = os.path.splitext(doc_path)[0] + ".docx"

    # 如果 .docx 已存在，跳过转换
    if os.path.exists(docx_path):
        print(yellow(f"  ⚠ .docx 文件已存在，跳过转换：{docx_path}"))
        return docx_path

    # 方案1：使用 Aspose.Words FOSS（优先）
    if ASPOSE_AVAILABLE:
        return _convert_with_aspose(doc_path, docx_path)

    # 方案2：使用 Microsoft Word COM（备选）
    if WIN32_AVAILABLE:
        print(yellow("  ℹ Aspose 不可用，使用 Microsoft Word COM 转换..."))
        return _convert_with_win32com(doc_path, docx_path)

    # 两种方案都不可用
    print(red("  ✗ 无法转换 .doc 文件，缺少转换工具"))
    print(yellow("  💡 解决方案："))
    print(yellow("     方案1（推荐）：pip install aspose-words-foss"))
    print(yellow("     方案2（备选）：pip install pywin32（需安装 Microsoft Word）"))
    return None


def _convert_with_aspose(doc_path: str, docx_path: str) -> str | None:
    """使用 Aspose.Words FOSS 转换（纯Python，无需安装Word）"""
    try:
        doc = aw.Document(doc_path)
        doc.save(docx_path, aw.SaveFormat.DOCX)
        print(green(f"  ✓ Aspose 转换成功：{doc_path} → {docx_path}"))
        return docx_path
    except Exception as e:
        print(red(f"  ✗ Aspose 转换失败：{e}"))
        return None


def _convert_with_win32com(doc_path: str, docx_path: str) -> str | None:
    """使用 Microsoft Word COM 接口转换（需安装Word）"""
    word = None
    doc = None
    try:
        word = win32.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        abs_path = os.path.abspath(doc_path)
        doc = word.Documents.Open(abs_path)

        # FileFormat=16 → wdFormatXMLDocument (.docx)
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
        # 等待 Word 完全释放文件句柄
        time.sleep(0.5)


# ─── 替换 docx 内容（含段落 + 表格） ──────────────────────────
def replace_in_docx(docx_path: str, find_text: str, replace_text: str) -> int:
    """
    在 docx 中查找并替换文本，返回替换次数。
    处理范围：段落 + 表格单元格。
    """
    doc = Document(docx_path)
    count = 0

    def _replace_in_paragraph(para):
        nonlocal count
        # 简单情况：整个 run 拼接后替换
        full_text = para.text
        if find_text not in full_text:
            return
        # 如果只有一个 run 或者文本在单个 run 中
        for run in para.runs:
            if find_text in run.text:
                run.text = run.text.replace(find_text, replace_text)
                count += 1
                return
        # 跨 run 的情况：合并所有 runs 的文本，替换后写回第一个 run，清空其余
        combined = "".join(r.text for r in para.runs)
        if find_text in combined:
            new_text = combined.replace(find_text, replace_text)
            if para.runs:
                para.runs[0].text = new_text
                for r in para.runs[1:]:
                    r.text = ""
                count += 1

    # 替换段落
    for para in doc.paragraphs:
        _replace_in_paragraph(para)

    # 替换表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _replace_in_paragraph(para)

    if count > 0:
        doc.save(docx_path)
    return count


# ─── 处理单个文件 ─────────────────────────────────────────────
def process_file(file_path: str, find_text: str, replace_text: str, base_dir: str) -> int:
    """
    处理单个文件，返回替换次数。
    .docx 直接处理，.doc 先转换再处理。
    支持备份原文件。
    """
    file_path = os.path.abspath(file_path)
    if not os.path.exists(file_path):
        print(red(f"  ✗ 文件不存在：{file_path}"))
        return 0

    ext = Path(file_path).suffix.lower()

    if ext == ".docx":
        # 备份原文件
        backup_file(file_path, base_dir)
        return replace_in_docx(file_path, find_text, replace_text)

    elif ext == ".doc":
        print(yellow(f"  ⚠ .doc 格式，正在转换..."))

        # 备份原 .doc 文件
        backup_file(file_path, base_dir)

        converted = convert_doc_to_docx(file_path)
        if not converted:
            return 0

        # 转换后的文件已经在正确位置（与原文件同目录），直接处理
        count = replace_in_docx(converted, find_text, replace_text)

        if count > 0:
            print(green(f"  ✓ 已生成 .docx 文件：{converted}"))
            if KEEP_DOCX_CONVERTED:
                print(yellow(f"  ℹ 原文件保留：{file_path}"))
            else:
                # 删除原 .doc 文件
                try:
                    os.remove(file_path)
                    print(yellow(f"  ℹ 已删除原文件：{file_path}"))
                except OSError:
                    print(yellow(f"  ⚠ 无法删除原文件：{file_path}"))

        return count

    else:
        print(red(f"  ✗ 不支持的文件格式：{ext}（仅支持 .doc / .docx）"))
        return 0


# ─── 主流程 ───────────────────────────────────────────────────
def run(xlsx_path: str):
    """读取 Excel 并执行批量替换。"""
    xlsx_path = os.path.abspath(xlsx_path)
    if not os.path.exists(xlsx_path):
        print(red(f"❌ 文件不存在：{xlsx_path}"))
        return

    # 检查 .doc 文件转换能力
    if not ASPOSE_AVAILABLE and not WIN32_AVAILABLE:
        print(yellow("⚠ 提示：无法处理 .doc 文件（缺少转换工具）"))
        print(yellow("   推荐安装：pip install aspose-words-foss"))
        print(yellow("   备选方案：pip install pywin32（需安装 Microsoft Word）"))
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
            print(yellow(f"       - 未找到匹配内容"))
        print()

    print(bold("=" * 50))
    print(green(f"✅ 完成！共修改 {total_files} 个文件，替换 {total_replacements} 处"))
    print(bold("=" * 50))


# ─── 终端交互 ─────────────────────────────────────────────────
def interactive():
    """交互式终端界面。"""
    print(bold("\n" + "=" * 50))
    print(bold("   📝 Word 文档批量替换工具"))
    print(bold("=" * 50))
    print()
    print("Excel 文件格式要求（第 1 行为标题，数据从第 2 行开始）：")
    print(cyan("  A 列：待修改文件路径（支持绝对路径和相对路径）"))
    print(cyan("  B 列：查找内容"))
    print(cyan("  C 列：替换内容"))
    print()
    print(yellow("📋 功能说明："))
    print("  • 支持 .docx 文件直接处理")
    print("  • 支持 .doc 文件转换处理")
    print("  • 处理段落和表格中的文本")
    print("  • 自动备份原文件到 _backup 目录")
    print()
    print(yellow("📦 转换方案："))
    print("  • 优先使用 Aspose.Words FOSS（推荐，纯Python）")
    print("  • 备选使用 Microsoft Word COM（需安装Word）")
    print()
    print("提示：输入文件路径时，可直接拖拽文件到终端")
    print("      输入 q 退出")
    print()

    while True:
        xlsx_path = input(bold("请输入 Excel 文件路径：")).strip()
        if xlsx_path.lower() in ("q", "quit", "exit"):
            print("👋 再见！")
            break

        # 去除拖拽文件可能带的引号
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
        run(xlsx_path)
        print()

        again = input(bold("是否继续处理其他文件？(y/N)：")).strip().lower()
        if again not in ("y", "yes"):
            print("👋 再见！")
            break
        print()


if __name__ == "__main__":
    # 支持命令行直接传参，也支持交互模式
    if len(sys.argv) > 1:
        xlsx = sys.argv[1]
        if xlsx in ("-h", "--help"):
            print(__doc__)
            print("用法：")
            print(f"  python {sys.argv[0]}              # 交互模式")
            print(f"  python {sys.argv[0]} <excel路径>   # 直接执行")
        else:
            run(xlsx)
    else:
        interactive()
