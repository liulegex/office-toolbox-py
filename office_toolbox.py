#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Office 批量处理工具箱 V2.0.0

统一菜单入口，汇总 Word/Excel 批量替换、文档拆分、解除工作表保护、
批量重命名工作表、文档属性与旧格式转换、Office/图片转 PDF 六项功能。

用法：
    python office_toolbox.py
"""

import importlib
import sys

VERSION = "V2.0.0"

MENU = [
    ("1", "Word/Excel 批量查找替换", "tools.batch_replace"),
    ("2", "Excel/Word 文档拆分", "tools.excel_split"),
    ("3", "解除 Excel 工作表保护", "tools.excel_unprotect"),
    ("4", "批量重命名 Excel 工作表", "tools.sheet_rename"),
    ("5", "Office 元数据与旧格式转换", "tools.office_metadata"),
    ("6", "Office/图片转 PDF", "tools.to_pdf"),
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
        _, title, module_name = entry
        print(f"\n>>> {title}")
        try:
            module = importlib.import_module(module_name)
            module.run()
        except (EOFError, KeyboardInterrupt):
            print("\n已取消，返回主菜单。")
        except Exception as e:
            print(f"❌ {title} 执行失败: {e}")
            print("   （如提示缺少库，请先运行 pip install -r requirements.txt）")


if __name__ == "__main__":
    sys.exit(main())
