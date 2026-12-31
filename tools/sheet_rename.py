"""批量重命名 Excel 工作表（菜单 4）。

直接改写 xlsx/xlsm 的 workbook.xml，并同步更新公式与定义名中的
工作表引用；保存前校验非法字符、31 字符上限与重名。
"""
import html
import os
import re
import shutil
import zipfile
from xml.sax.saxutils import escape as _xml_escape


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


def run():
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


if __name__ == "__main__":
    run()
