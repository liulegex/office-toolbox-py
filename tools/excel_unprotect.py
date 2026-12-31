"""解除 Excel 工作表保护（菜单 3）。

支持 .xlsx / .xlsm（ZIP 结构，移除 sheetProtection 标签）；
.xls 为实验性支持（BIFF 字节扫描，操作前自动备份）；
.xlsb 为二进制格式，不支持，请先另存为 .xlsx/.xlsm。
"""
import zipfile
import shutil
import re
import os
import tempfile
import struct
import time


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


def backup_file(src_path):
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


def run():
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
    backup_path = backup_file(src_path)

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



if __name__ == "__main__":
    run()