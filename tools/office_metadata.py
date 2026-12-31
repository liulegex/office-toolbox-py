"""Office 元数据查看/修改与旧格式转换（菜单 5）。

查看/修改 .docx/.xlsx 的作者与最后修改者；.doc/.xls 先经
Microsoft Office COM / WPS COM / LibreOffice 转换为新格式再处理。
第三方库惰性导入：缺库时主菜单仍可打开。
"""
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Callable, Optional, Tuple


def _load_docx():
    try:
        from docx import Document
    except ImportError as e:
        raise RuntimeError("缺少 python-docx，请先运行: pip install python-docx") from e
    return Document


def _load_openpyxl():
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
    wb = _load_openpyxl().load_workbook(str(file_path))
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
    wb = _load_openpyxl().load_workbook(str(file_path))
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
        wb = _load_openpyxl().load_workbook(str(dst), read_only=True)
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


def run() -> None:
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


if __name__ == "__main__":
    run()
