#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文件转PDF转换器
支持：
- Office文件（xlsx, xls, docx, doc）转PDF
- 图片（jpg, jpeg, png, bmp, gif, tiff, webp）转PDF

特点：
- Office转换自动检测并优先使用 WPS Office，备用 Microsoft Office 或 LibreOffice
- 图片转换支持长图自动分页、大图自动压缩
- 支持单文件和批量转换
- 支持交互式操作，提供多种路径输入方式
"""

import os
import shutil
import subprocess
import time
from pathlib import Path

# 可选依赖惰性导入：缺库时主菜单仍可打开，选到对应功能时再提示安装。
win32com = None
openpyxl = None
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


def _load_openpyxl():
    global openpyxl
    if openpyxl is None:
        try:
            import openpyxl as _openpyxl
            openpyxl = _openpyxl
        except ImportError:
            return None
    return openpyxl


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
        self.script_dir = Path(__file__).resolve().parent.parent  # 项目根目录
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
        if _load_openpyxl() is None:
            print(Colors.error("需要安装openpyxl库: pip install openpyxl"))
            return []

        try:
            excel_path = Path(excel_path)
            if not excel_path.exists():
                print(Colors.error(f"Excel文件不存在: {excel_path}"))
                return []

            wb = openpyxl.load_workbook(excel_path, data_only=True)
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
        if _load_openpyxl() is None:
            print(Colors.error("需要安装openpyxl库: pip install openpyxl"))
            return None

        try:
            template_path = self.script_dir / "待转换文件列表.xlsx"

            wb = openpyxl.Workbook()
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
        self.script_dir = Path(__file__).resolve().parent.parent  # 项目根目录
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

    def run(self):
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


def print_menu():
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


def run():
    """统一菜单入口（菜单 6）。"""
    office_converter = OfficeToPDFConverter()
    image_converter = ImageToPDFConverter()

    while True:
        try:
            print_header()
            print_menu()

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


if __name__ == "__main__":
    run()
