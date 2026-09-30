from __future__ import annotations

import argparse
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Optional

try:
    import pythoncom
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

try:
    from pypdf import PdfReader, PdfWriter
    HAS_PYPDF = True
except ImportError:
    try:
        from PyPDF2 import PdfReader, PdfWriter
        HAS_PYPDF = True
    except ImportError:
        HAS_PYPDF = False

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib import colors
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False


PROJECT_BY_POS = {
    "0006": "茶马",
    "0005": "园城",
    "0002": "金阶",
}

PROJECT_ORDER = ["茶马", "园城", "金阶"]

POS_PATTERN = re.compile(r"#(\d{4})")
DATE_PATTERN = re.compile(r"(\d{4})\.(\d{2})\.(\d{2})")

XL_LANDSCAPE = 2
XL_PAPER_A4 = 9
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0

PRINT_ZOOM_PERCENT = 65
PRINT_ZOOM_MIN = 50
PRINT_ZOOM_MAX = 80
PRINT_MARGIN_CM = 0.5
PRINT_MARGIN_INCHES = PRINT_MARGIN_CM / 2.54

CHINESE_FONT_CANDIDATES = [
    ("MSYaHei", r"C:\Windows\Fonts\msyh.ttc"),
    ("MSYaHei", r"C:\Windows\Fonts\msyh.ttf"),
    ("SimHei", r"C:\Windows\Fonts\simhei.ttf"),
    ("SimSun", r"C:\Windows\Fonts\simsun.ttc"),
]

_REGISTERED_CHINESE_FONT: Optional[str] = None


@dataclass
class StatementInfo:
    zip_path: Path
    xlsx_name: str
    project: str
    pos_code: str
    statement_date: Optional[date]
    temp_dir: Optional[Path] = None
    xlsx_path: Optional[Path] = None
    pdf_path: Optional[Path] = None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="批量打印POS刷卡对账单并合并为PDF（A4横向，65%缩放，0.5cm边距）"
    )
    parser.add_argument(
        "--root",
        type=Path,
        default=Path.cwd(),
        help="ZIP文件所在目录，默认当前目录",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="输出PDF文件路径，默认为目录下 POS刷卡对账单合并_日期.pdf",
    )
    parser.add_argument(
        "--project",
        type=str,
        default=None,
        choices=["茶马", "园城", "金阶"],
        help="仅处理指定项目",
    )
    parser.add_argument(
        "--zoom",
        type=int,
        default=PRINT_ZOOM_PERCENT,
        help=f"打印缩放比例（{PRINT_ZOOM_MIN}-{PRINT_ZOOM_MAX}），默认{PRINT_ZOOM_PERCENT}",
    )
    parser.add_argument(
        "--fit-one-page",
        action="store_true",
        default=False,
        help="强制单页适配（默认关闭；默认使用固定65%缩放）",
    )
    parser.add_argument(
        "--no-fit-one-page",
        dest="fit_one_page",
        action="store_false",
        help="关闭单页适配，使用固定缩放比例",
    )
    parser.add_argument(
        "--keep-temp",
        action="store_true",
        help="保留临时文件，便于调试",
    )
    parser.add_argument("--convert-one", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--xlsx", type=Path, default=None, help=argparse.SUPPRESS)
    parser.add_argument("--pdf", type=Path, default=None, help=argparse.SUPPRESS)
    parser.add_argument("--date", type=str, default="", help=argparse.SUPPRESS)
    return parser.parse_args()


def check_dependencies() -> None:
    missing = []
    if not HAS_WIN32COM:
        missing.append("pywin32 (pip install pywin32)")
    if not HAS_PYPDF:
        missing.append("pypdf 或 PyPDF2 (pip install pypdf)")
    if not HAS_REPORTLAB:
        missing.append("reportlab (pip install reportlab)")
    if missing:
        print("警告: 缺少以下依赖库:")
        for lib in missing:
            print(f"  - {lib}")
        print("部分功能可能无法正常工作")


def register_chinese_font() -> Optional[str]:
    global _REGISTERED_CHINESE_FONT
    if _REGISTERED_CHINESE_FONT is not None:
        return _REGISTERED_CHINESE_FONT
    if not HAS_REPORTLAB:
        return None
    for name, font_path in CHINESE_FONT_CANDIDATES:
        if os.path.exists(font_path):
            try:
                pdfmetrics.registerFont(TTFont(name, font_path))
                _REGISTERED_CHINESE_FONT = name
                return name
            except Exception:
                continue
    return None


def scan_zip_files(root: Path) -> list[Path]:
    pattern = "SHOP.*.zip"
    direct_zips = sorted(root.glob(pattern))
    nested_zips = sorted(root.glob(f"*/{pattern}"))
    return direct_zips if direct_zips else nested_zips


def scan_xlsx_files(root: Path) -> list[Path]:
    """扫描已解压的对账单 xlsx 文件（文件名含 SHOP 且以 .xlsx 结尾，排除 ~$ 锁文件）"""
    pattern = "SHOP.*.xlsx"
    direct = sorted(p for p in root.glob(pattern) if not p.name.startswith("~$"))
    nested = sorted(p for p in root.glob(f"*/{pattern}") if not p.name.startswith("~$"))
    return direct if direct else nested


def parse_xlsx_file(xlsx_path: Path) -> list[StatementInfo]:
    """解析已解压的 xlsx 对账单文件（无需解压）"""
    infos: list[StatementInfo] = []
    statement_date = extract_statement_date(xlsx_path.name)

    with open(xlsx_path, "rb") as f:
        xlsx_bytes = f.read()
    pos_code = extract_pos_code_from_excel(xlsx_bytes)
    if not pos_code:
        return infos

    project = PROJECT_BY_POS.get(pos_code)
    if not project:
        return infos

    infos.append(
        StatementInfo(
            zip_path=xlsx_path,
            xlsx_name=xlsx_path.name,
            project=project,
            pos_code=pos_code,
            statement_date=statement_date,
            temp_dir=None,
            xlsx_path=xlsx_path,
        )
    )
    return infos


def extract_statement_date(zip_name: str) -> Optional[date]:
    match = DATE_PATTERN.search(zip_name)
    if match:
        year, month, day = int(match.group(1)), int(match.group(2)), int(match.group(3))
        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


def extract_pos_code_from_excel(xlsx_bytes: bytes) -> Optional[str]:
    try:
        from openpyxl import load_workbook
        workbook = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        sheet = workbook[workbook.sheetnames[0]]
        for row in sheet.iter_rows(values_only=True, max_row=50):
            for cell in row:
                if cell:
                    match = POS_PATTERN.search(str(cell))
                    if match:
                        return match.group(1)
        return None
    except Exception:
        return None


def parse_zip_file(zip_path: Path, temp_base: Path) -> list[StatementInfo]:
    infos: list[StatementInfo] = []
    statement_date = extract_statement_date(zip_path.name)

    with zipfile.ZipFile(zip_path) as archive:
        names = archive.namelist()
        if not names:
            return infos

        for xlsx_name in names:
            if not xlsx_name.endswith(".xlsx"):
                continue

            xlsx_bytes = archive.read(xlsx_name)
            pos_code = extract_pos_code_from_excel(xlsx_bytes)
            if not pos_code:
                continue

            project = PROJECT_BY_POS.get(pos_code)
            if not project:
                continue

            temp_dir = temp_base / f"{zip_path.stem}_{pos_code}"
            temp_dir.mkdir(parents=True, exist_ok=True)

            xlsx_path = temp_dir / xlsx_name
            with open(xlsx_path, "wb") as f:
                f.write(xlsx_bytes)

            infos.append(
                StatementInfo(
                    zip_path=zip_path,
                    xlsx_name=xlsx_name,
                    project=project,
                    pos_code=pos_code,
                    statement_date=statement_date,
                    temp_dir=temp_dir,
                    xlsx_path=xlsx_path,
                )
            )

    return infos


def excel_column_letter(column_index: int) -> str:
    letters = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def workbook_print_areas(xlsx_path: Path) -> dict[str, str]:
    from openpyxl import load_workbook

    workbook = load_workbook(xlsx_path, data_only=False, read_only=True)
    areas: dict[str, str] = {}
    for sheet in workbook.worksheets:
        min_row = min_col = None
        max_row = max_col = None
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if value is None or str(value).strip() == "":
                    continue
                min_row = cell.row if min_row is None else min(min_row, cell.row)
                min_col = cell.column if min_col is None else min(min_col, cell.column)
                max_row = cell.row if max_row is None else max(max_row, cell.row)
                max_col = cell.column if max_col is None else max(max_col, cell.column)
        if min_row is not None and min_col is not None and max_row is not None and max_col is not None:
            areas[sheet.title] = f"${excel_column_letter(min_col)}${min_row}:${excel_column_letter(max_col)}${max_row}"
    workbook.close()
    return areas


def setup_excel_page(
    workbook,
    project: str,
    statement_date: Optional[date],
    zoom: int,
    fit_one_page: bool = False,
    print_areas: Optional[dict[str, str]] = None,
) -> None:
    date_str = statement_date.strftime("%Y-%m-%d") if statement_date else ""
    clamped_zoom = max(PRINT_ZOOM_MIN, min(PRINT_ZOOM_MAX, zoom))

    for sheet in workbook.Worksheets:
        try:
            page = sheet.PageSetup
            page.Orientation = XL_LANDSCAPE
            page.PaperSize = XL_PAPER_A4

            if print_areas and sheet.Name in print_areas:
                page.PrintArea = print_areas[sheet.Name]
            else:
                page.PrintArea = ""

            if fit_one_page:
                page.Zoom = False
                page.FitToPagesWide = 1
                page.FitToPagesTall = 1
            else:
                page.Zoom = clamped_zoom
                page.FitToPagesWide = False
                page.FitToPagesTall = False

            page.LeftMargin = excel_inches(PRINT_MARGIN_INCHES)
            page.RightMargin = excel_inches(PRINT_MARGIN_INCHES)
            page.TopMargin = excel_inches(PRINT_MARGIN_INCHES)
            page.BottomMargin = excel_inches(PRINT_MARGIN_INCHES)
            page.HeaderMargin = excel_inches(0.2)
            page.FooterMargin = excel_inches(0.2)

            page.CenterHorizontally = True
            page.CenterVertically = False

            page.LeftHeader = project
            page.CenterHeader = f"{project}项目POS刷卡对账单"
            page.RightHeader = date_str

            page.LeftFooter = "&D"
            page.CenterFooter = "第 &P 页 / 共 &N 页"
            page.RightFooter = "&F"
            page.PrintTitleRows = ""
            page.PrintTitleColumns = ""
        except Exception as e:
            print(f"    页面设置警告（{sheet.Name}）: {e}")


def excel_inches(value: float) -> float:
    return value * 72.0


def excel_to_pdf_win32(
    xlsx_path: Path,
    pdf_path: Path,
    project: str,
    statement_date: Optional[date],
    zoom: int,
    fit_one_page: bool = True,
) -> bool:
    if not HAS_WIN32COM:
        return False

    excel = None
    workbook = None
    initialized = False
    try:
        pythoncom.CoInitialize()
        initialized = True
        print_areas = workbook_print_areas(xlsx_path)

        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False

        workbook = excel.Workbooks.Open(str(xlsx_path.resolve()), UpdateLinks=0, ReadOnly=True)
        setup_excel_page(workbook, project, statement_date, zoom, fit_one_page, print_areas)

        workbook.ExportAsFixedFormat(
            XL_TYPE_PDF,
            str(pdf_path.resolve()),
            XL_QUALITY_STANDARD,
            True,
            False,
        )

        return pdf_path.exists()
    except Exception as e:
        print(f"Excel转PDF失败: {xlsx_path.name} - {e}")
        return False
    finally:
        try:
            if workbook is not None:
                workbook.Close(False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        if initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def excel_to_pdf_reportlab(
    xlsx_path: Path,
    pdf_path: Path,
    project: str,
    statement_date: Optional[date],
) -> bool:
    if not HAS_REPORTLAB:
        return False

    from openpyxl import load_workbook

    workbook = load_workbook(xlsx_path, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    nonempty: list[tuple[int, int, object]] = []
    for row in sheet.iter_rows():
        for cell in row:
            value = cell.value
            if value is not None and str(value).strip() != "":
                nonempty.append((cell.row, cell.column, value))

    if not nonempty:
        workbook.close()
        return False

    min_row = min(row for row, _, _ in nonempty)
    max_row = max(row for row, _, _ in nonempty)
    min_col = min(col for _, col, _ in nonempty)
    max_col = max(col for _, col, _ in nonempty)

    page_size = landscape(A4)
    width, height = page_size
    margin = PRINT_MARGIN_CM / 2.54 * 72
    usable_width = width - margin * 2
    usable_height = height - margin * 2
    row_count = max_row - min_row + 1
    col_count = max_col - min_col + 1
    row_height = usable_height / max(row_count, 1)
    col_width = usable_width / max(col_count, 1)

    font_name = register_chinese_font() or "Helvetica"
    c = canvas.Canvas(str(pdf_path), pagesize=page_size)
    c.setFont(font_name, 5.2)

    for row in range(min_row, max_row + 1):
        y_top = height - margin - (row - min_row) * row_height
        y = y_top - row_height + 2
        for col in range(min_col, max_col + 1):
            x = margin + (col - min_col) * col_width
            cell = sheet.cell(row=row, column=col)
            value = cell.value
            if value is None or str(value).strip() == "":
                continue
            text_value = str(value).replace("\n", " ").strip()
            max_chars = max(2, int(col_width / 3.2))
            if len(text_value) > max_chars:
                text_value = text_value[:max_chars]
            c.drawString(x + 1, y, text_value)

            fill = cell.fill
            if fill and fill.fill_type == "solid" and fill.fgColor and fill.fgColor.rgb:
                c.setStrokeColor(colors.black)
                c.rect(x, y_top - row_height, col_width, row_height, stroke=1, fill=0)

    c.save()
    workbook.close()
    return pdf_path.exists()


def excel_to_pdf_subprocess(
    xlsx_path: Path,
    pdf_path: Path,
    project: str,
    statement_date: Optional[date],
    zoom: int,
    fit_one_page: bool,
    timeout_seconds: int = 90,
) -> bool:
    command = [
        sys.executable,
        str(Path(__file__).resolve()),
        "--convert-one",
        "--xlsx",
        str(xlsx_path),
        "--pdf",
        str(pdf_path),
        "--project",
        project,
        "--zoom",
        str(zoom),
        "--date",
        statement_date.isoformat() if statement_date else "",
    ]
    if fit_one_page:
        command.append("--fit-one-page")
    try:
        result = subprocess.run(
            command,
            cwd=str(Path(__file__).resolve().parent),
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
        )
        if result.returncode != 0:
            print(f"  转换子进程失败: {xlsx_path.name}")
            if result.stdout.strip():
                print(result.stdout.strip())
            if result.stderr.strip():
                print(result.stderr.strip())
            return False
        return pdf_path.exists()
    except subprocess.TimeoutExpired:
        print(f"  转换超时: {xlsx_path.name}")
        return False


def create_separator_page(
    project: str,
    pdf_path: Path,
    statement_count: int,
    date_range: str,
) -> bool:
    if not HAS_REPORTLAB:
        return False

    try:
        page_size = landscape(A4)
        c = canvas.Canvas(str(pdf_path), pagesize=page_size)
        width, height = page_size

        font_name = register_chinese_font() or "Helvetica"
        bold_font = font_name if font_name != "Helvetica" else "Helvetica-Bold"

        c.setFont(bold_font, 56)
        c.drawCentredString(width / 2, height / 2 + 80, project)

        c.setFont(font_name, 28)
        c.drawCentredString(width / 2, height / 2 + 10, "POS 刷卡对账单")

        c.setFont(font_name, 18)
        c.drawCentredString(width / 2, height / 2 - 40, f"对账单数量：{statement_count} 份")
        c.drawCentredString(width / 2, height / 2 - 75, f"日期范围：{date_range}")

        c.setFont(font_name, 14)
        c.drawCentredString(
            width / 2,
            height / 2 - 130,
            f"生成日期：{datetime.now().strftime('%Y年%m月%d日')}",
        )

        c.setLineWidth(2)
        c.line(width * 0.2, height * 0.15, width * 0.8, height * 0.15)
        c.line(width * 0.2, height * 0.85, width * 0.8, height * 0.85)

        c.save()
        return pdf_path.exists()
    except Exception as e:
        print(f"创建分隔页失败: {e}")
        return False


def merge_pdfs(pdf_paths: list[Path], output_path: Path) -> bool:
    if not HAS_PYPDF:
        print("缺少PDF合并库，无法合并PDF")
        return False

    try:
        writer = PdfWriter()

        for pdf_path in pdf_paths:
            if pdf_path.exists():
                reader = PdfReader(str(pdf_path))
                for page in reader.pages:
                    writer.add_page(page)

        with open(output_path, "wb") as f:
            writer.write(f)

        return output_path.exists()
    except Exception as e:
        print(f"PDF合并失败: {e}")
        return False


def count_pdf_pages(pdf_path: Path) -> int:
    if not HAS_PYPDF or not pdf_path.exists():
        return 0
    try:
        return len(PdfReader(str(pdf_path)).pages)
    except Exception:
        return 0


def group_by_project(
    infos: list[StatementInfo],
    filter_project: Optional[str],
) -> dict[str, list[StatementInfo]]:
    grouped: dict[str, list[StatementInfo]] = defaultdict(list)

    for info in infos:
        if filter_project and info.project != filter_project:
            continue
        grouped[info.project].append(info)

    for project in grouped:
        grouped[project].sort(
            key=lambda item: (item.statement_date or date.min, item.zip_path.name)
        )

    return grouped


def format_date_range(infos: list[StatementInfo]) -> str:
    dates = sorted({info.statement_date for info in infos if info.statement_date})
    if not dates:
        return "未知"
    if len(dates) == 1:
        return dates[0].strftime("%Y-%m-%d")
    return f"{dates[0].strftime('%Y-%m-%d')} ~ {dates[-1].strftime('%Y-%m-%d')}"


def process_statements(
    root: Path,
    output_path: Optional[Path],
    filter_project: Optional[str],
    zoom: int,
    fit_one_page: bool,
    keep_temp: bool,
) -> Path:
    check_dependencies()

    if not PRINT_ZOOM_MIN <= zoom <= PRINT_ZOOM_MAX:
        print(f"警告: 缩放比例 {zoom}% 超出允许范围 {PRINT_ZOOM_MIN}-{PRINT_ZOOM_MAX}%，已自动调整")
        zoom = max(PRINT_ZOOM_MIN, min(PRINT_ZOOM_MAX, zoom))

    temp_base = Path(tempfile.mkdtemp(prefix="pos_print_"))

    # 优先使用已解压的 xlsx 文件，没有时才从 ZIP 解压
    xlsx_files = scan_xlsx_files(root)
    zip_files = scan_zip_files(root)

    mode_desc = "单页适配(FitToPages=1x1)" if fit_one_page else f"固定缩放 {zoom}%"
    print(f"打印设置: A4横向, {mode_desc}, 边距 {PRINT_MARGIN_CM}cm")

    all_infos: list[StatementInfo] = []
    if xlsx_files:
        print(f"找到 {len(xlsx_files)} 个已解压xlsx文件")
        for xlsx_path in xlsx_files:
            infos = parse_xlsx_file(xlsx_path)
            all_infos.extend(infos)
            print(f"  {xlsx_path.name}: {len(infos)} 个对账单")
    elif zip_files:
        print(f"找到 {len(zip_files)} 个ZIP文件")
        for zip_path in zip_files:
            infos = parse_zip_file(zip_path, temp_base)
            all_infos.extend(infos)
            print(f"  {zip_path.name}: {len(infos)} 个对账单")
    else:
        raise SystemExit(f"未找到对账单文件(zip或xlsx): {root}")

    grouped = group_by_project(all_infos, filter_project)

    print("\n项目分布:")
    for project in PROJECT_ORDER:
        count = len(grouped.get(project, []))
        print(f"  {project}: {count} 个")

    pdf_files: list[Path] = []
    project_page_stats: dict[str, int] = {}

    for project in PROJECT_ORDER:
        infos = grouped.get(project, [])
        if not infos:
            continue

        print(f"\n处理项目: {project}（{len(infos)} 份）")
        project_pages_start = sum(count_pdf_pages(p) for p in pdf_files)

        separator_path = temp_base / f"separator_{project}.pdf"
        date_range = format_date_range(infos)
        if create_separator_page(project, separator_path, len(infos), date_range):
            pdf_files.append(separator_path)
            print(f"  已生成分隔页（A4横向）")

        for info in infos:
            output_dir = info.temp_dir if info.temp_dir else temp_base
            pdf_path = output_dir / f"{info.xlsx_name}.pdf"
            ok = excel_to_pdf_reportlab(
                xlsx_path=info.xlsx_path,
                pdf_path=pdf_path,
                project=project,
                statement_date=info.statement_date,
            )
            if ok:
                info.pdf_path = pdf_path
                pdf_files.append(pdf_path)
                page_n = count_pdf_pages(pdf_path)
                marker = " [多页]" if page_n > 1 else ""
                print(f"  已转换: {info.xlsx_name} ({page_n} 页){marker}")
            else:
                print(f"  转换失败: {info.xlsx_name}")

        project_pages_end = sum(count_pdf_pages(p) for p in pdf_files)
        project_page_stats[project] = project_pages_end - project_pages_start

    if not pdf_files:
        raise SystemExit("没有成功转换的PDF文件")

    if output_path is None:
        timestamp = datetime.now().strftime("%Y%m%d")
        output_path = root / f"POS刷卡对账单合并_{timestamp}.pdf"

    if merge_pdfs(pdf_files, output_path):
        total_pages = count_pdf_pages(output_path)
        print(f"\n合并完成: {output_path}")
        print(f"总页数: {total_pages}")
        print("各项目页数分布:")
        for project, pages in project_page_stats.items():
            print(f"  {project}: {pages} 页")
    else:
        raise SystemExit("PDF合并失败")

    if not keep_temp:
        shutil.rmtree(temp_base, ignore_errors=True)
        print("临时文件已清理")
    else:
        print(f"临时文件保留在: {temp_base}")

    return output_path


def main() -> None:
    args = parse_args()

    if args.convert_one:
        if args.xlsx is None or args.pdf is None or args.project is None:
            raise SystemExit("单文件转换参数不完整")
        statement_date = date.fromisoformat(args.date) if args.date else None
        ok = excel_to_pdf_win32(
            xlsx_path=args.xlsx.resolve(),
            pdf_path=args.pdf.resolve(),
            project=args.project,
            statement_date=statement_date,
            zoom=args.zoom,
            fit_one_page=args.fit_one_page,
        )
        raise SystemExit(0 if ok else 1)

    root = args.root.resolve()

    output_path = process_statements(
        root=root,
        output_path=args.output,
        filter_project=args.project,
        zoom=args.zoom,
        fit_one_page=args.fit_one_page,
        keep_temp=args.keep_temp,
    )

    print(f"\n输出文件: {output_path}")
    print("提示: 打印时请选择 A4 横向、实际尺寸（无需缩放）")


if __name__ == "__main__":
    main()
