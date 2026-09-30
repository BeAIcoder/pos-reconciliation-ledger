"""POS对账单PDF生成器：将每个SHOP.*.xlsx转换为按日单页PDF。

复用batch_print_pos_pdf.py的excel_to_pdf_subprocess（win32com子进程转换），
避免COM对象挂起。每个xlsx含当天所有项目小计，一页PDF覆盖全部项目。
"""
from __future__ import annotations

import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from config import POS_FILE_DATE_PATTERN, YEAR_DIR, MERGED_DIR, POS_STATEMENTS_DIR


# batch_print_pos_pdf.py 查找：优先用本项目内的归档副本（随项目迁移），
# 找不到时回退到年度数据目录的 06/（网盘工作目录部署形态）
_LOCAL_BATCH_PRINT = Path(__file__).resolve().parent / "batch_print_pos_pdf.py"
_BATCH_PRINT_FALLBACK = YEAR_DIR / "06"
BATCH_PRINT_SCRIPT = _LOCAL_BATCH_PRINT if _LOCAL_BATCH_PRINT.exists() else _BATCH_PRINT_FALLBACK / "batch_print_pos_pdf.py"
BATCH_PRINT_DIR = BATCH_PRINT_SCRIPT.parent

# 按日POS PDF输出目录
POS_PDF_DIR = MERGED_DIR / "pos_pages"

# 默认缩放和适应一页
DEFAULT_ZOOM = 65
DEFAULT_FIT_ONE_PAGE = True

# batch_print_pos_pdf.py的--project参数限制为茶马/园城/金阶
# 这里选"茶马"作为通用页眉文字（每个xlsx含所有项目，这只是页眉标签）
DEFAULT_PROJECT_NAME = "茶马"


def _extract_date_from_pos_file(filename: str) -> date | None:
    """从POS文件名提取日期：SHOP.105731065130066.20260525.zip → date(2026,5,25)。"""
    m = re.search(POS_FILE_DATE_PATTERN, filename)
    if not m:
        m = re.search(r"\.(\d{8})\.", filename)
    if not m:
        return None
    raw = m.group(1)
    try:
        return datetime.strptime(raw, "%Y%m%d").date()
    except ValueError:
        return None


def _ensure_batch_print_importable():
    """将batch_print_pos_pdf.py所在目录加入sys.path，使其可被导入。"""
    dir_str = str(BATCH_PRINT_DIR)
    if dir_str not in sys.path:
        sys.path.insert(0, dir_str)


def generate_pos_pdf_for_file(
    xlsx_path: Path,
    output_dir: Path,
    project_name: str = DEFAULT_PROJECT_NAME,
    statement_date: date | None = None,
) -> Path | None:
    """将单个SHOP.*.xlsx转换为按日PDF。

    复用batch_print_pos_pdf.py的excel_to_pdf_subprocess（子进程调用win32com）。
    输出文件名：SHOP.105731065130066.{YYYYMMDD}.pdf

    Args:
        xlsx_path: xlsx文件路径（zip会先解压）
        output_dir: 输出目录
        project_name: 页眉项目名（默认"全部"，因每个xlsx含所有项目）
        statement_date: 对账单日期（从文件名提取）

    Returns:
        成功返回PDF路径，失败返回None
    """
    if statement_date is None:
        statement_date = _extract_date_from_pos_file(xlsx_path.name)
        if statement_date is None:
            print(f"  跳过(无法提取日期): {xlsx_path.name}")
            return None

    output_dir.mkdir(parents=True, exist_ok=True)

    # 输出文件名：用xlsx文件名替换.xlsx为.pdf
    pdf_name = xlsx_path.stem + ".pdf"
    pdf_path = output_dir / pdf_name

    # 如果已存在且比xlsx新，跳过
    if pdf_path.exists() and pdf_path.stat().st_mtime > xlsx_path.stat().st_mtime:
        return pdf_path

    # 直接用win32com转换（不使用页眉，避免与正文首行重叠）
    ok = _excel_to_pdf_direct(xlsx_path.resolve(), pdf_path.resolve(), statement_date)

    if ok and pdf_path.exists():
        return pdf_path
    else:
        print(f"  转换失败: {xlsx_path.name}")
        return None


def generate_pos_pdf_for_zip(
    zip_path: Path,
    output_dir: Path,
    project_name: str = DEFAULT_PROJECT_NAME,
) -> Path | None:
    """将zip中的xlsx解压后转换为PDF。"""
    import tempfile
    import zipfile

    statement_date = _extract_date_from_pos_file(zip_path.name)
    if statement_date is None:
        print(f"  跳过(无法提取日期): {zip_path.name}")
        return None

    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(zip_path) as z:
            names = z.namelist()
            if not names:
                return None
            xlsx_name = names[0]
            xlsx_path = Path(tmpdir) / xlsx_name
            z.extract(xlsx_name, tmpdir)

        return generate_pos_pdf_for_file(xlsx_path, output_dir, project_name, statement_date)


def generate_all_pos_pdfs(
    root_dir: Path,
    output_dir: Path | None = None,
    project_name: str = DEFAULT_PROJECT_NAME,
) -> dict[str, Path]:
    """批量生成按日POS PDF。

    扫描root_dir及其子目录下的SHOP.*.zip和SHOP.*.xlsx文件，
    为每个文件生成一个按日PDF。

    Args:
        root_dir: POS对账单根目录（如2026年/）
        output_dir: 输出目录（默认output/merged/pos_pages/）
        project_name: 页眉项目名

    Returns:
        {statement_date_str: pdf_path} 映射
    """
    if output_dir is None:
        output_dir = POS_PDF_DIR

    output_dir.mkdir(parents=True, exist_ok=True)
    result: dict[str, Path] = {}

    # 收集所有POS文件（zip和xlsx）
    pos_files: list[tuple[Path, str]] = []  # (path, type)

    for zip_path in sorted(root_dir.rglob("SHOP.*.zip")):
        d = _extract_date_from_pos_file(zip_path.name)
        if d:
            pos_files.append((zip_path, "zip"))

    for xlsx_path in sorted(root_dir.rglob("SHOP.*.xlsx")):
        d = _extract_date_from_pos_file(xlsx_path.name)
        if d:
            pos_files.append((xlsx_path, "xlsx"))

    # 去重：同日期的zip和xlsx只处理一次（优先zip）
    seen_dates: set[date] = set()
    unique_files: list[tuple[Path, str]] = []
    for path, ftype in pos_files:
        d = _extract_date_from_pos_file(path.name)
        if d and d not in seen_dates:
            seen_dates.add(d)
            unique_files.append((path, ftype))

    print(f"  发现{len(unique_files)}个POS文件待转换")

    for i, (path, ftype) in enumerate(unique_files, 1):
        d = _extract_date_from_pos_file(path.name)
        date_str = d.strftime("%Y%m%d") if d else "unknown"

        if ftype == "zip":
            pdf_path = generate_pos_pdf_for_zip(path, output_dir, project_name)
        else:
            pdf_path = generate_pos_pdf_for_file(path, output_dir, project_name, d)

        if pdf_path:
            result[date_str] = pdf_path
            print(f"  [{i}/{len(unique_files)}] ✓ {path.name} → {pdf_path.name}")
        else:
            print(f"  [{i}/{len(unique_files)}] ✗ {path.name}")

    return result


def find_pos_pdf_by_date(
    pos_pdf_dir: Path,
    target_date: date,
    days_offset: int = -1,
) -> Path | None:
    """按日期查找按日POS PDF。

    由于清算延迟1天，回单日期的POS交易通常在前一天。
    先尝试days_offset（默认-1=前一天），找不到再尝试当天和±2天。

    Args:
        pos_pdf_dir: 按日POS PDF目录
        target_date: 回单日期
        days_offset: 优先尝试的日期偏移

    Returns:
        找到的PDF路径，或None
    """
    # 优先尝试的日期顺序：前一天、当天、前2天、后1天
    offsets_to_try = [days_offset, 0, -2, 1, -3, 2]
    seen: set[int] = set()
    for offset in offsets_to_try:
        if offset in seen:
            continue
        seen.add(offset)
        check_date = target_date + timedelta(days=offset)
        date_str = check_date.strftime("%Y%m%d")
        candidates = list(pos_pdf_dir.glob(f"*{date_str}*.pdf"))
        if candidates:
            return candidates[0]

    return None


def _excel_to_pdf_direct(
    xlsx_path: Path,
    pdf_path: Path,
    statement_date: date | None = None,
) -> bool:
    """直接用win32com将xlsx转为PDF，不使用页眉（避免与正文重叠）。

    子进程调用，避免COM挂起影响主进程。
    """
    import subprocess
    import sys

    code = f'''
import sys
sys.path.insert(0, r"{BATCH_PRINT_DIR}")
from pathlib import Path
from datetime import date
try:
    import pythoncom, win32com.client
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False
    excel.ScreenUpdating = False
    wb = excel.Workbooks.Open(r"{xlsx_path}", UpdateLinks=0, ReadOnly=True)
    for sheet in wb.Worksheets:
        page = sheet.PageSetup
        page.Orientation = 2  # XL_LANDSCAPE
        page.PaperSize = 9     # XL_PAPER_A4
        page.Zoom = False
        page.FitToPagesWide = 1
        page.FitToPagesTall = 1
        page.LeftMargin = 0.5 / 2.54
        page.RightMargin = 0.5 / 2.54
        page.TopMargin = 0.5 / 2.54
        page.BottomMargin = 0.5 / 2.54
        page.HeaderMargin = 0
        page.FooterMargin = 0
        page.CenterHorizontally = True
        page.LeftHeader = ""
        page.CenterHeader = ""
        page.RightHeader = ""
        page.LeftFooter = ""
        page.CenterFooter = ""
        page.RightFooter = ""
        page.PrintArea = ""
    wb.ExportAsFixedFormat(0, r"{pdf_path}", 0, True, False)
    wb.Close(False)
    excel.Quit()
    pythoncom.CoUninitialize()
    print("OK")
except Exception as e:
    print("ERROR: " + str(e))
    sys.exit(1)
'''

    try:
        result = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True, text=True, timeout=120,
        )
        if result.returncode == 0 and "OK" in result.stdout:
            return pdf_path.exists()
        else:
            print(f"  转换失败: {xlsx_path.name}")
            if result.stderr.strip():
                print(f"  {result.stderr.strip()[:200]}")
            if result.stdout.strip() and "ERROR" in result.stdout:
                print(f"  {result.stdout.strip()[:200]}")
            return False
    except subprocess.TimeoutExpired:
        print(f"  转换超时: {xlsx_path.name}")
        return False
