"""POS刷卡对账单按终端合并PDF生成器 v4

技术路线：Excel COM (win32com) 直接ExportAsFixedFormat → pypdf按终端合并
与模板.pdf完全一致：Excel自身渲染PDF，75%缩放、A4横向。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from pypdf import PdfReader, PdfWriter

# ── 常量 ──────────────────────────────────────────────────────────────

PROJECT_BY_POS = {
    "0006": "茶马",
    "0005": "园城",
    "0002": "金阶",
}

POS_PATTERN = re.compile(r"#(\d{4})")
DATE_PATTERN = re.compile(r"\.(\d{4})(\d{2})(\d{2})\.")

# Excel常量
xlLandscape = 2
xlPaperA4 = 9
xlTypePDF = 0


# ── Excel COM → PDF ──────────────────────────────────────────────────


def excel_to_pdf(xlsx_path: Path, pdf_path: Path, excel_app=None) -> bool:
    """用Excel COM将XLSX导出为PDF。与手动"打印到PDF"完全一致。

    始终使用FitToPages(1页宽×1页高)，确保每份对账单恰好1页。
    之前用Zoom=75会导致部分文件溢出到2页，已彻底修复。

    Args:
        xlsx_path: 输入XLSX路径
        pdf_path: 输出PDF路径
        excel_app: 复用的Excel实例(避免重复启动)
    """
    import win32com.client
    import pythoncom

    need_quit = False
    if excel_app is None:
        pythoncom.CoInitialize()
        excel_app = win32com.client.Dispatch("Excel.Application")
        excel_app.Visible = False
        excel_app.DisplayAlerts = False
        need_quit = True

    try:
        wb = excel_app.Workbooks.Open(str(xlsx_path.resolve()))
        ws = wb.Worksheets(1)

        # 页面设置：A4横向 + FitToPages 1×1（确保每份对账单恰好1页）
        ws.PageSetup.Orientation = xlLandscape
        ws.PageSetup.PaperSize = xlPaperA4
        ws.PageSetup.Zoom = False
        ws.PageSetup.FitToPagesWide = 1
        ws.PageSetup.FitToPagesTall = 1
        ws.PageSetup.LeftMargin = excel_app.InchesToPoints(0.2)
        ws.PageSetup.RightMargin = excel_app.InchesToPoints(0.2)
        ws.PageSetup.TopMargin = excel_app.InchesToPoints(0.2)
        ws.PageSetup.BottomMargin = excel_app.InchesToPoints(0.2)
        ws.PageSetup.CenterHorizontally = True
        ws.PageSetup.CenterVertically = False

        # 导出PDF
        ws.ExportAsFixedFormat(
            Type=xlTypePDF,
            Filename=str(pdf_path.resolve()),
            Quality=0,  # xlQualityStandard
            IncludeDocProperties=False,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
        wb.Close(False)
        return pdf_path.exists()

    except Exception as e:
        print(f"  Excel→PDF失败: {e}")
        try:
            wb.Close(False)
        except Exception:
            pass
        return False

    finally:
        if need_quit:
            try:
                excel_app.Quit()
            except Exception:
                pass


# ── POS编号检测 ──────────────────────────────────────────────────────


def detect_pos_codes(xlsx_path: Path) -> set[str]:
    """用openpyxl快速检测XLSX中包含的POS终端编号。"""
    import openpyxl
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    pos_codes: set[str] = set()
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                for m in POS_PATTERN.finditer(cell.value):
                    pos_codes.add(m.group(1))
    wb.close()
    return pos_codes


# ── 分隔页 ────────────────────────────────────────────────────────────


def create_separator_pdf(
    project: str,
    pos_code: str,
    statement_count: int,
    date_range: str,
    pdf_path: Path,
) -> bool:
    """用Playwright生成分隔页PDF。"""
    try:
        from playwright.sync_api import sync_playwright
        html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>
  @page {{ size: 297mm 210mm; margin: 5mm; }}
  body {{
    width: 100%; height: 100%;
    display: flex; flex-direction: column;
    justify-content: center; align-items: center;
    font-family: 'Microsoft YaHei', 'SimHei', sans-serif;
    background: white; margin: 0;
  }}
  h1 {{ font-size: 48px; margin-bottom: 10px; }}
  h2 {{ font-size: 28px; font-weight: normal; margin-bottom: 20px; color: #333; }}
  p {{ font-size: 18px; color: #555; margin: 5px 0; }}
</style>
</head><body>
  <h1>{project}</h1>
  <h2>POS终端 {pos_code} 刷卡对账单</h2>
  <p>对账单数量：{statement_count} 份</p>
  <p>日期范围：{date_range}</p>
  <p>生成日期：{datetime.now().strftime('%Y年%m月%d日')}</p>
</body></html>"""
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_page()
            page.set_content(html, wait_until="load")
            page.pdf(
                path=str(pdf_path),
                width="297mm", height="210mm",
                margin={"top": "5mm", "bottom": "5mm", "left": "5mm", "right": "5mm"},
                print_background=True,
            )
            browser.close()
        return pdf_path.exists()
    except Exception as e:
        print(f"  分隔页生成失败: {e}")
        return False


# ── PDF合并 ───────────────────────────────────────────────────────────


def merge_pdfs(pdf_paths: list[Path], output_path: Path) -> bool:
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
    if not pdf_path.exists():
        return 0
    try:
        return len(PdfReader(str(pdf_path)).pages)
    except Exception:
        return 0


# ── 文件扫描 ──────────────────────────────────────────────────────────


def scan_xlsx_files(root: Path) -> list[Path]:
    pos_dir = root / "POS"
    if pos_dir.exists():
        files = sorted(
            p for p in pos_dir.glob("SHOP.*.xlsx")
            if not p.name.startswith("~$")
        )
        if files:
            return files
    return sorted(
        p for p in root.glob("SHOP.*.xlsx")
        if not p.name.startswith("~$")
    )


# ── 主流程 ────────────────────────────────────────────────────────────


def format_date_range(xlsx_list: list[tuple]) -> str:
    dates = sorted({item[1] for item in xlsx_list if item[1]})
    if not dates:
        return "未知"
    if len(dates) == 1:
        return dates[0].strftime("%Y-%m-%d")
    return f"{dates[0].strftime('%Y-%m-%d')} ~ {dates[-1].strftime('%Y-%m-%d')}"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="POS刷卡对账单按终端合并PDF（Excel COM, FitToPages 1×1/A4横向）"
    )
    parser.add_argument("--root", type=Path, default=None, help="7月对账单目录")
    parser.add_argument("--output-dir", type=Path, default=None, help="输出PDF目录")
    parser.add_argument("--pos", type=str, default=None, choices=["0006", "0005", "0002"], help="仅处理指定终端")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    root = (args.root or Path(__file__).resolve().parent).resolve()
    output_dir = (args.output_dir or root).resolve()

    print(f"扫描目录: {root}")
    xlsx_files = scan_xlsx_files(root)
    if not xlsx_files:
        raise SystemExit(f"未找到对账单文件: {root}")

    print(f"找到 {len(xlsx_files)} 个对账单文件\n")

    # 检测POS编号(openpyxl快速扫描)
    xlsx_info: list[tuple[Path, set[str], Optional[date]]] = []
    for xlsx_path in xlsx_files:
        pos_codes = detect_pos_codes(xlsx_path)
        statement_date: Optional[date] = None
        m = DATE_PATTERN.search(xlsx_path.name)
        if m:
            try:
                statement_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                pass
        xlsx_info.append((xlsx_path, pos_codes, statement_date))
        pos_names = [PROJECT_BY_POS.get(c, c) for c in sorted(pos_codes)]
        print(f"  {xlsx_path.name}: 终端={sorted(pos_codes)} ({', '.join(pos_names)})")

    # 按终端分组
    terminal_data: dict[str, list[tuple[Path, Optional[date]]]] = {}
    for xlsx_path, pos_codes, stmt_date in xlsx_info:
        for code in pos_codes:
            if args.pos and code != args.pos:
                continue
            if code not in terminal_data:
                terminal_data[code] = []
            terminal_data[code].append((xlsx_path, stmt_date))

    for code in terminal_data:
        terminal_data[code].sort(key=lambda x: (x[1] or date.min, x[0].name))

    print(f"\n终端分布:")
    for code in sorted(terminal_data.keys()):
        project = PROJECT_BY_POS.get(code, "未知")
        print(f"  {code}({project}): {len(terminal_data[code])} 份")

    # 启动Excel COM（一次实例，批量处理）
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel_app = win32com.client.Dispatch("Excel.Application")
    excel_app.Visible = False
    excel_app.DisplayAlerts = False

    # 生成PDF
    temp_base = Path(tempfile.mkdtemp(prefix="pos_pdf_"))
    output_files: list[Path] = []

    try:
        for code in sorted(terminal_data.keys()):
            project = PROJECT_BY_POS.get(code, "未知")
            xlsx_list = terminal_data[code]
            print(f"\n处理终端: {code}({project})（{len(xlsx_list)} 份）")

            pdf_files: list[Path] = []

            # 分隔页
            separator_path = temp_base / f"separator_{code}.pdf"
            date_range = format_date_range(xlsx_list)
            if create_separator_pdf(project, code, len(xlsx_list), date_range, separator_path):
                pdf_files.append(separator_path)
                print(f"  已生成分隔页")

            # 逐份用Excel导出PDF
            for i, (xlsx_path, stmt_date) in enumerate(xlsx_list):
                pdf_path = temp_base / f"{code}_{i:03d}.pdf"
                if excel_to_pdf(xlsx_path, pdf_path, excel_app=excel_app):
                    pdf_files.append(pdf_path)
                    pages = count_pdf_pages(pdf_path)
                    print(f"  已导出: {xlsx_path.name} ({pages} 页, FitToPages 1×1)")
                else:
                    print(f"  导出失败: {xlsx_path.name}")

            # 合并
            timestamp = datetime.now().strftime("%Y%m")
            output_path = output_dir / f"POS刷卡对账单_{code}_{project}_{timestamp}.pdf"
            if merge_pdfs(pdf_files, output_path):
                total_pages = count_pdf_pages(output_path)
                size_mb = output_path.stat().st_size / 1024 / 1024
                print(f"  ✅ 合并完成: {output_path.name}")
                print(f"     总页数: {total_pages}, 文件大小: {size_mb:.1f} MB")
                output_files.append(output_path)
            else:
                print(f"  ❌ 合并失败: {code}({project})")

    finally:
        excel_app.Quit()
        pythoncom.CoUninitialize()

    # 清理
    shutil.rmtree(temp_base, ignore_errors=True)
    print(f"\n临时文件已清理")

    if output_files:
        print(f"生成文件:")
        for f in output_files:
            print(f"  {f}")
    else:
        raise SystemExit("没有成功生成的PDF文件")


if __name__ == "__main__":
    main()
