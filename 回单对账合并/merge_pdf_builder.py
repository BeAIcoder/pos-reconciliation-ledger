"""合并PDF构建器：按项目分组，将POS对账单与裁切回单合并为最终PDF。

编排：按POS交易日期排序，同一POS对账单页后紧跟该日该项目的匹配回单页。
POS对账单xlsx含当天所有项目小计，但合并PDF按项目分组，
所以同一POS页只在该项目首次出现时嵌入，后续同日同项目回单不再重复嵌入POS页。
"""
from __future__ import annotations

from pathlib import Path

from pypdf import PdfReader, PdfWriter

from receipt_pos_matcher import MatchResult, MatchStatus
from bank_receipt_parser import ReceiptRecord
from pos_data_loader import PosSubtotal
from config import MERGED_DIR, PROJECT_BY_POS_CODE


def build_project_merged_pdf(
    project_name: str,
    results: list[MatchResult],
    pos_pdf_dir: Path,
    receipt_pdf_map: dict[str, Path],
    output_path: Path | None = None,
) -> Path:
    """为单个项目构建合并PDF。

    每条匹配记录生成：[POS对账单页] + [银行回单页]。
    POS页含当天所有项目小计（不按项目裁切），回单页是单笔清算回单。
    同一POS PDF文件不重复嵌入（用pos_pdf_path去重）。
    """
    if output_path is None:
        output_path = MERGED_DIR / f"{project_name}_POS对账回单合并.pdf"

    writer = PdfWriter()
    last_pos_pdf = None  # 去重：避免同一POS PDF重复嵌入

    sorted_results = sorted(results, key=lambda r: r.receipt.receipt_date)

    for r in sorted_results:
        receipt = r.receipt

        # 嵌入POS对账单页（同文件不重复嵌入）
        pos_pdf_path = _find_pos_pdf(pos_pdf_dir, receipt)
        if pos_pdf_path and pos_pdf_path.exists() and pos_pdf_path != last_pos_pdf:
            pos_reader = PdfReader(str(pos_pdf_path))
            for page in pos_reader.pages:
                writer.add_page(page)
            last_pos_pdf = pos_pdf_path
        elif not pos_pdf_path or not pos_pdf_path.exists():
            _add_placeholder_page(writer, f"POS对账单缺失\n{receipt.receipt_date} {receipt.project_name}")

        # 嵌入银行回单页
        if r.status in (MatchStatus.EXACT, MatchStatus.EXACT_AFTER_DISAMBIG, MatchStatus.FUZZY):
            receipt_pdf = receipt_pdf_map.get(receipt.receipt_id)
            if receipt_pdf and receipt_pdf.exists():
                receipt_reader = PdfReader(str(receipt_pdf))
                for page in receipt_reader.pages:
                    writer.add_page(page)
            else:
                _add_placeholder_page(writer, f"回单裁切文件缺失\n{receipt.receipt_id}")
        else:
            _add_placeholder_page(writer, f"无匹配回单\n{receipt.receipt_date} {receipt.project_name} [{r.status.value}]")

    writer.write(str(output_path))
    return output_path


def _find_pos_pdf(pos_pdf_dir: Path, receipt: ReceiptRecord) -> Path | None:
    """查找POS对账单PDF文件。

    优先用pos_pdf_generator.find_pos_pdf_by_date按清算日期(回单日期-1天)匹配，
    因为POS交易日期通常比银行清算日期早1天。
    如果按日PDF目录中没有，回退到项目名匹配（月度聚合PDF）。
    """
    try:
        from pos_pdf_generator import find_pos_pdf_by_date
        found = find_pos_pdf_by_date(pos_pdf_dir, receipt.receipt_date, days_offset=-1)
        if found:
            return found
    except ImportError:
        pass

    # 回退：按项目名匹配月度聚合PDF
    project_pinyin = {"茶马": "茶马", "园城": "园城", "金阶": "金阶"}
    proj = project_pinyin.get(receipt.project_name, "")
    candidates = list(pos_pdf_dir.glob(f"*{proj}*.pdf"))
    if candidates:
        return candidates[0]

    return None


def _add_placeholder_page(writer: PdfWriter, message: str):
    """添加占位页（含说明文字）。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    import io

    font_name = "SimSun"
    font_paths = [
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
    ]
    for fp in font_paths:
        try:
            pdfmetrics.registerFont(TTFont(font_name, fp))
            break
        except Exception:
            continue

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setFont(font_name, 14)
    y = 700
    for line in message.split("\n"):
        c.drawString(100, y, line)
        y -= 30
    c.save()
    buf.seek(0)

    from pypdf import PdfReader as PR
    placeholder_reader = PR(buf)
    writer.add_page(placeholder_reader.pages[0])


def build_all_project_pdfs(
    results: list[MatchResult],
    pos_pdf_dir: Path,
    receipt_pdf_map: dict[str, Path],
) -> list[Path]:
    """为所有项目构建合并PDF。"""
    output_paths: list[Path] = []

    for project_name in ("茶马", "园城", "金阶"):
        project_results = [r for r in results if r.receipt.project_name == project_name]
        if not project_results:
            print(f"  {project_name}: 无回单数据，跳过")
            continue

        output_path = build_project_merged_pdf(
            project_name=project_name,
            results=project_results,
            pos_pdf_dir=pos_pdf_dir,
            receipt_pdf_map=receipt_pdf_map,
        )
        output_paths.append(output_path)
        print(f"  {project_name}: {len(project_results)} 笔 → {output_path.name}")

    return output_paths
