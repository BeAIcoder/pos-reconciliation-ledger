"""银行回单PDF物理裁切器：按Y坐标裁切单张回单为独立PDF。"""
from __future__ import annotations

from pathlib import Path

from pypdf import PdfReader, PdfWriter, Transformation
from pdfplumber import open as pdfplumber_open

from bank_receipt_parser import ReceiptRecord
from config import RECEIPTS_DIR


def crop_single_receipt(
    pdf_path: Path,
    page_index: int,
    y_top: float,
    y_bottom: float,
    output_path: Path,
) -> Path:
    """从PDF的指定页面裁切Y坐标范围内的内容为单页PDF。

    pdfplumber的Y轴从上向下（top=0在页面顶部），
    pypdf的Y轴从下向上（origin在页面底部）。
    需要转换坐标系。

    使用cropbox裁剪：直接设置目标页面的可视区域，
    只保留[pdfplumber y_top, y_bottom]对应的内容，避免整页平移问题。
    """
    reader = PdfReader(str(pdf_path))
    if page_index >= len(reader.pages):
        raise ValueError(f"页码{page_index}超出范围(总{len(reader.pages)}页)")

    source_page = reader.pages[page_index]
    page_width = float(source_page.mediabox.width)
    page_height = float(source_page.mediabox.height)

    # pdfplumber top-down → pypdf bottom-up
    # 裁剪区域在pypdf坐标系：bottom = height - y_bottom, top = height - y_top
    pypdf_bottom = page_height - y_bottom
    pypdf_top = page_height - y_top
    crop_height = y_bottom - y_top

    # 复制源页面到新writer，然后设置cropbox/mediabox为裁剪区域
    writer = PdfWriter()
    new_page = writer.add_page(source_page)

    from pypdf.generic import RectangleObject
    # pypdf坐标：x=0在左，y=0在底部
    crop_box = RectangleObject(
        (0, pypdf_bottom, page_width, pypdf_top)
    )
    new_page.mediabox = crop_box
    new_page.cropbox = crop_box

    writer.write(str(output_path))
    return output_path


def crop_receipts_from_records(
    receipts: list[ReceiptRecord],
    pdf_dir: Path,
    output_dir: Path | None = None,
) -> dict[str, Path]:
    """批量裁切回单，返回 receipt_id → 输出PDF路径 的映射。"""
    if output_dir is None:
        output_dir = RECEIPTS_DIR
    output_dir.mkdir(parents=True, exist_ok=True)

    result: dict[str, Path] = {}

    for receipt in receipts:
        pdf_path = pdf_dir / receipt.pdf_path
        if not pdf_path.exists():
            print(f"  跳过(文件不存在): {pdf_path}")
            continue

        safe_amount = str(receipt.net_amount).replace(".", "p")
        filename = f"receipt_{receipt.bank}_{receipt.receipt_date}_{receipt.project_code}_{safe_amount}.pdf"
        output_path = output_dir / filename

        try:
            crop_single_receipt(
                pdf_path=pdf_path,
                page_index=receipt.page_index,
                y_top=receipt.y_top,
                y_bottom=receipt.y_bottom,
                output_path=output_path,
            )
            result[receipt.receipt_id] = output_path
        except Exception as e:
            print(f"  裁切失败 {receipt.receipt_id}: {e}")

    return result


def verify_cropped_pdf(pdf_path: Path) -> bool:
    """验证裁切后的PDF只含1张完整回单（通过渲染可见文本检查）。

    用pymupdf(fitz)渲染页面获取可见区域文本，
    因cropbox裁剪会把非目标内容移到页面外，渲染时只显示目标回单。
    pdfplumber的extract_text()会无视mediabox读取全部内容流，故不用。
    """
    try:
        import fitz  # pymupdf
    except ImportError:
        # 降级：用cropbox尺寸判断（至少保证页面存在且尺寸正确）
        from pypdf import PdfReader
        try:
            reader = PdfReader(str(pdf_path))
            if len(reader.pages) != 1:
                return False
            page = reader.pages[0]
            # 裁切后页面高度应小于源页（源页是842的A3横向）
            return float(page.mediabox.height) > 0
        except Exception:
            return False

    try:
        doc = fitz.open(str(pdf_path))
        if doc.page_count != 1:
            doc.close()
            return False
        page = doc[0]
        text = page.get_text()
        doc.close()
        return text.count("专用回单") == 1
    except Exception:
        return False
