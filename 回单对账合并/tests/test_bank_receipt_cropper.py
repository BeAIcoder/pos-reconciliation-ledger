"""裁切器测试。"""
from pathlib import Path

from bank_receipt_cropper import crop_single_receipt, verify_cropped_pdf
from bank_receipt_parser import parse_pdf
from conftest import account_names, find_configured_pdf

_BANKS = account_names()
SAMPLE_BANK = _BANKS[0] if _BANKS else None
SAMPLE_PDF = find_configured_pdf("5.1-6.15", bank=SAMPLE_BANK) if SAMPLE_BANK else None


def test_crop_single_receipt():
    if SAMPLE_PDF is None or not SAMPLE_PDF.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    receipts = parse_pdf(SAMPLE_PDF, SAMPLE_BANK)
    assert len(receipts) > 0
    r = receipts[0]

    output_path = Path("output/test_receipt_crop.pdf")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    crop_single_receipt(
        pdf_path=SAMPLE_PDF,
        page_index=r.page_index,
        y_top=r.y_top,
        y_bottom=r.y_bottom,
        output_path=output_path,
    )
    assert output_path.exists()
    assert output_path.stat().st_size > 0


def test_verify_cropped_pdf():
    output_path = Path("output/test_receipt_crop.pdf")
    if not output_path.exists():
        import pytest
        pytest.skip("裁切文件不存在，先运行test_crop_single_receipt")

    assert verify_cropped_pdf(output_path), "裁切PDF应恰好含1张回单"


def test_cropped_pdf_contains_correct_fields():
    """用pymupdf渲染验证裁切PDF含正确的回单字段。"""
    output_path = Path("output/test_receipt_crop.pdf")
    if not output_path.exists():
        import pytest
        pytest.skip("裁切文件不存在")

    import fitz
    with fitz.open(str(output_path)) as doc:
        text = doc[0].get_text()
        assert "收单清算款" in text
        assert "交易净计金额" in text
