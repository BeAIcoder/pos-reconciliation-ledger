"""POS PDF生成器测试。"""
from pathlib import Path
from datetime import date

from pos_pdf_generator import (
    _extract_date_from_pos_file,
    find_pos_pdf_by_date,
    POS_PDF_DIR,
)
from conftest import POS_06_DIR

# 合成文件名（商户号用等长占位数字），验证日期提取
SYNTHETIC_ZIP_NAME = "SHOP.000000000000000.20260525.zip"
SYNTHETIC_XLSX_NAME = "SHOP.000000000000000.20260508.02.success.xlsx"


def test_extract_date_from_zip():
    """验证从zip文件名提取日期。"""
    d = _extract_date_from_pos_file(SYNTHETIC_ZIP_NAME)
    assert d == date(2026, 5, 25)


def test_extract_date_from_xlsx():
    """验证从xlsx文件名提取日期。"""
    d = _extract_date_from_pos_file(SYNTHETIC_XLSX_NAME)
    assert d == date(2026, 5, 8)


def test_extract_date_invalid():
    """验证无效文件名返回None。"""
    assert _extract_date_from_pos_file("random_file.txt") is None
    assert _extract_date_from_pos_file("SHOP.test.zip") is None


def test_find_pos_pdf_by_date():
    """验证按日期查找POS PDF（使用模拟目录）。"""
    import tempfile
    tmpdir = Path(tempfile.mkdtemp())

    # 创建模拟的按日POS PDF文件（文件名用合成商户号）
    (tmpdir / "SHOP.000000000000000.20260524.02.success.pdf").touch()
    (tmpdir / "SHOP.000000000000000.20260525.02.success.pdf").touch()

    try:
        # 回单日期2026-05-25，POS交易应在5-24（前1天）
        found = find_pos_pdf_by_date(tmpdir, date(2026, 5, 25), days_offset=-1)
        assert found is not None
        assert "20260524" in found.name

        # 回单日期2026-05-26，POS交易应在5-25
        found = find_pos_pdf_by_date(tmpdir, date(2026, 5, 26), days_offset=-1)
        assert found is not None
        assert "20260525" in found.name

        # 回单日期2026-05-01，无对应POS PDF
        found = find_pos_pdf_by_date(tmpdir, date(2026, 5, 1), days_offset=-1)
        assert found is None
    finally:
        import shutil
        shutil.rmtree(tmpdir)


def test_generate_single_pos_pdf():
    """验证单个xlsx能转成PDF（需要Excel/win32com）。"""
    import pytest

    # 查找一个已解压的xlsx文件
    xlsx_files = list(POS_06_DIR.rglob("SHOP.*.xlsx")) if POS_06_DIR.exists() else []
    if not xlsx_files:
        pytest.skip("无xlsx样本文件")

    from pos_pdf_generator import generate_pos_pdf_for_file

    xlsx_path = xlsx_files[0]
    output_dir = POS_PDF_DIR / "test"
    pdf_path = generate_pos_pdf_for_file(xlsx_path, output_dir)

    if pdf_path is None:
        pytest.skip("win32com/Excel不可用，跳过转换测试")

    assert pdf_path.exists()
    assert pdf_path.stat().st_size > 0

    # 清理
    pdf_path.unlink()
