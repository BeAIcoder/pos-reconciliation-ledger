"""银行回单解析器测试。"""
from datetime import date
from decimal import Decimal

from bank_receipt_parser import (
    ReceiptRecord,
    parse_pdf,
    parse_all_banks,
    _parse_decimal,
    _parse_date,
)
from conftest import BANK_PDF_DIR, account_names, find_configured_pdf

# 样本 PDF 从本机配置的账户清单里取（5.1-6.15 回单），测试不写死真实账号标识
_BANKS = account_names()
SAMPLE_BANK = _BANKS[0] if len(_BANKS) >= 1 else None
SAMPLE_PDF = find_configured_pdf("5.1-6.15", bank=SAMPLE_BANK) if SAMPLE_BANK else None
SAMPLE_BANK_B = _BANKS[1] if len(_BANKS) >= 2 else None
SAMPLE_PDF_B = find_configured_pdf("5.1-6.15", bank=SAMPLE_BANK_B) if SAMPLE_BANK_B else None


def test_parse_decimal():
    assert _parse_decimal("17,223.33") == Decimal("17223.33")
    assert _parse_decimal("0.00") == Decimal("0")
    assert _parse_decimal("") == Decimal("0")


def test_parse_date():
    d = _parse_date("2026年05月01日")
    assert d == date(2026, 5, 1)
    assert _parse_date("无效文本") is None


def test_parse_pdf_finds_pos_receipts():
    """验证能从样本PDF中提取POS清算回单。"""
    if SAMPLE_PDF is None or not SAMPLE_PDF.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    records = parse_pdf(SAMPLE_PDF, SAMPLE_BANK)
    assert len(records) > 0, "应至少找到1张POS清算回单"

    r = records[0]
    assert r.bank == SAMPLE_BANK
    assert r.receipt_date == date(2026, 5, 1)
    assert r.project_code == "0002"
    assert r.project_name == "金阶"
    assert r.gross_amount == Decimal("17292.50")
    assert r.fee_amount == Decimal("69.17")
    assert r.net_amount == Decimal("17223.33")
    assert r.txn_count == 1
    assert "收单清算款" in r.purpose


def test_parse_pdf_skips_non_pos_receipts():
    """验证非POS回单（电汇/转账）被跳过。"""
    if SAMPLE_PDF is None or not SAMPLE_PDF.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    records = parse_pdf(SAMPLE_PDF, SAMPLE_BANK)
    for r in records:
        assert "收单清算款" in r.raw_text


def test_parse_pdf_records_have_coordinates():
    """验证每条记录有有效的Y坐标。"""
    if SAMPLE_PDF is None or not SAMPLE_PDF.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    records = parse_pdf(SAMPLE_PDF, SAMPLE_BANK)
    for r in records:
        assert r.y_top > 0
        assert r.y_bottom > r.y_top


def test_parse_pdf_second_account_finds_yuancheng_receipts():
    """验证第二个账户的样本PDF能提取园城(0005)POS清算回单。"""
    if SAMPLE_PDF_B is None or not SAMPLE_PDF_B.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    records = parse_pdf(SAMPLE_PDF_B, SAMPLE_BANK_B)
    assert len(records) > 0, "应至少找到1张园城POS清算回单"

    for r in records:
        assert r.project_code == "0005"
        assert r.project_name == "园城"
        assert r.bank == SAMPLE_BANK_B


def test_parse_all_banks_finds_both_accounts():
    """验证parse_all_banks能同时处理两个已配置账户。"""
    if SAMPLE_PDF is None or SAMPLE_PDF_B is None or not SAMPLE_PDF.exists() or not SAMPLE_PDF_B.exists():
        import pytest
        pytest.skip("样本PDF不存在")

    records = parse_all_banks(BANK_PDF_DIR)
    banks_found = {r.bank for r in records}
    assert SAMPLE_BANK in banks_found, "应含第一个账户的回单"
    assert SAMPLE_BANK_B in banks_found, "应含第二个账户的回单"

    projects_found = {r.project_code for r in records}
    assert "0005" in projects_found, "应含园城(0005)"
    assert "0002" in projects_found, "应含金阶(0002)"
