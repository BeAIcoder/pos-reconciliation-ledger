"""POS数据加载器测试。"""
from pathlib import Path
from datetime import date
from decimal import Decimal

from pos_data_loader import (
    PosSubtotal,
    parse_zip,
    parse_xlsx,
    load_pos_subtotals,
    _extract_date_from_filename,
    _parse_decimal,
)
from conftest import POS_06_DIR


SAMPLE_ZIP = POS_06_DIR / "SHOP.105731065130066.20260525.zip"


def test_extract_date_from_filename():
    d = _extract_date_from_filename("SHOP.105731065130066.20260525.zip")
    assert d == date(2026, 5, 25)


def test_parse_decimal():
    assert _parse_decimal("23,746.11") == Decimal("23746.11")
    assert _parse_decimal(None) == Decimal("0")
    assert _parse_decimal("-") == Decimal("0")


def test_parse_zip_extracts_subtotals():
    if not SAMPLE_ZIP.exists():
        import pytest
        pytest.skip(f"样本zip不存在: {SAMPLE_ZIP}")

    subtotals = parse_zip(SAMPLE_ZIP)
    assert len(subtotals) > 0

    found_projects = {s.project_code for s in subtotals}
    assert "0006" in found_projects, f"应含0006(茶马)，实际: {found_projects}"

    cm = next(s for s in subtotals if s.project_code == "0006")
    assert cm.project_name == "茶马"
    assert cm.statement_date == date(2026, 5, 25)
    assert cm.gross_amount == Decimal("26160.00")
    assert cm.fee_amount == Decimal("104.64")
    assert cm.settle_amount == Decimal("26055.36")
    assert cm.txn_count == 4


def test_load_pos_subtotals_from_dir():
    if not POS_06_DIR.exists():
        import pytest
        pytest.skip(f"目录不存在: {POS_06_DIR}")

    subtotals = load_pos_subtotals(POS_06_DIR)
    assert len(subtotals) > 10

    for s in subtotals:
        assert s.project_code in ("0002", "0005", "0006")
        assert s.statement_date is not None
        assert s.gross_amount >= 0
