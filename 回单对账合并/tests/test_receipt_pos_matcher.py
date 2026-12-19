"""匹配器测试。"""
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

from receipt_pos_matcher import (
    MatchStatus,
    MatchResult,
    match_receipts_to_pos,
    compute_match_rate,
    build_pos_index,
)
from bank_receipt_parser import ReceiptRecord
from pos_data_loader import PosSubtotal
from config import REPORTS_DIR


def _make_receipt(d, proj, net, count=1):
    return ReceiptRecord(
        receipt_id="test", bank="测试银行", receipt_date=d,
        gross_amount=net, fee_amount=Decimal("0"), net_amount=net,
        txn_count=count, project_code=proj, project_name="",
        purpose="", pdf_path="test.pdf", page_index=0,
        y_top=0, y_bottom=100, raw_text="",
    )


def _make_pos(d, proj, settle, count=1):
    return PosSubtotal(
        project_code=proj, project_name="", statement_date=d,
        gross_amount=settle, fee_amount=Decimal("0"),
        settle_amount=settle, txn_count=count,
        source_file="test.zip", source_sheet="sheet1",
    )


def test_exact_match():
    d = date(2026, 5, 8)
    receipts = [_make_receipt(d, "0002", Decimal("1000.00"))]
    pos = [_make_pos(d, "0002", Decimal("1000.00"))]
    results = match_receipts_to_pos(receipts, pos)
    assert len(results) == 1
    assert results[0].status == MatchStatus.EXACT
    assert results[0].matched_pos is not None


def test_fuzzy_match_date_tolerance():
    receipt_date = date(2026, 5, 9)
    pos_date = date(2026, 5, 8)
    receipts = [_make_receipt(receipt_date, "0006", Decimal("2000.00"))]
    pos = [_make_pos(pos_date, "0006", Decimal("2000.00"))]
    results = match_receipts_to_pos(receipts, pos)
    assert results[0].status == MatchStatus.FUZZY
    assert results[0].days_delta == 1


def test_disambiguation_by_count():
    d = date(2026, 5, 8)
    receipts = [_make_receipt(d, "0002", Decimal("1000.00"), count=3)]
    pos = [
        _make_pos(d, "0002", Decimal("1000.00"), count=2),
        _make_pos(d, "0002", Decimal("1000.00"), count=3),
    ]
    results = match_receipts_to_pos(receipts, pos)
    assert results[0].status == MatchStatus.EXACT_AFTER_DISAMBIG
    assert results[0].matched_pos.txn_count == 3


def test_not_found():
    receipts = [_make_receipt(date(2026, 5, 8), "0002", Decimal("9999.00"))]
    pos = [_make_pos(date(2026, 5, 8), "0002", Decimal("1000.00"))]
    results = match_receipts_to_pos(receipts, pos)
    assert results[0].status == MatchStatus.NOT_FOUND


def test_match_rate():
    results = [
        MatchResult(receipt=_make_receipt(date(2026,1,1),"0002",Decimal("1")), status=MatchStatus.EXACT),
        MatchResult(receipt=_make_receipt(date(2026,1,2),"0002",Decimal("1")), status=MatchStatus.NOT_FOUND),
    ]
    rate = compute_match_rate(results)
    assert rate == 0.5


def test_full_pipeline_with_real_data():
    """端到端测试：用真实数据验证匹配率≥95%。

    银行回单PDF覆盖5月1日-6月16日，POS数据按月分目录存放：
    - 05/POS 覆盖4月底-5月22日（对应5月初-5月中旬回单）
    - 06/    覆盖5月25日-6月底（对应5月底-6月回单）
    两目录均需加载才能覆盖回单PDF完整日期范围。

    注意：06/目录同时存在.zip与.02.success.xlsx两份相同POS数据，
    会产生重复小计导致歧义，需按(project, date, amount, count)去重。
    """
    from bank_receipt_parser import parse_pdf
    from pos_data_loader import load_pos_subtotals
    from conftest import POS_05_DIR, POS_06_DIR, account_names, find_configured_pdf

    banks = account_names()
    sample_bank = banks[0] if banks else None
    sample_pdf = find_configured_pdf("5.1-6.15", bank=sample_bank) if sample_bank else None
    if sample_pdf is None or not sample_pdf.exists() or not POS_05_DIR.exists() or not POS_06_DIR.exists():
        import pytest
        pytest.skip("样本数据不存在")

    receipts = parse_pdf(sample_pdf, sample_bank)

    if len(receipts) < 5:
        import pytest
        pytest.skip(f"回单数据不足: {len(receipts)}")

    # 合并05/POS与06/两目录的POS小计（load_pos_subtotals自动去重zip/xlsx重复）
    pos_subtotals = load_pos_subtotals(POS_05_DIR) + load_pos_subtotals(POS_06_DIR)

    results = match_receipts_to_pos(receipts, pos_subtotals)
    rate = compute_match_rate(results)

    print(f"\n回单数: {len(receipts)}, POS小计数: {len(pos_subtotals)}, 匹配率: {rate:.1%}")
    for r in results:
        status_icon = "OK" if r.status in (MatchStatus.EXACT, MatchStatus.EXACT_AFTER_DISAMBIG, MatchStatus.FUZZY) else "XX"
        pos_date = r.matched_pos.statement_date if r.matched_pos else "N/A"
        print(f"  [{status_icon}] {r.receipt.receipt_date} {r.receipt.project_name} net={r.receipt.net_amount} -> POS:{pos_date} [{r.status.value}] {r.reason}")

    assert rate >= 0.95, f"匹配率{rate:.1%} < 95%"
