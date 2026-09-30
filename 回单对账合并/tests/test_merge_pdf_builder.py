"""合并PDF构建器测试。"""
from datetime import date
from decimal import Decimal
from pathlib import Path

from merge_pdf_builder import build_project_merged_pdf, build_all_project_pdfs
from receipt_pos_matcher import MatchResult, MatchStatus
from bank_receipt_parser import ReceiptRecord
from pos_data_loader import PosSubtotal
from config import MERGED_DIR


def _make_receipt(d, proj_name, proj_code, net, rid="test"):
    return ReceiptRecord(
        receipt_id=rid, bank="建行0354", receipt_date=d,
        gross_amount=net, fee_amount=Decimal("0"), net_amount=net,
        txn_count=1, project_code=proj_code, project_name=proj_name,
        purpose="", pdf_path="test.pdf", page_index=0,
        y_top=0, y_bottom=100, raw_text="",
    )


def _make_pos(d, proj_code, settle):
    return PosSubtotal(
        project_code=proj_code, project_name="", statement_date=d,
        gross_amount=settle, fee_amount=Decimal("0"),
        settle_amount=settle, txn_count=1,
        source_file="test.zip", source_sheet="sheet1",
    )


def test_build_project_merged_pdf_creates_file():
    """验证合并PDF文件被创建。"""
    receipt = _make_receipt(date(2026, 5, 1), "金阶", "0002", Decimal("1000"))
    pos = _make_pos(date(2026, 5, 1), "0002", Decimal("1000"))
    result = MatchResult(receipt=receipt, status=MatchStatus.EXACT, matched_pos=pos)

    output = MERGED_DIR / "test_merge.pdf"
    build_project_merged_pdf(
        project_name="金阶",
        results=[result],
        pos_pdf_dir=Path("nonexistent"),
        receipt_pdf_map={},
        output_path=output,
    )
    assert output.exists()
    assert output.stat().st_size > 0
    output.unlink()


def test_build_all_project_pdfs():
    """验证3个项目PDF生成。"""
    receipts = [
        _make_receipt(date(2026, 5, 1), "茶马", "0006", Decimal("100"), "r1"),
        _make_receipt(date(2026, 5, 1), "园城", "0005", Decimal("200"), "r2"),
        _make_receipt(date(2026, 5, 1), "金阶", "0002", Decimal("300"), "r3"),
    ]
    results = [
        MatchResult(receipt=receipts[0], status=MatchStatus.EXACT, matched_pos=_make_pos(date(2026,5,1),"0006",Decimal("100"))),
        MatchResult(receipt=receipts[1], status=MatchStatus.EXACT, matched_pos=_make_pos(date(2026,5,1),"0005",Decimal("200"))),
        MatchResult(receipt=receipts[2], status=MatchStatus.EXACT, matched_pos=_make_pos(date(2026,5,1),"0002",Decimal("300"))),
    ]

    paths = build_all_project_pdfs(results, Path("nonexistent"), {})
    assert len(paths) == 3
    for p in paths:
        assert p.exists()
        assert p.stat().st_size > 0
        p.unlink()
