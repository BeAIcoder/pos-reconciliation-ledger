"""回单 PDF 自动发现测试。"""
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

import receipt_discovery
from bank_receipt_parser import ReceiptRecord, _dedupe_receipts
from config import DEFAULT_ACCOUNT_SETTINGS
from receipt_discovery import (
    discover_receipt_pdfs,
    parse_receipt_file_period,
    receipt_tail_from_filename,
    resolve_account_pdf_files,
    target_year_from_year_dir,
    validate_receipt_pdf,
)
from conftest import find_configured_pdf


def test_tail_from_filename_accepts_raw_exports():
    assert receipt_tail_from_filename("云南0000建行2026.10回单.pdf") == "0000"
    assert receipt_tail_from_filename("云南0000建行2026.1-3回单.pdf") == "0000"
    assert receipt_tail_from_filename("云南0000建行2026.5.1-6.15回单.pdf") == "0000"
    assert receipt_tail_from_filename("云南0000建行6.15-6.30回单(1).pdf") == "0000"
    assert receipt_tail_from_filename("云南0000建行2026.7回单.pdf") == "0000"


def test_tail_from_filename_rejects_non_standard_names():
    assert receipt_tail_from_filename("01-1_建行0000收入回单_2026.10.pdf") is None
    assert receipt_tail_from_filename("云南0000建行2026.4.23付五华园投回单.pdf") is None
    assert receipt_tail_from_filename("云南建行待清算002回单（截至8.24）.pdf") is None
    assert receipt_tail_from_filename("云南0000建行2026.10银行对账单.pdf") is None
    assert receipt_tail_from_filename("random.pdf") is None


def test_parse_receipt_file_period():
    assert parse_receipt_file_period("云南0000建行2026.10回单.pdf") == (2026, 10)
    assert parse_receipt_file_period("云南0000建行2026.1-3回单.pdf") == (2026, 1)
    assert parse_receipt_file_period("云南0000建行2026.5.1-6.15回单.pdf") == (2026, 5)
    assert parse_receipt_file_period("云南0000建行6.15-6.30回单(1).pdf") == (None, 6)
    assert parse_receipt_file_period("random.pdf") == (None, None)


def test_target_year_from_year_dir(tmp_path):
    assert target_year_from_year_dir("2026年") == 2026
    assert target_year_from_year_dir(Path("D:/data/2027年")) == 2027
    assert target_year_from_year_dir(tmp_path / "无年份目录") is None


def _touch(path: Path, payload: bytes):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(payload)


def test_discover_filters_tail_year_duplicates_and_sorts(tmp_path, monkeypatch):
    archive = tmp_path / "回单"
    year_dir = tmp_path / "2026年"
    _touch(tmp_path / "云南0000建行2026.9回单.pdf", b"root-9")            # 根目录本级（不递归）
    _touch(tmp_path / "sub" / "云南0000建行2026.8回单.pdf", b"sub-8")       # 非约定目录，不应命中
    _touch(archive / "云南0000建行2026.1-3回单.pdf", b"a")
    _touch(archive / "云南0000建行2026.10回单.pdf", b"b")
    _touch(archive / "2026.11" / "云南0000建行2026.11回单.pdf", b"c")
    _touch(archive / "云南0000建行2026.4.23付五华园投回单.pdf", b"pay")
    _touch(archive / "01-1_建行0000收入回单_2026.10.pdf", b"merged")
    _touch(archive / "2025" / "云南0000建行2025.12回单.pdf", b"old")
    _touch(archive / "云南1111建行2026.10回单.pdf", b"other-tail")
    _touch(year_dir / "07" / "云南0000建行2026.7回单.pdf", b"d")
    _touch(year_dir / "07" / "云南0000建行6.15-6.30回单(1).pdf", b"e")
    _touch(year_dir / "10" / "云南0000建行2026.10回单.pdf", b"b")          # 与 回单/ 副本同内容

    monkeypatch.setattr(receipt_discovery, "validate_receipt_pdf", lambda *a, **k: True)

    acct = {"account_tail": "0000", **DEFAULT_ACCOUNT_SETTINGS}
    found = discover_receipt_pdfs(
        "测试户",
        acct,
        search_dirs=[(tmp_path, False), (archive, True), (year_dir, True)],
        target_year=2026,
    )
    assert [p.name for p in found] == [
        "云南0000建行2026.1-3回单.pdf",
        "云南0000建行6.15-6.30回单(1).pdf",
        "云南0000建行2026.7回单.pdf",
        "云南0000建行2026.9回单.pdf",
        "云南0000建行2026.10回单.pdf",
        "云南0000建行2026.11回单.pdf",
    ]
    # 同内容重复副本：保留先扫描到的归档目录版本，月份目录副本不重复纳入
    assert found[4].parent == archive
    names = [p.name for p in found]
    assert not any("付五华园投" in n or "收入回单" in n or "2025" in n or "sub" in str(p) for n, p in zip(names, found))


def test_discover_without_year_filter_keeps_other_years(tmp_path, monkeypatch):
    archive = tmp_path / "回单"
    _touch(archive / "云南0000建行2025.12回单.pdf", b"old")
    _touch(archive / "云南0000建行2026.1回单.pdf", b"new")
    monkeypatch.setattr(receipt_discovery, "validate_receipt_pdf", lambda *a, **k: True)
    acct = {"account_tail": "0000", **DEFAULT_ACCOUNT_SETTINGS}
    found = discover_receipt_pdfs("测试户", acct, search_dirs=[(archive, True)], target_year=None)
    assert [p.name for p in found] == ["云南0000建行2025.12回单.pdf", "云南0000建行2026.1回单.pdf"]


def test_discover_applies_content_validation(tmp_path, monkeypatch, capsys):
    archive = tmp_path / "回单"
    _touch(archive / "云南0000建行2026.10回单.pdf", b"real")
    _touch(archive / "云南0000建行2026.11回单.pdf", b"fake")
    monkeypatch.setattr(
        receipt_discovery,
        "validate_receipt_pdf",
        lambda p, *a, **k: p.name.endswith("2026.10回单.pdf"),
    )
    acct = {"account_tail": "0000", **DEFAULT_ACCOUNT_SETTINGS}
    found = discover_receipt_pdfs("测试户", acct, search_dirs=[(archive, True)], target_year=2026)
    assert [p.name for p in found] == ["云南0000建行2026.10回单.pdf"]
    assert "内容校验未通过" in capsys.readouterr().out


def test_discover_without_tail_returns_empty(tmp_path, monkeypatch):
    called = {"n": 0}

    def _fake_validate(*args, **kwargs):
        called["n"] += 1
        return True

    monkeypatch.setattr(receipt_discovery, "validate_receipt_pdf", _fake_validate)
    found = discover_receipt_pdfs("无尾号户", {"pdf_files": []}, search_dirs=[(tmp_path, True)])
    assert found == []
    assert called["n"] == 0


def test_validate_receipt_pdf_with_real_sample():
    sample = find_configured_pdf("5.1-6.15")
    if sample is None or not sample.exists():
        pytest.skip("样本 PDF 不存在")
    assert validate_receipt_pdf(
        sample,
        DEFAULT_ACCOUNT_SETTINGS["receipt_header"],
        DEFAULT_ACCOUNT_SETTINGS["pos_purpose_keyword"],
    ) is True


def test_validate_receipt_pdf_checks_header_and_keyword(tmp_path):
    from reportlab.pdfgen import canvas

    pdf_path = tmp_path / "synthetic.pdf"
    c = canvas.Canvas(str(pdf_path))
    c.drawString(72, 720, "TEST RECEIPT HEADER")
    c.drawString(72, 700, "CLEARING AMOUNT")
    c.save()

    assert validate_receipt_pdf(pdf_path, "TEST RECEIPT HEADER", "CLEARING AMOUNT") is True
    assert validate_receipt_pdf(pdf_path, "TEST RECEIPT HEADER", "NO SUCH KEYWORD") is False
    assert validate_receipt_pdf(pdf_path, "OTHER HEADER", "CLEARING AMOUNT") is False


def test_validate_receipt_pdf_rejects_non_pdf(tmp_path):
    bogus = tmp_path / "not_a_pdf.pdf"
    bogus.write_bytes(b"not a pdf")
    assert validate_receipt_pdf(bogus, "TEST HEADER", "KEYWORD") is False


def test_resolve_account_pdf_files_prefers_explicit_list(tmp_path, monkeypatch):
    explicit = tmp_path / "explicit.pdf"
    explicit.write_bytes(b"x")
    called = {"n": 0}
    monkeypatch.setattr(
        receipt_discovery,
        "discover_receipt_pdfs",
        lambda *a, **k: (called.__setitem__("n", called["n"] + 1), [])[1],
    )
    resolved = resolve_account_pdf_files(tmp_path, "测试户", {"pdf_files": ["explicit.pdf"]})
    assert resolved == [explicit]
    assert called["n"] == 0


def test_resolve_account_pdf_files_auto_when_list_empty(tmp_path, monkeypatch):
    auto_pdf = tmp_path / "auto.pdf"
    monkeypatch.setattr(
        receipt_discovery,
        "discover_receipt_pdfs",
        lambda bank_name, acct=None, **k: [auto_pdf],
    )
    assert resolve_account_pdf_files(tmp_path, "测试户", {"pdf_files": []}) == [auto_pdf]
    assert resolve_account_pdf_files(tmp_path, "测试户", {}) == [auto_pdf]


def _make_receipt(rid):
    return ReceiptRecord(
        receipt_id=rid, bank="测试银行", receipt_date=date(2026, 5, 1),
        gross_amount=Decimal("1"), fee_amount=Decimal("0"), net_amount=Decimal("1"),
        txn_count=1, project_code="0002", project_name="金阶", purpose="",
        pdf_path="test.pdf", page_index=0, y_top=0, y_bottom=1, raw_text="",
    )


def test_dedupe_receipts_keeps_first_per_receipt_id():
    records = [_make_receipt("A"), _make_receipt("B"), _make_receipt("A")]
    deduped = _dedupe_receipts(records)
    assert [r.receipt_id for r in deduped] == ["A", "B"]
    assert deduped[0] is records[0]
