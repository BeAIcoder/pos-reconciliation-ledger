"""config模块测试。"""
from config import (
    PROJECT_BY_POS_CODE,
    MERCHANT_ID,
    BANK_ACCOUNTS,
    PROJECT_ROOT,
    OUTPUT_DIR,
)


def test_project_mapping():
    assert PROJECT_BY_POS_CODE["0002"] == "金阶"
    assert PROJECT_BY_POS_CODE["0005"] == "园城"
    assert PROJECT_BY_POS_CODE["0006"] == "茶马"
    assert len(PROJECT_BY_POS_CODE) == 3


def test_merchant_id():
    assert MERCHANT_ID == "105731065130066"
    assert len(MERCHANT_ID) == 15


def test_bank_accounts():
    assert "建行0354" in BANK_ACCOUNTS
    acct = BANK_ACCOUNTS["建行0354"]
    assert len(acct["pdf_files"]) == 4
    assert acct["receipt_header"] == "中国建设银行单位客户专用回单"
    assert acct["pos_purpose_keyword"] == "收单清算款"


def test_output_dirs_exist():
    assert OUTPUT_DIR.exists()
