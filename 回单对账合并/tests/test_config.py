"""config模块测试。"""
import pytest

import config as cfg
from config import (
    PROJECT_BY_POS_CODE,
    MERCHANT_ID,
    BANK_ACCOUNTS,
    DEFAULT_ACCOUNT_SETTINGS,
    OUTPUT_DIR,
    _normalize_bank_accounts,
)


def test_project_mapping():
    assert PROJECT_BY_POS_CODE["0002"] == "金阶"
    assert PROJECT_BY_POS_CODE["0005"] == "园城"
    assert PROJECT_BY_POS_CODE["0006"] == "茶马"
    assert len(PROJECT_BY_POS_CODE) == 3


def test_merchant_id():
    if not MERCHANT_ID:
        pytest.skip("本机未配置 MERCHANT_ID（见 本机配置.py 头部注释）")
    assert MERCHANT_ID.isdigit()
    assert len(MERCHANT_ID) == 15


def test_bank_accounts():
    if not BANK_ACCOUNTS:
        pytest.skip("本机未配置 BANK_ACCOUNTS（见 本机配置.py 头部注释）")
    assert len(BANK_ACCOUNTS) >= 1
    for name, acct in BANK_ACCOUNTS.items():
        assert name
        assert isinstance(acct["pdf_files"], list)
        assert acct["receipt_header"] == DEFAULT_ACCOUNT_SETTINGS["receipt_header"]
        assert acct["pos_purpose_keyword"] == DEFAULT_ACCOUNT_SETTINGS["pos_purpose_keyword"]


def test_normalize_bank_accounts_with_synthetic_data():
    """合成数据：默认属性补全、显式覆盖、非法项忽略。"""
    merged = _normalize_bank_accounts({
        "测试账户": {"pdf_files": ["a.pdf", "b.pdf"]},
        "覆盖账户": {
            "receipt_header": "另一银行回单",
            "pos_purpose_keyword": "其他清算款",
            "pdf_files": None,
        },
        "": {"pdf_files": []},
        "坏项": "not-a-dict",
    })
    assert set(merged) == {"测试账户", "覆盖账户"}
    assert merged["测试账户"]["receipt_header"] == DEFAULT_ACCOUNT_SETTINGS["receipt_header"]
    assert merged["测试账户"]["pos_purpose_keyword"] == DEFAULT_ACCOUNT_SETTINGS["pos_purpose_keyword"]
    assert merged["测试账户"]["pdf_files"] == ["a.pdf", "b.pdf"]
    assert merged["覆盖账户"]["receipt_header"] == "另一银行回单"
    assert merged["覆盖账户"]["pos_purpose_keyword"] == "其他清算款"
    assert merged["覆盖账户"]["pdf_files"] == []
    assert _normalize_bank_accounts(None) == {}


def test_normalize_bank_accounts_derives_account_tail():
    merged = _normalize_bank_accounts({
        "建行0000": {"pdf_files": []},
        "无数字账户": {},
        "显式尾号": {"account_tail": "9999"},
    })
    assert merged["建行0000"]["account_tail"] == "0000"
    assert merged["无数字账户"]["account_tail"] == ""
    assert merged["显式尾号"]["account_tail"] == "9999"


def test_ensure_secrets_configured_raises_when_missing(monkeypatch):
    monkeypatch.setattr(cfg, "SECRETS_CONFIGURED", False)
    with pytest.raises(RuntimeError, match="本机配置.local.py"):
        cfg.ensure_secrets_configured()


def test_output_dirs_exist():
    assert OUTPUT_DIR.exists()
