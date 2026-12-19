"""pytest公共fixtures。"""
from __future__ import annotations

import sys
from pathlib import Path

# 将项目根目录与tests目录加入sys.path
TESTS_DIR = Path(__file__).parent
PROJECT_ROOT = TESTS_DIR.parent
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(TESTS_DIR))

from config import BANK_ACCOUNTS, WORKSPACE_ROOT, YEAR_DIR  # noqa: E402

# 样本数据路径（数据根目录来自本机配置，换机不用改测试）
# 回单 PDF 相对 WORKSPACE_ROOT 定位（config.BANK_ACCOUNTS 的 pdf_files 为相对路径）
BANK_PDF_DIR = WORKSPACE_ROOT
POS_05_DIR = YEAR_DIR / "05" / "POS"
POS_06_DIR = YEAR_DIR / "06"


def account_names() -> list[str]:
    """本机配置的银行账户标签列表（顺序同 config.BANK_ACCOUNTS）。"""
    return list(BANK_ACCOUNTS)


def find_configured_pdf(*keywords: str, bank: str | None = None) -> Path | None:
    """在 config.BANK_ACCOUNTS 的 pdf_files 清单中按文件名关键词找样本 PDF。"""
    for name, acct in BANK_ACCOUNTS.items():
        if bank is not None and name != bank:
            continue
        for rel in acct.get("pdf_files", []):
            if all(k in rel for k in keywords):
                path = BANK_PDF_DIR / rel
                if path.exists():
                    return path
    return None
