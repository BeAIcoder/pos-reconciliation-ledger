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
from receipt_discovery import resolve_account_pdf_files  # noqa: E402

# 样本数据路径（数据根目录来自本机配置，换机不用改测试）
# 回单 PDF 相对 WORKSPACE_ROOT 定位（账户显式清单或自动发现结果）
BANK_PDF_DIR = WORKSPACE_ROOT
POS_05_DIR = YEAR_DIR / "05" / "POS"
POS_06_DIR = YEAR_DIR / "06"

_PDF_PATH_CACHE: dict[str | None, list[tuple[str, Path]]] = {}


def configured_pdf_paths(bank: str | None = None) -> list[tuple[str, Path]]:
    """[(账户标签, 回单PDF路径)]：显式清单优先，清单留空则自动发现（会话内缓存）。"""
    if bank not in _PDF_PATH_CACHE:
        names = [bank] if bank is not None else list(BANK_ACCOUNTS)
        paths: list[tuple[str, Path]] = []
        for name in names:
            acct = BANK_ACCOUNTS.get(name, {})
            paths.extend(
                (name, p)
                for p in resolve_account_pdf_files(WORKSPACE_ROOT, name, acct)
                if p.exists()
            )
        _PDF_PATH_CACHE[bank] = paths
    return _PDF_PATH_CACHE[bank]


def account_names() -> list[str]:
    """本机配置的银行账户标签列表（顺序同 config.BANK_ACCOUNTS）。"""
    return list(BANK_ACCOUNTS)


def find_configured_pdf(*keywords: str, bank: str | None = None) -> Path | None:
    """按文件名关键词在账户回单 PDF 中找样本（显式清单或自动发现结果）。"""
    for _name, path in configured_pdf_paths(bank):
        if all(k in path.name for k in keywords):
            return path
    return None
