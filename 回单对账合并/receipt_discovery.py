"""回单 PDF 自动发现：按约定目录与文件名规则扫描，内容校验兜底。

启用条件：账户配置的 pdf_files 留空/缺省（显式清单存在时照旧用清单，作为覆盖）。
约定目录：config.RECEIPT_AUTO_SEARCH_DIRS（数据根目录本级 → 回单归档目录递归 → 年度数据目录递归）。
约定文件名：云南<账号尾号>建行<期间>回单....pdf（config.RECEIPT_FILE_NAME_PATTERN）。
  期间由 config.RECEIPT_FILE_DATE_PATTERN / RECEIPT_FILE_MONTH_PATTERN 识别，
  用于按目标年份（取自 YEAR_DIR 目录名，如 2026年）过滤与按时间排序。
  注意："云南建行待清算002/005/006回单（截至8.24）.pdf" 等按终端分册的待清算
  分册是双曝叠层损坏导出（文本互叠、坐标超页），按设计不纳入自动发现，
  需使用正常导出的 云南<尾号>建行<期间>回单.pdf（见 2026-12-19 收尾轮进展记录）。
内容兜底：文件正文须含账户的 receipt_header（及 pos_purpose_keyword），
  避免误纳非回单 PDF（见 validate_receipt_pdf）。
跨目录重复副本按文件内容哈希去重（回单归档目录与月份工作目录常各存一份）。
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Sequence

import pdfplumber

from config import (
    BANK_ACCOUNTS,
    RECEIPT_AUTO_SEARCH_DIRS,
    RECEIPT_FILE_DATE_PATTERN,
    RECEIPT_FILE_MONTH_PATTERN,
    RECEIPT_FILE_NAME_PATTERN,
    YEAR_DIR,
)

_FILENAME_RE = re.compile(RECEIPT_FILE_NAME_PATTERN)
_AUTO = object()


def receipt_tail_from_filename(filename: str) -> str | None:
    """约定文件名 → 账号尾号；不符合约定命名返回 None。"""
    m = _FILENAME_RE.match(filename)
    return m.group("tail") if m else None


def parse_receipt_file_period(filename: str) -> tuple[int | None, int | None]:
    """从回单文件名识别 (年, 月)；年缺失时年为 None，无法识别时 (None, None)。

    云南<尾号>建行2026.10回单.pdf → (2026, 10)
    云南<尾号>建行2026.1-3回单.pdf → (2026, 1)
    云南<尾号>建行2026.5.1-6.15回单.pdf → (2026, 5)
    云南<尾号>建行6.15-6.30回单(1).pdf → (None, 6)（区间起始月）
    """
    m = re.search(RECEIPT_FILE_DATE_PATTERN, filename)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.search(RECEIPT_FILE_MONTH_PATTERN, filename)
    if m:
        return None, int(m.group(1))
    return None, None


def target_year_from_year_dir(year_dir: Path | str | None = None) -> int | None:
    """从 YEAR_DIR 目录名提取目标年份（如 2026年 → 2026）；提取不到返回 None。"""
    name = Path(year_dir if year_dir is not None else YEAR_DIR).name
    m = re.search(r"(20\d{2})", name)
    return int(m.group(1)) if m else None


def validate_receipt_pdf(pdf_path: Path, receipt_header: str, purpose_keyword: str = "") -> bool:
    """内容兜底校验：PDF 文本须含回单页眉；配置了用途关键词时还须含该关键词。"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            has_header = not receipt_header
            has_keyword = not purpose_keyword
            for page in pdf.pages:
                text = page.extract_text() or ""
                if receipt_header and receipt_header in text:
                    has_header = True
                if purpose_keyword and purpose_keyword in text:
                    has_keyword = True
                if has_header and has_keyword:
                    return True
            return has_header and has_keyword
    except Exception:
        return False


def _iter_candidate_pdfs(search_dirs: Sequence) -> list[Path]:
    """按约定目录列出候选 PDF（每项为 (目录, 是否递归) 或目录路径）。"""
    candidates: list[Path] = []
    seen: set[Path] = set()
    for item in search_dirs:
        if isinstance(item, (tuple, list)):
            base, recursive = Path(item[0]), bool(item[1])
        else:
            base, recursive = Path(item), False
        if not base.is_dir():
            continue
        iterator = base.rglob("*.pdf") if recursive else base.glob("*.pdf")
        for path in sorted(iterator):
            if path.is_file() and path not in seen:
                seen.add(path)
                candidates.append(path)
    return candidates


def discover_receipt_pdfs(
    bank_name: str,
    acct: dict | None = None,
    *,
    search_dirs: Sequence | None = None,
    target_year: int | None | object = _AUTO,
) -> list[Path]:
    """自动发现某账户的回单 PDF（pdf_files 留空/缺省时使用）。

    Args:
        bank_name: 账户标签（报告展示用）
        acct: 账户配置项（含 account_tail / receipt_header / pos_purpose_keyword）
        search_dirs: 覆盖约定目录（默认 config.RECEIPT_AUTO_SEARCH_DIRS）
        target_year: 目标年份（默认从 YEAR_DIR 目录名识别；显式 None 表示不按年份过滤）

    Returns:
        通过文件名规则、年份过滤、内容哈希去重与内容校验的 PDF 路径列表（按期间排序）
    """
    if acct is None:
        acct = BANK_ACCOUNTS.get(bank_name, {})
    tail = str(acct.get("account_tail") or "")
    if not tail:
        print(f"  [自动发现] 账户「{bank_name}」无法确定账号尾号（account_tail），跳过自动发现")
        return []
    if target_year is _AUTO:
        target_year = target_year_from_year_dir()
    receipt_header = acct.get("receipt_header", "")
    purpose_keyword = acct.get("pos_purpose_keyword", "")
    roots = RECEIPT_AUTO_SEARCH_DIRS if search_dirs is None else search_dirs

    selected: list[Path] = []
    seen_hashes: set[str] = set()
    for path in _iter_candidate_pdfs(roots):
        if receipt_tail_from_filename(path.name) != tail:
            continue
        year, _month = parse_receipt_file_period(path.name)
        if year is not None and target_year is not None and year != target_year:
            continue
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest in seen_hashes:
            continue
        seen_hashes.add(digest)
        selected.append(path)

    def _sort_key(p: Path):
        year, month = parse_receipt_file_period(p.name)
        effective_year = year if year is not None else (
            target_year if isinstance(target_year, int) else 0
        )
        return effective_year, month or 0, p.name

    selected.sort(key=_sort_key)

    valid: list[Path] = []
    for path in selected:
        if not validate_receipt_pdf(path, receipt_header, purpose_keyword):
            print(f"  [自动发现] 跳过(内容校验未通过，非回单/无清算回单): {path.name}")
            continue
        valid.append(path)
    return valid


def resolve_account_pdf_files(pdf_dir: Path, bank_name: str, acct: dict | None = None) -> list[Path]:
    """返回某账户的回单 PDF 路径列表：显式清单优先，留空/缺省则自动发现。"""
    if acct is None:
        acct = BANK_ACCOUNTS.get(bank_name, {})
    pdf_files = acct.get("pdf_files") or []
    if pdf_files:
        return [pdf_dir / f for f in pdf_files]
    return discover_receipt_pdfs(bank_name, acct)
