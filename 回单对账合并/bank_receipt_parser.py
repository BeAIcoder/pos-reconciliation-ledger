"""银行回单PDF解析器：提取POS清算回单的结构化字段。"""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pdfplumber

from config import (
    RECEIPT_HEADER_PATTERN,
    DATE_PATTERN,
    GROSS_AMOUNT_PATTERN,
    FEE_AMOUNT_PATTERN,
    NET_AMOUNT_PATTERN,
    TXN_COUNT_PATTERN,
    PURPOSE_PROJECT_PATTERN,
    PROJECT_BY_POS_CODE,
)


@dataclass
class ReceiptRecord:
    """单张POS清算回单的结构化记录。"""
    receipt_id: str             # 回单编号 No：XXXX
    bank: str                   # 银行标识（本机配置 BANK_ACCOUNTS 的账户标签）
    receipt_date: date          # 回单日期
    gross_amount: Decimal       # 交易金额
    fee_amount: Decimal         # 手续费
    net_amount: Decimal         # 交易净计金额（划账金额）
    txn_count: int              # 交易笔数
    project_code: str           # 项目代码（0002/0005/0006）
    project_name: str           # 项目名（金阶/园城/茶马）
    purpose: str                # 用途全文
    pdf_path: str               # 来源PDF文件名
    page_index: int             # 来源页码（0-based）
    y_top: float                # 回单上边界Y坐标（供裁切用）
    y_bottom: float             # 回单下边界Y坐标
    raw_text: str = ""          # 原始文本（调试用）


def _parse_decimal(raw: str) -> Decimal:
    """解析金额字符串 '17,223.33' → Decimal('17223.33')。"""
    cleaned = raw.replace(",", "").strip()
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return Decimal("0")


def _parse_date(raw: str) -> date | None:
    """解析 '2026年05月01日' → date(2026,5,1)。"""
    m = re.search(DATE_PATTERN, raw)
    if not m:
        return None
    return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def _find_receipt_boundaries(page) -> list[tuple[float, float]]:
    """在pdfplumber页面对象上定位每张回单的Y坐标范围。

    返回 [(y_top, y_bottom), ...]，按Y升序。
    每张回单的上边界 = "专用回单"关键词的top坐标。
    下边界 = 下一张回单的top，或页面底部。
    """
    words = page.extract_words()
    header_chars = RECEIPT_HEADER_PATTERN  # "中国建设银行单位客户专用回单"
    header_tops: list[float] = []

    for i, w in enumerate(words):
        text = w.get("text", "")
        if text == header_chars:
            header_tops.append(w["top"])
        elif header_chars.startswith(text):
            # Partial match - try combining with following words
            combined = text
            j = i + 1
            while j < len(words) and words[j].get("top", 0) - w.get("top", 0) < 5:
                combined += words[j].get("text", "")
                if combined == header_chars:
                    header_tops.append(w["top"])
                    break
                if len(combined) >= len(header_chars):
                    break
                j += 1

    if not header_tops:
        return []

    header_tops.sort()
    # 兼容"叠层错位"导出（建行待清算分册）：内容可能超出页面 mediabox，
    # 最后一张回单的下边界取页面高度与内容最大 bottom 的较大者，避免被截断
    content_bottom = max(
        [page.height] + [c.get("bottom", 0) for c in getattr(page, "chars", [])]
    )
    boundaries = []
    for i, top in enumerate(header_tops):
        bottom = header_tops[i + 1] if i + 1 < len(header_tops) else content_bottom
        if bottom <= top:
            continue
        boundaries.append((top, bottom))
    return boundaries


def _extract_receipt_text(page, y_top: float, y_bottom: float) -> str:
    """从页面的指定Y坐标范围内提取文本。

    兼容"叠层错位"导出（建行待清算分册回单）：内容坐标可能超出页面 mediabox
    （y_top < 0 或 y_bottom > page.height），within_bbox 会抛 ValueError；
    此时改为按字符 top 坐标过滤后重建文本（见 2026-12-19 收尾轮）。
    """
    if 0 <= y_top < y_bottom <= page.height:
        cropped = page.within_bbox((0, y_top, page.width, y_bottom))
        return cropped.extract_text() or ""
    filtered = page.filter(
        lambda obj: obj.get("object_type") == "char" and y_top <= obj.get("top", 0) < y_bottom
    )
    return filtered.extract_text() or ""


def _extract_purpose(text: str) -> str:
    """提取用途全文。

    PDF布局导致'用 途'标签与'收单清算款'内容不在同一文本行。
    '收单清算款'行包含实际用途内容，可能跨行（如'XX商业管理'+'有限公司'）。
    """
    m_proj = re.search(PURPOSE_PROJECT_PATTERN, text)
    if not m_proj:
        return ""
    start = m_proj.start()
    # 从"收单清算款"开始，提取到"有限公司"或行尾
    rest = text[start:]
    # 用途内容以"收单清算款"开头，可能跨行到"有限公司"
    m_end = re.search(r"有限公司", rest)
    if m_end:
        purpose = rest[:m_end.end()]
    else:
        # 退而求其次，取到第一个换行
        purpose = rest.split("\n")[0]
    return purpose.strip()


def parse_pdf(
    pdf_path: Path,
    bank_name: str = "",
    *,
    rel_path: str | None = None,
) -> list[ReceiptRecord]:
    """解析银行回单PDF，返回所有POS清算回单列表。

    只返回"用途"含"收单清算款"的POS清算回单，其他回单跳过。
    bank_name 为本机配置的账户标签（config.BANK_ACCOUNTS 的键）。
    rel_path 为写进 ReceiptRecord.pdf_path 的来源标识（缺省用文件名）；
    批量解析时传相对 WORKSPACE_ROOT 的路径，供裁切/报告定位子目录中的回单 PDF。
    """
    records: list[ReceiptRecord] = []
    source_pdf = rel_path if rel_path else pdf_path.name

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            boundaries = _find_receipt_boundaries(page)
            if not boundaries:
                continue

            for y_top, y_bottom in boundaries:
                text = _extract_receipt_text(page, y_top, y_bottom)
                if not text:
                    continue

                if "收单清算款" not in text:
                    continue

                receipt_date = _parse_date(text)
                if receipt_date is None:
                    continue

                m_no = re.search(r"No[：:](\S+)", text)
                receipt_id = m_no.group(1) if m_no else f"p{page_idx}_{int(y_top)}"

                m_gross = re.search(GROSS_AMOUNT_PATTERN, text)
                m_fee = re.search(FEE_AMOUNT_PATTERN, text)
                m_net = re.search(NET_AMOUNT_PATTERN, text)
                m_count = re.search(TXN_COUNT_PATTERN, text)
                m_proj = re.search(PURPOSE_PROJECT_PATTERN, text)

                if not m_net:
                    continue

                project_code = m_proj.group(1) if m_proj else ""
                project_name = PROJECT_BY_POS_CODE.get(project_code, "未知")

                purpose = _extract_purpose(text)

                records.append(ReceiptRecord(
                    receipt_id=receipt_id,
                    bank=bank_name,
                    receipt_date=receipt_date,
                    gross_amount=_parse_decimal(m_gross.group(1)) if m_gross else Decimal("0"),
                    fee_amount=_parse_decimal(m_fee.group(1)) if m_fee else Decimal("0"),
                    net_amount=_parse_decimal(m_net.group(1)),
                    txn_count=int(m_count.group(1)) if m_count else 0,
                    project_code=project_code,
                    project_name=project_name,
                    purpose=purpose,
                    pdf_path=source_pdf,
                    page_index=page_idx,
                    y_top=y_top,
                    y_bottom=y_bottom,
                    raw_text=text,
                ))

    return records


def _dedupe_receipts(records: list[ReceiptRecord]) -> list[ReceiptRecord]:
    """跨 PDF 去重：同一 receipt_id（回单编号）只保留首次出现的一条。"""
    seen: set[str] = set()
    result: list[ReceiptRecord] = []
    for r in records:
        if r.receipt_id in seen:
            continue
        seen.add(r.receipt_id)
        result.append(r)
    return result


def parse_all_pdfs(pdf_dir: Path, bank_name: str = "") -> list[ReceiptRecord]:
    """解析指定账户的所有回单PDF文件。

    账户配置了显式 pdf_files 清单时照旧用清单；清单留空/缺省时按约定目录自动发现
    （见 receipt_discovery.resolve_account_pdf_files）。
    ReceiptRecord.pdf_path 记为相对 pdf_dir 的路径，裁切/报告按此定位回单 PDF。
    单个异常 PDF 解析失败时打印提示并跳过，不中断整批解析。
    """
    from config import BANK_ACCOUNTS
    from receipt_discovery import resolve_account_pdf_files

    acct = BANK_ACCOUNTS.get(bank_name, {})
    all_records: list[ReceiptRecord] = []
    for pdf_path in resolve_account_pdf_files(pdf_dir, bank_name, acct):
        if not pdf_path.exists():
            continue
        try:
            rel_path = pdf_path.relative_to(pdf_dir).as_posix()
        except ValueError:
            rel_path = str(pdf_path)
        try:
            all_records.extend(parse_pdf(pdf_path, bank_name, rel_path=rel_path))
        except Exception as exc:
            print(f"  解析失败(跳过) {pdf_path.name}: {exc}")
    return _dedupe_receipts(all_records)


def parse_all_banks(pdf_dir: Path) -> list[ReceiptRecord]:
    """解析所有已配置账户的回单PDF文件，返回合并（按 receipt_id 去重）的回单记录列表。

    遍历 config.BANK_ACCOUNTS 中的每个账户，调用 parse_pdf 提取 POS 清算回单。
    本机敏感配置（MERCHANT_ID / BANK_ACCOUNTS）缺失时抛出明确错误。
    """
    from config import BANK_ACCOUNTS, ensure_secrets_configured
    ensure_secrets_configured()
    all_records: list[ReceiptRecord] = []
    for bank_name in BANK_ACCOUNTS:
        all_records.extend(parse_all_pdfs(pdf_dir, bank_name))
    return _dedupe_receipts(all_records)
