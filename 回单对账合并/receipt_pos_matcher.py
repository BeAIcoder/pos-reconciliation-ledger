"""回单↔POS交易匹配器：多键组合匹配，输出对账报告。"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
from enum import Enum
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from bank_receipt_parser import ReceiptRecord
from pos_data_loader import PosSubtotal
from config import DATE_TOLERANCE_DAYS, AMOUNT_TOLERANCE, PROJECT_BY_POS_CODE


class MatchStatus(Enum):
    EXACT = "精确匹配"
    EXACT_AFTER_DISAMBIG = "消歧后匹配"
    FUZZY = "模糊匹配"
    AMBIGUOUS = "歧义(多候选)"
    NOT_FOUND = "未匹配"


@dataclass
class MatchResult:
    """单条回单的匹配结果。"""
    receipt: ReceiptRecord
    status: MatchStatus
    matched_pos: PosSubtotal | None = None
    candidates: list[PosSubtotal] = field(default_factory=list)
    days_delta: int = 0
    reason: str = ""


def build_pos_index(pos_subtotals: list[PosSubtotal]) -> dict[tuple[str, date, Decimal], list[PosSubtotal]]:
    """构建POS数据索引：(project_code, statement_date, settle_amount) → [PosSubtotal]。"""
    index: dict[tuple[str, date, Decimal], list[PosSubtotal]] = defaultdict(list)
    for s in pos_subtotals:
        key = (s.project_code, s.statement_date, s.settle_amount)
        index[key].append(s)
    return dict(index)


def _amounts_equal(a: Decimal, b: Decimal) -> bool:
    """金额比较，容差AMOUNT_TOLERANCE。"""
    return abs(a - b) <= AMOUNT_TOLERANCE


def _find_fuzzy_candidates(
    receipt: ReceiptRecord,
    pos_subtotals: list[PosSubtotal],
) -> list[tuple[PosSubtotal, int]]:
    """模糊查找：同项目、金额匹配、日期在±DATE_TOLERANCE_DAYS内。"""
    candidates: list[tuple[PosSubtotal, int]] = []
    for s in pos_subtotals:
        if s.project_code != receipt.project_code:
            continue
        if not _amounts_equal(s.settle_amount, receipt.net_amount):
            continue
        delta = abs((s.statement_date - receipt.receipt_date).days)
        if delta <= DATE_TOLERANCE_DAYS:
            candidates.append((s, delta))
    return candidates


def match_receipts_to_pos(
    receipts: list[ReceiptRecord],
    pos_subtotals: list[PosSubtotal],
) -> list[MatchResult]:
    """将回单列表与POS小计列表做匹配。

    匹配策略：
    1. 精确匹配：(project_code, receipt_date, net_amount) → settle_amount
    2. 消歧：同日同项目同额多笔 → 用txn_count消歧
    3. 模糊匹配：日期±2天容差
    4. 仍无匹配 → NOT_FOUND
    """
    exact_index: dict[tuple[str, date, Decimal], list[PosSubtotal]] = defaultdict(list)
    for s in pos_subtotals:
        key = (s.project_code, s.statement_date, s.settle_amount)
        exact_index[key].append(s)

    results: list[MatchResult] = []

    for receipt in receipts:
        exact_key = (receipt.project_code, receipt.receipt_date, receipt.net_amount)
        candidates = exact_index.get(exact_key, [])

        if len(candidates) == 1:
            results.append(MatchResult(
                receipt=receipt,
                status=MatchStatus.EXACT,
                matched_pos=candidates[0],
                reason="日期+项目+金额精确匹配",
            ))
            continue

        if len(candidates) > 1:
            disambiguated = [c for c in candidates if c.txn_count == receipt.txn_count]
            if len(disambiguated) == 1:
                results.append(MatchResult(
                    receipt=receipt,
                    status=MatchStatus.EXACT_AFTER_DISAMBIG,
                    matched_pos=disambiguated[0],
                    candidates=candidates,
                    reason="精确匹配后用交易笔数消歧",
                ))
                continue
            else:
                results.append(MatchResult(
                    receipt=receipt,
                    status=MatchStatus.AMBIGUOUS,
                    candidates=candidates,
                    reason=f"同日同项目同额{len(candidates)}笔，笔数消歧后仍有{len(disambiguated)}笔",
                ))
                continue

        fuzzy = _find_fuzzy_candidates(receipt, pos_subtotals)
        if len(fuzzy) == 1:
            pos, delta = fuzzy[0]
            results.append(MatchResult(
                receipt=receipt,
                status=MatchStatus.FUZZY,
                matched_pos=pos,
                days_delta=delta,
                reason=f"模糊匹配，日期偏差{delta}天",
            ))
            continue

        if len(fuzzy) > 1:
            results.append(MatchResult(
                receipt=receipt,
                status=MatchStatus.AMBIGUOUS,
                candidates=[f[0] for f in fuzzy],
                reason=f"模糊匹配有{len(fuzzy)}个候选",
            ))
            continue

        results.append(MatchResult(
            receipt=receipt,
            status=MatchStatus.NOT_FOUND,
            reason="未找到匹配的POS交易",
        ))

    return results


def compute_match_rate(results: list[MatchResult]) -> float:
    """计算匹配率：(EXACT + EXACT_AFTER_DISAMBIG + FUZZY) / 总数。"""
    if not results:
        return 0.0
    matched = sum(
        1 for r in results
        if r.status in (MatchStatus.EXACT, MatchStatus.EXACT_AFTER_DISAMBIG, MatchStatus.FUZZY)
    )
    return matched / len(results)


def write_match_report(
    results: list[MatchResult],
    pos_subtotals: list[PosSubtotal],
    output_path: Path,
) -> Path:
    """生成对账报告xlsx。"""
    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "匹配汇总"

    total = len(results)
    exact = sum(1 for r in results if r.status == MatchStatus.EXACT)
    disambig = sum(1 for r in results if r.status == MatchStatus.EXACT_AFTER_DISAMBIG)
    fuzzy = sum(1 for r in results if r.status == MatchStatus.FUZZY)
    ambiguous = sum(1 for r in results if r.status == MatchStatus.AMBIGUOUS)
    not_found = sum(1 for r in results if r.status == MatchStatus.NOT_FOUND)
    matched = exact + disambig + fuzzy
    rate = matched / total if total > 0 else 0

    header_fill = PatternFill("solid", fgColor="D9EAD3")
    header_font = Font(bold=True)
    pass_fill = PatternFill("solid", fgColor="D9EAD3")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    miss_fill = PatternFill("solid", fgColor="F4CCCC")

    ws_summary.cell(row=1, column=1, value="匹配汇总").font = Font(bold=True, size=14)
    rows = [
        ("总回单数", total, ""),
        ("精确匹配", exact, ""),
        ("消歧后匹配", disambig, ""),
        ("模糊匹配", fuzzy, ""),
        ("歧义", ambiguous, ""),
        ("未匹配", not_found, ""),
        ("匹配率", f"{rate:.1%}", "≥95%为通过"),
    ]
    for i, (label, value, note) in enumerate(rows, start=2):
        ws_summary.cell(row=i, column=1, value=label).font = header_font
        ws_summary.cell(row=i, column=2, value=value)
        ws_summary.cell(row=i, column=3, value=note)

    ws_detail = wb.create_sheet("匹配明细")
    headers = ["状态", "回单日期", "银行", "项目代码", "项目名", "回单净额", "回单笔数",
               "POS日期", "POS净额", "POS笔数", "日期偏差", "原因", "来源PDF", "页码"]
    for col, h in enumerate(headers, 1):
        c = ws_detail.cell(row=1, column=col, value=h)
        c.fill = header_fill
        c.font = header_font

    for i, r in enumerate(results, 2):
        pos = r.matched_pos
        row_data = [
            r.status.value,
            str(r.receipt.receipt_date),
            r.receipt.bank,
            r.receipt.project_code,
            r.receipt.project_name,
            float(r.receipt.net_amount),
            r.receipt.txn_count,
            str(pos.statement_date) if pos else "",
            float(pos.settle_amount) if pos else "",
            pos.txn_count if pos else "",
            r.days_delta if r.days_delta else "",
            r.reason,
            r.receipt.pdf_path,
            r.receipt.page_index + 1,
        ]
        for col, val in enumerate(row_data, 1):
            ws_detail.cell(row=i, column=col, value=val)

        fill = pass_fill
        if r.status == MatchStatus.AMBIGUOUS:
            fill = warn_fill
        elif r.status == MatchStatus.NOT_FOUND:
            fill = miss_fill
        for col in range(1, len(headers) + 1):
            ws_detail.cell(row=i, column=col).fill = fill

    ws_missed = wb.create_sheet("未匹配回单")
    missed_headers = ["回单日期", "项目代码", "项目名", "回单净额", "回单笔数", "来源PDF", "页码", "原因"]
    for col, h in enumerate(missed_headers, 1):
        c = ws_missed.cell(row=1, column=col, value=h)
        c.fill = header_fill
        c.font = header_font

    row_idx = 2
    for r in results:
        if r.status not in (MatchStatus.NOT_FOUND, MatchStatus.AMBIGUOUS):
            continue
        vals = [
            str(r.receipt.receipt_date),
            r.receipt.project_code,
            r.receipt.project_name,
            float(r.receipt.net_amount),
            r.receipt.txn_count,
            r.receipt.pdf_path,
            r.receipt.page_index + 1,
            r.reason,
        ]
        for col, val in enumerate(vals, 1):
            ws_missed.cell(row=row_idx, column=col, value=val)
        row_idx += 1

    ws_detail.freeze_panes = "A2"
    ws_missed.freeze_panes = "A2"
    wb.save(output_path)
    return output_path
