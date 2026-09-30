from __future__ import annotations

import argparse
import re
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


PROJECT_TO_POS = {
    "茶马": "0006",
    "园城": "0005",
    "金阶": "0002",
}

BOOK_TO_PROJECT = {
    "云南云泰茶马花街项目": "茶马",
    "云南云泰园城项目": "园城",
    "云南云泰金阶项目": "金阶",
}

PROJECT_KEYWORDS = {
    "茶马": ["茶马"],
    "园城": ["园城"],
    "金阶": ["金阶"],
}

NON_POS_KEYWORDS = (
    "保证金",
    "履约",
    "质保金",
    "押金",
    "网银",
    "对公",
    "汇款",
    "电汇",
    "现金",
    "微信",
    "支付宝",
    "二维码",
    "扫码",
    "转账支票",
    "退款",
)

POS_FEE_CODE_PREFIXES = ("660305", "660308")
POS_FEE_KEYWORDS = ("POS手续费", "刷卡手续费", "POS刷卡")

MONEY = Decimal("0.01")
HEADER_FILL = PatternFill("solid", fgColor="D9EAD3")
PASS_FILL = PatternFill("solid", fgColor="D9EAD3")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
MISS_FILL = PatternFill("solid", fgColor="F4CCCC")
HIGHLIGHT_FONT = Font(bold=True)


@dataclass
class PosRecord:
    row_no: int
    project: str
    pos_code: str
    statement_year: int
    statement_month: int
    transaction_date: date
    gross_amount: Decimal
    fee_amount: Decimal
    net_amount: Decimal
    transaction_type: str
    source_note: str
    note1: str
    note2: str
    order_no: str
    source_zip: str
    source_xlsx: str


@dataclass
class LedgerRecord:
    row_no: int
    account_code: str
    account_name: str
    book_name: str
    entry_date: date | None
    voucher_no: str
    summary: str
    debit_amount: Decimal
    credit_amount: Decimal
    counter_name: str
    counter_code: str = ""
    direction: str = ""


@dataclass
class ClaimRecord:
    row_no: int
    source: str
    business_type: str
    payer_name: str
    amount: Decimal
    claimed_amount: Decimal
    purpose: str
    transaction_time: date | None
    summary: str


@dataclass
class MissingVoucherFinding:
    amount: Decimal
    pos_record: PosRecord
    claim_record: ClaimRecord
    reason: str
    candidate_count: int = 1
    days_delta: int = 0
    amount_delta: Decimal = Decimal("0.00")
    matched_by: str = "金额+日期"
    suggested_action: str = "请财务补登借方凭证"


@dataclass
class ReviewFinding:
    amount: Decimal
    claim_record: ClaimRecord
    reason: str
    category: str = "认领无POS匹配"
    suggested_action: str = "请人工核对该认领归属"
    nearest_pos_row: int | None = None
    nearest_pos_date: date | None = None
    nearest_amount_delta: Decimal | None = None
    nearest_days_delta: int | None = None


@dataclass
class FeeDiffFinding:
    bucket_date: date | None
    pos_code: str
    pos_fee: Decimal
    ledger_fee: Decimal
    delta: Decimal
    pos_rows: list[int]
    ledger_rows: list[int]


@dataclass
class VoucherEntry:
    """凭证列表(BIP导出)中的一条分录行，已做前向填充"""
    row_no: int
    voucher_no: str           # 凭证号
    voucher_date: date | None # 凭证日期
    entry_summary: str        # 分录摘要
    voucher_summary: str      # 凭证摘要(凭证级)
    subject_code: str         # 科目编码(从"编码 名称"拆分)
    subject_name: str         # 科目名称
    debit_amount: Decimal
    credit_amount: Decimal
    status: str               # 凭证状态: 已审核/保存态
    aux_info: str             # 辅助核算原文
    bank_account: str         # 从辅助核算提取的银行账户编码
    counterparty_name: str    # 从辅助核算提取的客商名称
    cash_flow: str            # 现金流量项目


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="分析 POS 对账差异并生成标注文件")
    parser.add_argument("--root", type=Path, default=Path.cwd(), help="月份目录，默认当前目录")
    parser.add_argument("--project", type=str, default=None, help="指定项目，例如 茶马")
    parser.add_argument("--pos", type=Path, default=None, help="指定 POS 台账文件")
    parser.add_argument("--ledger", type=Path, default=None, help="指定辅助明细账文件")
    parser.add_argument("--claims", type=Path, default=None, help="指定认领记录文件")
    parser.add_argument("--vouchers", type=Path, default=None, help="指定凭证列表文件(BIP导出)")
    return parser.parse_args()


def text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def money(value: object) -> Decimal:
    if value in (None, ""):
        return Decimal("0.00")
    if isinstance(value, Decimal):
        return value.quantize(MONEY, rounding=ROUND_HALF_UP)
    raw = str(value).replace(",", "").strip()
    if raw in {"", "-", "--"}:
        return Decimal("0.00")
    try:
        return Decimal(raw).quantize(MONEY, rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return Decimal("0.00")


def date_value(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = text(value)
    if not raw:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    return None


def header_map(row: list[object]) -> dict[str, int]:
    return {text(value): index for index, value in enumerate(row) if text(value)}


def pick_workbook(root: Path, patterns: list[str], excluded_words: list[str]) -> Path:
    candidates: list[Path] = []
    for pattern in patterns:
        candidates.extend(root.glob(pattern))
        if not pattern.startswith("*"):
            candidates.extend(root.glob(f"*{pattern}"))
    seen: set[Path] = set()
    filtered: list[Path] = []
    for path in candidates:
        if path in seen:
            continue
        seen.add(path)
        if not path.is_file():
            continue
        # 跳过 Excel 打开时生成的锁文件（~$开头）
        if path.name.startswith("~$"):
            continue
        if any(word in path.name for word in excluded_words):
            continue
        filtered.append(path)
    if not filtered:
        joined = ", ".join(patterns)
        raise FileNotFoundError(f"未找到匹配文件: {joined}")
    return max(filtered, key=lambda item: item.stat().st_mtime)


def find_sheet_by_header(workbook, required_headers: set[str], scan_rows: int = 50):
    for sheet in workbook.worksheets:
        max_scan = min(sheet.max_row, scan_rows) if sheet.max_row else scan_rows
        for row_no in range(1, max_scan + 1):
            values = [sheet.cell(row_no, col).value for col in range(1, sheet.max_column + 1)]
            mapping = header_map(values)
            if required_headers.issubset(mapping):
                return sheet, row_no, mapping
    raise ValueError(f"未找到包含表头 {sorted(required_headers)} 的工作表")


def load_pos_records(path: Path) -> list[PosRecord]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook["原始明细"] if "原始明细" in workbook.sheetnames else workbook[workbook.sheetnames[0]]
    values = [sheet.cell(1, col).value for col in range(1, sheet.max_column + 1)]
    headers = header_map(values)
    required = {"项目", "POS编号", "统计年份", "统计月份", "交易日期", "交易金额", "手续费", "到账金额"}
    if not required.issubset(headers):
        raise ValueError(f"POS 台账表头不符合预期: {path.name}")

    records: list[PosRecord] = []
    for row_no in range(2, sheet.max_row + 1):
        project = text(sheet.cell(row_no, headers["项目"] + 1).value)
        if not project:
            continue
        txn_date = date_value(sheet.cell(row_no, headers["交易日期"] + 1).value)
        if txn_date is None:
            continue
        records.append(
            PosRecord(
                row_no=row_no,
                project=project,
                pos_code=text(sheet.cell(row_no, headers["POS编号"] + 1).value),
                statement_year=int(sheet.cell(row_no, headers["统计年份"] + 1).value),
                statement_month=int(sheet.cell(row_no, headers["统计月份"] + 1).value),
                transaction_date=txn_date,
                gross_amount=money(sheet.cell(row_no, headers["交易金额"] + 1).value),
                fee_amount=money(sheet.cell(row_no, headers["手续费"] + 1).value),
                net_amount=money(sheet.cell(row_no, headers["到账金额"] + 1).value),
                transaction_type=text(sheet.cell(row_no, headers["交易类型"] + 1).value),
                source_note=text(sheet.cell(row_no, headers.get("来源备注", 10) + 1).value),
                note1=text(sheet.cell(row_no, headers.get("备注1", 11) + 1).value),
                note2=text(sheet.cell(row_no, headers.get("备注2", 12) + 1).value),
                order_no=text(sheet.cell(row_no, headers.get("订单号", 13) + 1).value),
                source_zip=text(sheet.cell(row_no, headers.get("来源压缩包", 14) + 1).value),
                source_xlsx=text(sheet.cell(row_no, headers.get("来源Excel", 15) + 1).value),
            )
        )
    return records


def load_ledger_records(path: Path) -> list[LedgerRecord]:
    workbook = load_workbook(path, data_only=True)
    sheet, header_row, headers = find_sheet_by_header(
        workbook,
        {"科目编码", "科目名称", "核算账簿", "日期", "凭证号", "摘要", "借方本币", "贷方本币"},
        scan_rows=50,
    )

    records: list[LedgerRecord] = []
    for row_no in range(header_row + 1, sheet.max_row + 1):
        account_code = text(sheet.cell(row_no, headers["科目编码"] + 1).value)
        account_name = text(sheet.cell(row_no, headers["科目名称"] + 1).value)
        if not account_code and not account_name:
            continue
        if "第三方支付平台_POS" not in account_name and account_code != "10120803":
            continue
        records.append(
            LedgerRecord(
                row_no=row_no,
                account_code=account_code,
                account_name=account_name,
                book_name=text(sheet.cell(row_no, headers["核算账簿"] + 1).value),
                entry_date=date_value(sheet.cell(row_no, headers["日期"] + 1).value),
                voucher_no=text(sheet.cell(row_no, headers["凭证号"] + 1).value),
                summary=text(sheet.cell(row_no, headers["摘要"] + 1).value),
                debit_amount=money(sheet.cell(row_no, headers["借方本币"] + 1).value),
                credit_amount=money(sheet.cell(row_no, headers["贷方本币"] + 1).value),
                counter_name=text(sheet.cell(row_no, headers["对方科目名称"] + 1).value),
                counter_code=text(sheet.cell(row_no, headers.get("对方科目编码", -1) + 1).value) if "对方科目编码" in headers else "",
                direction=text(sheet.cell(row_no, headers.get("方向", -1) + 1).value) if "方向" in headers else "",
            )
        )
    return records


def load_claim_records(path: Path) -> list[ClaimRecord]:
    workbook = load_workbook(path, data_only=True)
    sheet, header_row, headers = find_sheet_by_header(
        workbook,
        {"来源", "业务类型", "付款户名", "收款金额", "交易时间", "摘要"},
        scan_rows=3,
    )

    records: list[ClaimRecord] = []
    for row_no in range(header_row + 1, sheet.max_row + 1):
        source = text(sheet.cell(row_no, headers["来源"] + 1).value)
        if not source:
            continue
        records.append(
            ClaimRecord(
                row_no=row_no,
                source=source,
                business_type=text(sheet.cell(row_no, headers["业务类型"] + 1).value),
                payer_name=text(sheet.cell(row_no, headers["付款户名"] + 1).value),
                amount=money(sheet.cell(row_no, headers["收款金额"] + 1).value),
                claimed_amount=money(sheet.cell(row_no, headers["本次认领金额"] + 1).value),
                purpose=text(sheet.cell(row_no, headers["用途"] + 1).value),
                transaction_time=date_value(sheet.cell(row_no, headers["交易时间"] + 1).value),
                summary=text(sheet.cell(row_no, headers["摘要"] + 1).value),
            )
        )
    return records


def _parse_aux_info(aux_raw: str) -> tuple[str, str]:
    """从辅助核算原文提取银行账户编码和客商名称。
    格式示例: 【品牌:58892311/留焕】【客商:C925.../西山区田平小吃店】
    返回 (bank_account, counterparty_name)
    """
    bank_account = ""
    counterparty_name = ""
    for match in re.finditer(r"【([^:：]+)[:：]([^/】]+)/?([^】]*)】", aux_raw):
        dim_type, dim_code, dim_name = match.group(1), match.group(2), match.group(3)
        if "银行账户" in dim_type:
            bank_account = dim_code
        elif "客商" in dim_type:
            counterparty_name = dim_name or dim_code
    return bank_account, counterparty_name


def load_voucher_entries(path: Path) -> list[VoucherEntry]:
    """加载凭证列表(BIP导出)，做前向填充，返回扁平化的分录列表。
    凭证级字段(凭证号/日期/状态等)只在每张凭证首行填写，需向下填充。
    """
    workbook = load_workbook(path, data_only=True)
    sheet, header_row, headers = find_sheet_by_header(
        workbook,
        {"凭证号", "科目", "借方金额", "贷方金额", "凭证状态"},
        scan_rows=5,
    )

    # 凭证级列(需前向填充): 凭证号/凭证日期/凭证状态/凭证摘要
    voucher_level_keys = {"凭证号", "凭证日期", "凭证状态", "凭证摘要"}
    # 分录级列(每行独立): 分录摘要/科目/辅助核算/借方金额/贷方金额/现金流量项目

    entries: list[VoucherEntry] = []
    # 前向填充缓存
    filled: dict[str, object] = {}

    for row_no in range(header_row + 1, sheet.max_row + 1):
        # 读取所有列值
        row_values: dict[str, object] = {}
        for col_name, col_idx in headers.items():
            row_values[col_name] = sheet.cell(row_no, col_idx + 1).value

        # 前向填充凭证级字段
        for key in voucher_level_keys:
            if key in headers:
                val = row_values.get(key)
                if val is not None and text(val):
                    filled[key] = val
                else:
                    row_values[key] = filled.get(key)

        # 拆分科目 "编码 名称"
        subject_raw = text(row_values.get("科目"))
        if not subject_raw:
            # 无科目的汇总行跳过
            continue
        parts = subject_raw.split(None, 1)
        subject_code = parts[0] if parts else ""
        subject_name = parts[1] if len(parts) > 1 else ""

        debit = money(row_values.get("借方金额"))
        credit = money(row_values.get("贷方金额"))
        # 借贷都为0的空行跳过
        if debit == Decimal("0.00") and credit == Decimal("0.00"):
            continue

        aux_raw = text(row_values.get("辅助核算"))
        bank_account, counterparty_name = _parse_aux_info(aux_raw)

        entries.append(
            VoucherEntry(
                row_no=row_no,
                voucher_no=text(row_values.get("凭证号")),
                voucher_date=date_value(row_values.get("凭证日期")),
                entry_summary=text(row_values.get("分录摘要")),
                voucher_summary=text(row_values.get("凭证摘要")),
                subject_code=subject_code,
                subject_name=subject_name,
                debit_amount=debit,
                credit_amount=credit,
                status=text(row_values.get("凭证状态")),
                aux_info=aux_raw,
                bank_account=bank_account,
                counterparty_name=counterparty_name,
                cash_flow=text(row_values.get("现金流量项目")),
            )
        )
    return entries


def infer_project(ledger_records: list[LedgerRecord], override: str | None) -> str:
    if override:
        return override
    counts = Counter(record.book_name for record in ledger_records if record.book_name)
    if not counts:
        raise ValueError("无法从辅助明细账识别项目，请使用 --project 指定")
    book_name = counts.most_common(1)[0][0]
    if book_name in BOOK_TO_PROJECT:
        return BOOK_TO_PROJECT[book_name]
    for short_name, keywords in PROJECT_KEYWORDS.items():
        if any(kw in book_name for kw in keywords):
            return short_name
    return book_name


def extract_counterparty_name(summary: str) -> str:
    match = re.search(r"收到（(.+?)\)款项", summary)
    return match.group(1) if match else ""


def settlement_amount_by_date(pos_records: list[PosRecord]) -> dict[date, Decimal]:
    """POS 到账按交易日期聚合（注意：POS 交易日期与银行到账日通常差 T+1）"""
    grouped: dict[date, Decimal] = {}
    for record in pos_records:
        grouped.setdefault(record.transaction_date, Decimal("0.00"))
        grouped[record.transaction_date] += record.net_amount
    return {d: v.quantize(MONEY, rounding=ROUND_HALF_UP) for d, v in grouped.items()}


def settlement_amount_counter(pos_records: list[PosRecord]) -> Counter[Decimal]:
    by_date = settlement_amount_by_date(pos_records)
    return Counter(by_date.values())


def fee_total(records: list[LedgerRecord]) -> Decimal:
    total = Decimal("0.00")
    for record in records:
        total += record.debit_amount if record.debit_amount > 0 else record.credit_amount
    return total.quantize(MONEY, rounding=ROUND_HALF_UP)


def claim_ledger_score(claim: ClaimRecord, ledger: LedgerRecord) -> tuple[int, int, int]:
    days = 9999
    if claim.transaction_time and ledger.entry_date:
        days = abs((claim.transaction_time - ledger.entry_date).days)
    score = days
    counterparty = extract_counterparty_name(ledger.summary)
    # 付款户名是最直接的消歧字段，必须纳入匹配范围
    haystack = f"{claim.purpose} {claim.summary} {claim.payer_name}"
    if counterparty and counterparty in haystack:
        score -= 10000  # 户名匹配优先级远高于日期差异，确保同金额时户名对者优先匹配
    return (score, days, claim.row_no)


def match_manual_claims_to_ledger(
    claims: list[ClaimRecord],
    debit_rows: list[LedgerRecord],
) -> tuple[dict[int, int], list[ClaimRecord], list[LedgerRecord]]:
    matched_claim_index_to_ledger_row: dict[int, int] = {}
    used_claim_indexes: set[int] = set()
    used_ledger_rows: set[int] = set()

    for ledger_record in sorted(debit_rows, key=lambda item: (item.entry_date or date.min, item.row_no)):
        candidates = [
            index
            for index, claim in enumerate(claims)
            if index not in used_claim_indexes and claim.amount == ledger_record.debit_amount
        ]
        if not candidates:
            continue
        best_index = min(candidates, key=lambda index: claim_ledger_score(claims[index], ledger_record))
        matched_claim_index_to_ledger_row[best_index] = ledger_record.row_no
        used_claim_indexes.add(best_index)
        used_ledger_rows.add(ledger_record.row_no)

    unmatched_claims = [claim for index, claim in enumerate(claims) if index not in used_claim_indexes]
    unmatched_ledger = [row for row in debit_rows if row.row_no not in used_ledger_rows]
    return matched_claim_index_to_ledger_row, unmatched_claims, unmatched_ledger


def text_overlap(claim: ClaimRecord, pos_record: PosRecord) -> int:
    score = 0
    claim_text = f"{claim.purpose} {claim.summary}"
    note_text = f"{pos_record.source_note} {pos_record.note1} {pos_record.note2}"
    for fragment in (pos_record.source_note, pos_record.note1, pos_record.note2):
        fragment = fragment.strip()
        if fragment and fragment in claim_text:
            score += 20
    for fragment in (claim.summary, claim.purpose):
        fragment = text(fragment)
        if fragment and fragment in note_text:
            score += 20
    return score


def match_unmatched_claims_to_pos(
    claims: list[ClaimRecord],
    pos_records: list[PosRecord],
    max_days: int = 10,
) -> tuple[list[MissingVoucherFinding], list[ReviewFinding]]:
    used_pos_rows: set[int] = set()
    missing: list[MissingVoucherFinding] = []
    review: list[ReviewFinding] = []

    for claim in sorted(claims, key=lambda item: (item.transaction_time or date.min, item.row_no)):
        candidates = [
            record
            for record in pos_records
            if record.row_no not in used_pos_rows and record.gross_amount == claim.amount
        ]
        if claim.transaction_time is not None:
            candidates = [
                record
                for record in candidates
                if abs((claim.transaction_time - record.transaction_date).days) <= max_days
            ]

        if not candidates:
            category, action = classify_review_claim(claim)
            nearest = find_nearest_pos(claim, pos_records, used_pos_rows)
            review.append(
                ReviewFinding(
                    amount=claim.amount,
                    claim_record=claim,
                    reason="认领记录存在，但未在当前项目 POS 原始交易中找到同金额、同时间窗口内的刷卡记录。",
                    category=category,
                    suggested_action=action,
                    nearest_pos_row=nearest[0].row_no if nearest else None,
                    nearest_pos_date=nearest[0].transaction_date if nearest else None,
                    nearest_amount_delta=(nearest[0].gross_amount - claim.amount) if nearest else None,
                    nearest_days_delta=nearest[1] if nearest else None,
                )
            )
            continue

        best_record = min(
            candidates,
            key=lambda record: (
                abs((claim.transaction_time - record.transaction_date).days) if claim.transaction_time else 9999,
                -text_overlap(claim, record),
                record.row_no,
            ),
        )
        used_pos_rows.add(best_record.row_no)
        days_delta = abs((claim.transaction_time - best_record.transaction_date).days) if claim.transaction_time else 0
        missing.append(
            MissingVoucherFinding(
                amount=claim.amount,
                pos_record=best_record,
                claim_record=claim,
                reason="POS 原始交易存在，认领记录已录入，但辅助明细账未找到对应借方凭证。",
                candidate_count=len(candidates),
                days_delta=days_delta,
                amount_delta=Decimal("0.00"),
                matched_by="金额相等+日期就近+文本重叠",
                suggested_action="财务在辅助明细账补做客户收款借方凭证",
            )
        )

    return missing, review


def classify_review_claim(claim: ClaimRecord) -> tuple[str, str]:
    haystack = f"{claim.purpose} {claim.summary} {claim.payer_name}"
    for keyword in NON_POS_KEYWORDS:
        if keyword in haystack:
            return f"疑似非POS渠道({keyword})", "请改入正确渠道认领池(微信/对公/现金等)，从POS对账剔除"
    if claim.business_type and claim.business_type not in {"账户划转", "POS刷卡", "刷卡收款"}:
        return f"业务类型异常({claim.business_type})", "请确认业务类型是否应纳入POS对账"
    return "认领无POS匹配", "请人工复核：金额/日期可能与POS有偏差或确实漏刷"


def find_nearest_pos(
    claim: ClaimRecord,
    pos_records: list[PosRecord],
    used_rows: set[int],
) -> tuple[PosRecord, int] | None:
    candidates = [record for record in pos_records if record.row_no not in used_rows]
    if not candidates:
        return None
    if claim.transaction_time is None:
        nearest = min(candidates, key=lambda record: abs(record.gross_amount - claim.amount))
        return (nearest, 9999)
    nearest = min(
        candidates,
        key=lambda record: (
            abs((claim.transaction_time - record.transaction_date).days),
            abs(record.gross_amount - claim.amount),
        ),
    )
    days = abs((claim.transaction_time - nearest.transaction_date).days)
    return (nearest, days)


def is_pos_fee_ledger(record: LedgerRecord) -> bool:
    """判断是否为 POS 手续费凭证。
    核心判断：自身科目编码为财务费用-手续费(660305/660308)，
    或摘要/对方科目含 POS 手续费关键词。
    """
    # 自身科目编码判断（优先）
    if record.account_code and any(record.account_code.startswith(prefix) for prefix in POS_FEE_CODE_PREFIXES):
        return True
    # 摘要关键词判断
    if any(keyword in record.summary for keyword in POS_FEE_KEYWORDS):
        return True
    # 对方科目含 POS+手续费关键词
    if "POS" in record.counter_name and "手续费" in record.counter_name:
        return True
    # 对方科目编码辅助判断（但需排除自身就是 6603 的情况，避免重复计数）
    if record.counter_code and any(record.counter_code.startswith(prefix) for prefix in POS_FEE_CODE_PREFIXES):
        # 仅当自身科目不是 6603 时才视为手续费（避免借贷双方都是 6603 的冲销凭证）
        if not (record.account_code and any(record.account_code.startswith(prefix) for prefix in POS_FEE_CODE_PREFIXES)):
            return True
    return False


def fee_signed_amount(record: LedgerRecord) -> Decimal:
    return (record.debit_amount - record.credit_amount).quantize(MONEY, rounding=ROUND_HALF_UP)


def compute_fee_diff(
    pos_records: list[PosRecord],
    fee_rows: list[LedgerRecord],
) -> tuple[list[FeeDiffFinding], Decimal, Decimal]:
    """手续费差异：先按日合计比较，再按 POS 编码明细比较"""
    # POS 侧按 (日期, pos_code) 分桶
    pos_buckets: dict[tuple[date, str], list[PosRecord]] = {}
    for record in pos_records:
        if record.fee_amount == 0:
            continue
        key = (record.transaction_date, record.pos_code)
        pos_buckets.setdefault(key, []).append(record)

    # 辅助账侧：先按日合计，再尝试从摘要/对方科目解析 POS 编码
    ledger_buckets: dict[tuple[date, str], list[LedgerRecord]] = {}
    for record in fee_rows:
        if record.entry_date is None:
            continue
        # 尝试从摘要解析 POS 编码
        pos_code = ""
        for code in PROJECT_TO_POS.values():
            if code in record.summary or code in record.counter_name:
                pos_code = code
                break
        key = (record.entry_date, pos_code)
        ledger_buckets.setdefault(key, []).append(record)

    findings: list[FeeDiffFinding] = []
    seen_keys: set[tuple[date, str]] = set()

    for key, pos_list in sorted(pos_buckets.items(), key=lambda item: (item[0][0], item[0][1])):
        bucket_date, pos_code = key
        pos_fee = sum((record.fee_amount for record in pos_list), Decimal("0.00")).quantize(MONEY)
        # 先尝试同编码匹配，再尝试同日所有编码匹配
        ledger_list = ledger_buckets.get(key, [])
        if not ledger_list:
            # 尝试同日所有编码合并
            ledger_list = [r for k, v in ledger_buckets.items() if k[0] == bucket_date for r in v]
        ledger_fee = sum((fee_signed_amount(record) for record in ledger_list), Decimal("0.00")).quantize(MONEY)
        delta = (pos_fee - ledger_fee).quantize(MONEY)
        seen_keys.add(key)
        if delta != 0:
            findings.append(
                FeeDiffFinding(
                    bucket_date=bucket_date,
                    pos_code=pos_code,
                    pos_fee=pos_fee,
                    ledger_fee=ledger_fee,
                    delta=delta,
                    pos_rows=[record.row_no for record in pos_list],
                    ledger_rows=[record.row_no for record in ledger_list],
                )
            )

    # 辅助账有但 POS 无（按日合计）
    ledger_by_date: dict[date, list[LedgerRecord]] = {}
    for (entry_date, pos_code), ledger_list in ledger_buckets.items():
        ledger_by_date.setdefault(entry_date, []).extend(ledger_list)
    pos_by_date: dict[date, list[PosRecord]] = {}
    for (bucket_date, pos_code), pos_list in pos_buckets.items():
        pos_by_date.setdefault(bucket_date, []).extend(pos_list)

    for entry_date, ledger_list in sorted(ledger_by_date.items()):
        if entry_date in pos_by_date:
            continue
        ledger_fee = sum((fee_signed_amount(record) for record in ledger_list), Decimal("0.00")).quantize(MONEY)
        if ledger_fee == 0:
            continue
        findings.append(
            FeeDiffFinding(
                bucket_date=entry_date,
                pos_code="",
                pos_fee=Decimal("0.00"),
                ledger_fee=ledger_fee,
                delta=(Decimal("0.00") - ledger_fee).quantize(MONEY),
                pos_rows=[],
                ledger_rows=[record.row_no for record in ledger_list],
            )
        )

    pos_total = sum((record.fee_amount for record in pos_records), Decimal("0.00")).quantize(MONEY)
    ledger_total = sum((fee_signed_amount(record) for record in fee_rows), Decimal("0.00")).quantize(MONEY)
    return findings, pos_total, ledger_total


def save_workbook_with_fallback(workbook: Workbook, path: Path) -> Path:
    try:
        workbook.save(path)
        return path
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = path.with_name(f"{path.stem}_更新版_{timestamp}{path.suffix}")
        workbook.save(fallback)
        return fallback


def add_summary_sheet(workbook, sheet_name: str):
    if sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        sheet.delete_rows(1, sheet.max_row)
        return sheet
    return workbook.create_sheet(sheet_name)


def annotate_pos_workbook(
    source_path: Path,
    missing: list[MissingVoucherFinding],
    review: list[ReviewFinding],
    settlement_ok: bool,
    settlement_total: Decimal,
    fee_ok: bool,
    fee_total_value: Decimal,
) -> Path:
    workbook = load_workbook(source_path)
    sheet = workbook["原始明细"]
    mark_col = sheet.max_column + 1
    sheet.cell(1, mark_col, "Codex标注")
    sheet.cell(1, mark_col).fill = HEADER_FILL
    sheet.cell(1, mark_col).font = HIGHLIGHT_FONT

    missing_by_row = {finding.pos_record.row_no: finding for finding in missing}
    review_by_row: dict[int, ReviewFinding] = {}
    for finding in review:
        if finding.claim_record.transaction_time:
            for row_no in range(2, sheet.max_row + 1):
                if money(sheet.cell(row_no, 6).value) == finding.amount:
                    review_by_row[row_no] = finding
                    break

    for row_no, finding in missing_by_row.items():
        for col in range(1, mark_col + 1):
            sheet.cell(row_no, col).fill = MISS_FILL
        note = f"确认缺失借方凭证：认领记录第{finding.claim_record.row_no}行，{finding.reason}"
        sheet.cell(row_no, mark_col, note)
        sheet.cell(row_no, 11).comment = Comment(note, "Codex")

    for row_no, finding in review_by_row.items():
        for col in range(1, mark_col + 1):
            sheet.cell(row_no, col).fill = WARN_FILL
        note = f"待复核：认领记录第{finding.claim_record.row_no}行，{finding.reason}"
        sheet.cell(row_no, mark_col, note)

    summary = add_summary_sheet(workbook, "差异标注")
    rows = [
        ["类型", "金额", "说明"],
        ["确认缺失", sum((item.amount for item in missing), Decimal("0.00")), f"共 {len(missing)} 笔，辅助明细账缺借方凭证"],
    ]
    for finding in missing:
        rows.append(
            [
                "确认缺失",
                finding.amount,
                f"POS第{finding.pos_record.row_no}行，对应认领记录第{finding.claim_record.row_no}行，{finding.pos_record.source_note or finding.pos_record.order_no}",
            ]
        )
    for finding in review:
        rows.append(["待复核", finding.amount, f"认领记录第{finding.claim_record.row_no}行，{finding.reason}"])
    rows.append(
        [
            "已核对通过",
            settlement_total,
            "POS到账合计与认领账户划转、辅助账待清算转账一致" if settlement_ok else "POS到账合计存在差异，请复核",
        ]
    )
    rows.append(
        [
            "已核对通过" if fee_ok else "待复核",
            fee_total_value,
            "POS手续费合计与辅助账手续费凭证一致" if fee_ok else "手续费合计存在差异，请复核",
        ]
    )

    write_table(summary, rows)
    color_summary_rows(summary)

    target = source_path.with_name(f"{source_path.stem}_已标注{source_path.suffix}")
    return save_workbook_with_fallback(workbook, target)


def find_header_column(sheet, header_name: str, scan_rows: int = 50) -> tuple[int, int] | None:
    max_scan = min(sheet.max_row, scan_rows) if sheet.max_row else scan_rows
    for row_no in range(1, max_scan + 1):
        for col in range(1, sheet.max_column + 1):
            if text(sheet.cell(row_no, col).value) == header_name:
                return row_no, col
    return None


def fill_row(sheet, row_no: int, max_col: int, fill: PatternFill) -> None:
    for col in range(1, max_col + 1):
        sheet.cell(row_no, col).fill = fill


def annotate_claim_workbook(
    source_path: Path,
    missing: list[MissingVoucherFinding],
    review: list[ReviewFinding],
    matched_claim_rows: list[int] | None = None,
) -> Path:
    workbook = load_workbook(source_path)
    sheet = workbook[workbook.sheetnames[0]]
    mark_col = sheet.max_column + 1
    sheet.cell(1, mark_col, "Codex标注")
    sheet.cell(1, mark_col).fill = HEADER_FILL
    sheet.cell(1, mark_col).font = HIGHLIGHT_FONT

    summary_col_info = find_header_column(sheet, "摘要")
    comment_col = summary_col_info[1] if summary_col_info else mark_col

    matched_rows = set(matched_claim_rows or [])
    for row_no in matched_rows:
        if row_no <= 1 or row_no > sheet.max_row:
            continue
        fill_row(sheet, row_no, mark_col, PASS_FILL)
        sheet.cell(row_no, mark_col, "已核对：认领与辅助账借方凭证已匹配")

    for finding in missing:
        row_no = finding.claim_record.row_no
        fill_row(sheet, row_no, mark_col, MISS_FILL)
        note = (
            f"确认缺失借方凭证：POS第{finding.pos_record.row_no}行 "
            f"{finding.pos_record.transaction_date.isoformat()} 金额{finding.amount} "
            f"付款户名 {finding.claim_record.payer_name}。建议：{finding.suggested_action}"
        )
        sheet.cell(row_no, mark_col, note)
        sheet.cell(row_no, comment_col).comment = Comment(note, "Codex")

    for finding in review:
        row_no = finding.claim_record.row_no
        fill_row(sheet, row_no, mark_col, WARN_FILL)
        note = (
            f"待复核[{finding.category}] 金额{finding.amount}。"
            f"最近POS行 {finding.nearest_pos_row or '无'}"
            f"（日期差 {finding.nearest_days_delta if finding.nearest_days_delta is not None else '-'} 天，"
            f"金额差 {finding.nearest_amount_delta if finding.nearest_amount_delta is not None else '-'}）。"
            f"建议：{finding.suggested_action}"
        )
        sheet.cell(row_no, mark_col, note)
        sheet.cell(row_no, comment_col).comment = Comment(note, "Codex")

    summary = add_summary_sheet(workbook, "差异标注")
    rows = [["认领记录行", "类型", "金额", "分类/匹配维度", "说明", "建议动作"]]
    for finding in missing:
        rows.append([
            finding.claim_record.row_no,
            "确认缺失",
            finding.amount,
            finding.matched_by,
            f"已录入认领，但辅助明细账缺借方凭证。对应POS第{finding.pos_record.row_no}行（{finding.pos_record.source_note}）。",
            finding.suggested_action,
        ])
    for finding in review:
        rows.append([
            finding.claim_record.row_no,
            "待复核",
            finding.amount,
            finding.category,
            finding.reason,
            finding.suggested_action,
        ])
    for row_no in sorted(matched_rows):
        rows.append([row_no, "已核对通过", "", "金额+日期+对方户名", "认领已与辅助账借方凭证成功匹配。", "无需处理"])

    write_table(summary, rows)
    color_summary_rows(summary, type_col=2)

    target = source_path.with_name(f"{source_path.stem}_已标注{source_path.suffix}")
    return save_workbook_with_fallback(workbook, target)


def annotate_ledger_workbook(
    source_path: Path,
    missing: list[MissingVoucherFinding],
    review: list[ReviewFinding],
    settlement_ok: bool,
    settlement_total: Decimal,
    fee_ok: bool,
    fee_total_value: Decimal,
    fee_rows: list[LedgerRecord],
    matched_manual_rows: list[LedgerRecord],
    settlement_ledger_rows: list[LedgerRecord] | None = None,
    unmatched_ledger_rows: list[LedgerRecord] | None = None,
    fee_findings: list[FeeDiffFinding] | None = None,
    ledger_fee_total_value: Decimal | None = None,
) -> Path:
    workbook = load_workbook(source_path)
    sheet = workbook[workbook.sheetnames[0]]

    summary_col_info = find_header_column(sheet, "摘要")
    comment_col = summary_col_info[1] if summary_col_info else 8
    mark_col = sheet.max_column + 1
    header_row = summary_col_info[0] if summary_col_info else 1
    sheet.cell(header_row, mark_col, "Codex标注")
    sheet.cell(header_row, mark_col).fill = HEADER_FILL
    sheet.cell(header_row, mark_col).font = HIGHLIGHT_FONT

    settlement_rows = settlement_ledger_rows or []
    unmatched_rows = unmatched_ledger_rows or []

    for record in settlement_rows:
        fill_row(sheet, record.row_no, mark_col, PASS_FILL)
        note = (
            "系统到账(待清算商户款项)凭证：已与POS到账、认领账户划转匹配"
            if settlement_ok
            else "系统到账(待清算商户款项)凭证：三方总额不一致，请复核当日POS到账与认领划转"
        )
        sheet.cell(record.row_no, mark_col, note)
        sheet.cell(record.row_no, comment_col).comment = Comment(note, "Codex")

    for record in fee_rows:
        fill_row(sheet, record.row_no, mark_col, PASS_FILL if fee_ok else WARN_FILL)
        note = (
            "POS手续费凭证：已与POS逐日手续费匹配"
            if fee_ok
            else "POS手续费凭证：与POS逐日手续费存在差异，请对照'手续费差异'Sheet"
        )
        sheet.cell(record.row_no, mark_col, note)
        sheet.cell(record.row_no, comment_col).comment = Comment(note, "Codex")

    for record in matched_manual_rows:
        fill_row(sheet, record.row_no, mark_col, PASS_FILL)
        note = "手工借方凭证：已与认领记录匹配"
        sheet.cell(record.row_no, mark_col, note)
        sheet.cell(record.row_no, comment_col).comment = Comment(note, "Codex")

    for record in unmatched_rows:
        fill_row(sheet, record.row_no, mark_col, WARN_FILL)
        note = (
            f"孤立借方凭证：金额{record.debit_amount} 凭证号{record.voucher_no}，"
            "未找到对应认领记录。建议核对是否为跨期或调整凭证"
        )
        sheet.cell(record.row_no, mark_col, note)
        sheet.cell(record.row_no, comment_col).comment = Comment(note, "Codex")

    summary = add_summary_sheet(workbook, "差异标注")
    rows = [
        ["类型", "金额", "状态", "说明", "建议动作"],
        [
            "已核对通过" if settlement_ok else "待复核",
            settlement_total,
            "到账一致" if settlement_ok else "到账差异",
            "POS到账 = 认领账户划转 = 辅助账待清算转账" if settlement_ok else "三方到账合计存在差异，请复核",
            "无" if settlement_ok else "对照'结论'Sheet差额方向",
        ],
        [
            "已核对通过" if fee_ok else "待复核",
            fee_total_value,
            "手续费一致" if fee_ok else "手续费差异",
            (
                "POS手续费合计与辅助账手续费凭证一致"
                if fee_ok
                else f"POS手续费={fee_total_value} 辅助账手续费={ledger_fee_total_value if ledger_fee_total_value is not None else '0.00'}，请按日期+POS编号核对"
            ),
            "无" if fee_ok else "按'手续费差异'Sheet补凭证或核对扣费日期",
        ],
    ]
    for finding in missing:
        rows.append([
            "确认缺失",
            finding.amount,
            "辅助账未入账",
            f"认领记录第{finding.claim_record.row_no}行({finding.claim_record.payer_name})对应POS第{finding.pos_record.row_no}行，辅助账缺借方凭证",
            finding.suggested_action,
        ])
    for finding in review:
        rows.append([
            "待复核",
            finding.amount,
            finding.category,
            f"认领记录第{finding.claim_record.row_no}行，{finding.reason}",
            finding.suggested_action,
        ])
    for record in unmatched_rows:
        rows.append([
            "孤立凭证",
            record.debit_amount,
            "无认领",
            f"辅助账第{record.row_no}行({record.voucher_no})借方凭证未找到对应认领",
            "核对是否为跨期或调整凭证；如属应补认领，请到认领系统补录",
        ])
    write_table(summary, rows)
    color_summary_rows(summary, type_col=1)

    target = source_path.with_name(f"{source_path.stem}_已标注{source_path.suffix}")
    return save_workbook_with_fallback(workbook, target)


def write_table(sheet, rows: list[list[object]]) -> None:
    for row_no, row in enumerate(rows, start=1):
        for col_no, value in enumerate(row, start=1):
            cell = sheet.cell(row_no, col_no, value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if row_no == 1:
                cell.fill = HEADER_FILL
                cell.font = HIGHLIGHT_FONT
    for row_no in range(2, sheet.max_row + 1):
        for col_no in range(1, sheet.max_column + 1):
            if isinstance(sheet.cell(row_no, col_no).value, (int, float, Decimal)) and col_no in {2, 3}:
                sheet.cell(row_no, col_no).number_format = "0.00"
    for column in range(1, sheet.max_column + 1):
        sheet.column_dimensions[get_column_letter(column)].width = 18
    if sheet.max_column >= 3:
        sheet.column_dimensions["C"].width = 42
    if sheet.max_column >= 4:
        sheet.column_dimensions["D"].width = 42


def color_summary_rows(sheet, type_col: int = 1) -> None:
    for row_no in range(2, sheet.max_row + 1):
        row_type = text(sheet.cell(row_no, type_col).value)
        fill = None
        if row_type == "确认缺失":
            fill = MISS_FILL
        elif row_type == "待复核":
            fill = WARN_FILL
        elif row_type == "已核对通过":
            fill = PASS_FILL
        if fill is not None:
            for col_no in range(1, sheet.max_column + 1):
                sheet.cell(row_no, col_no).fill = fill


def build_analysis_workbook(
    root: Path,
    project: str,
    pos_path: Path,
    ledger_path: Path,
    claims_path: Path,
    missing: list[MissingVoucherFinding],
    review: list[ReviewFinding],
    unmatched_ledger: list[LedgerRecord],
    settlement_ok: bool,
    settlement_total: Decimal,
    fee_ok: bool,
    fee_total_value: Decimal,
    fee_findings: list[FeeDiffFinding] | None = None,
    ledger_fee_total_value: Decimal | None = None,
    pos_settlement_total: Decimal | None = None,
    claim_settlement_total: Decimal | None = None,
    ledger_settlement_total: Decimal | None = None,
    vouchers_path: Path | None = None,
    voucher_entries: list[VoucherEntry] | None = None,
    bank_voucher_debits: list[VoucherEntry] | None = None,
    fee_voucher_entries: list[VoucherEntry] | None = None,
    voucher_only_debits: list[VoucherEntry] | None = None,
    voucher_fee_total: Decimal | None = None,
    voucher_bank_total: Decimal | None = None,
) -> Path:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "结论"
    pos_total_display = pos_settlement_total if pos_settlement_total is not None else settlement_total
    claim_total_display = claim_settlement_total if claim_settlement_total is not None else settlement_total
    ledger_total_display = ledger_settlement_total if ledger_settlement_total is not None else settlement_total
    rows = [
        ["项目", "结论", "金额", "差额方向"],
        [
            project,
            "系统到账推送已核对，POS到账与认领账户划转、辅助账待清算转账一致" if settlement_ok else "系统到账合计存在差异",
            settlement_total,
            "" if settlement_ok else f"POS={pos_total_display} 认领={claim_total_display} 辅助账={ledger_total_display}",
        ],
        [
            project,
            "手续费已核对，POS手续费与辅助账手续费凭证一致" if fee_ok else "手续费合计存在差异",
            fee_total_value,
            "" if fee_ok else f"POS={fee_total_value} 辅助账={ledger_fee_total_value if ledger_fee_total_value is not None else ''}"
            + (f" 凭证列表={voucher_fee_total}" if voucher_fee_total is not None else ""),
        ],
        [project, "确认缺失借方凭证", sum((item.amount for item in missing), Decimal("0.00")), f"共{len(missing)}笔"],
        [
            project,
            "待复核项目（认领无POS匹配）",
            sum((item.amount for item in review), Decimal("0.00")),
            f"共{len(review)}笔，其中疑似非POS渠道 {sum(1 for f in review if f.category.startswith('疑似非POS渠道'))} 笔",
        ],
        [
            project,
            "孤立凭证（辅助账有借方无认领）",
            sum((item.debit_amount for item in unmatched_ledger), Decimal("0.00")),
            f"共{len(unmatched_ledger)}笔",
        ],
    ]

    # 凭证列表核对行（若有）
    has_vouchers = bool(voucher_entries)
    if has_vouchers:
        bank_total = voucher_bank_total or Decimal("0.00")
        rows.append([
            project,
            "凭证列表跨科目核对（银行存款侧POS到账）",
            bank_total,
            f"走100201银行存款的POS到账 {len(bank_voucher_debits or [])} 笔，"
            f"辅助账POS到账={ledger_total_display} + 银行存款侧={bank_total} = {ledger_total_display + bank_total}"
            f"{' = POS到账' if ledger_total_display + bank_total == pos_total_display else f' ≠ POS到账({pos_total_display})'}",
        ])
        save_count = sum(1 for e in voucher_entries if e.status == "保存态")
        save_voucher_nos = {e.voucher_no for e in voucher_entries if e.status == "保存态"}
        save_count = len(save_voucher_nos)
        save_amount = sum((e.debit_amount for e in voucher_entries if e.status == "保存态" and e.subject_code.startswith("10120803")), Decimal("0.00"))
        rows.append([
            project,
            "保存态凭证（未记账但已存在）",
            save_amount,
            f"共{save_count}张保存态凭证，其中POS科目借方{save_amount}",
        ])
        only_count = len(voucher_only_debits or [])
        if only_count:
            rows.append([
                project,
                "凭证列表有但辅助账无的借方",
                sum((e.debit_amount for e in voucher_only_debits), Decimal("0.00")),
                f"共{only_count}条（含保存态/跨科目），已纳入匹配池",
            ])

    write_table(summary, rows)
    color_summary_rows(summary)

    missing_sheet = workbook.create_sheet("缺失凭证")
    missing_rows = [[
        "金额",
        "差额",
        "日期差(天)",
        "候选数",
        "匹配维度",
        "POS原始明细行",
        "POS项目",
        "POS编号",
        "交易日期",
        "交易类型",
        "交易金额",
        "手续费",
        "到账金额",
        "来源备注",
        "备注1",
        "备注2",
        "订单号",
        "来源压缩包",
        "认领记录行",
        "认领来源",
        "认领业务类型",
        "认领付款户名",
        "认领金额",
        "认领用途",
        "认领摘要",
        "认领交易时间",
        "说明",
        "建议动作",
    ]]
    for finding in missing:
        pos = finding.pos_record
        claim = finding.claim_record
        missing_rows.append([
            finding.amount,
            finding.amount_delta,
            finding.days_delta,
            finding.candidate_count,
            finding.matched_by,
            pos.row_no,
            pos.project,
            pos.pos_code,
            pos.transaction_date.isoformat() if pos.transaction_date else "",
            pos.transaction_type,
            pos.gross_amount,
            pos.fee_amount,
            pos.net_amount,
            pos.source_note,
            pos.note1,
            pos.note2,
            pos.order_no,
            pos.source_zip,
            claim.row_no,
            claim.source,
            claim.business_type,
            claim.payer_name,
            claim.amount,
            claim.purpose,
            claim.summary,
            claim.transaction_time.isoformat() if claim.transaction_time else "",
            finding.reason,
            finding.suggested_action,
        ])
    write_table(missing_sheet, missing_rows)
    color_summary_rows(missing_sheet)

    review_sheet = workbook.create_sheet("待复核-认领无POS")
    review_rows = [[
        "金额",
        "分类",
        "认领记录行",
        "认领来源",
        "业务类型",
        "付款户名",
        "用途",
        "认领摘要",
        "交易时间",
        "最接近POS行",
        "最接近POS日期",
        "最接近金额差",
        "最接近日期差(天)",
        "说明",
        "建议动作",
    ]]
    for finding in review:
        claim = finding.claim_record
        review_rows.append([
            finding.amount,
            finding.category,
            claim.row_no,
            claim.source,
            claim.business_type,
            claim.payer_name,
            claim.purpose,
            claim.summary,
            claim.transaction_time.isoformat() if claim.transaction_time else "",
            finding.nearest_pos_row if finding.nearest_pos_row is not None else "",
            finding.nearest_pos_date.isoformat() if finding.nearest_pos_date else "",
            finding.nearest_amount_delta if finding.nearest_amount_delta is not None else "",
            finding.nearest_days_delta if finding.nearest_days_delta is not None else "",
            finding.reason,
            finding.suggested_action,
        ])
    write_table(review_sheet, review_rows)
    color_summary_rows(review_sheet, type_col=2)

    isolated_sheet = workbook.create_sheet("孤立凭证-辅助账有")
    isolated_rows = [[
        "辅助账行",
        "日期",
        "凭证号",
        "科目编码",
        "科目名称",
        "对方科目编码",
        "对方科目名称",
        "方向",
        "借方金额",
        "贷方金额",
        "摘要",
        "说明",
        "建议动作",
    ]]
    for record in unmatched_ledger:
        isolated_rows.append([
            record.row_no,
            record.entry_date.isoformat() if record.entry_date else "",
            record.voucher_no,
            record.account_code,
            record.account_name,
            record.counter_code,
            record.counter_name,
            record.direction,
            record.debit_amount,
            record.credit_amount,
            record.summary,
            "辅助账存在借方凭证，但未找到对应认领记录。",
            "请核对该凭证是否对应未录入认领或属于跨期/调整凭证",
        ])
    write_table(isolated_sheet, isolated_rows)
    color_summary_rows(isolated_sheet)

    fee_sheet = workbook.create_sheet("手续费差异")
    fee_rows = [[
        "日期",
        "POS编号",
        "POS手续费",
        "辅助账手续费",
        "差额(POS-账)",
        "POS行号",
        "辅助账行号",
        "说明",
    ]]
    findings = fee_findings or []
    for finding in findings:
        fee_rows.append([
            finding.bucket_date.isoformat() if finding.bucket_date else "",
            finding.pos_code,
            finding.pos_fee,
            finding.ledger_fee,
            finding.delta,
            ",".join(str(r) for r in finding.pos_rows),
            ",".join(str(r) for r in finding.ledger_rows),
            "POS当日手续费与辅助账当日手续费凭证不一致" if finding.pos_fee and finding.ledger_fee
            else ("辅助账有手续费但POS无对应当日交易" if not finding.pos_fee else "POS有手续费但辅助账当日无凭证"),
        ])
    if not findings:
        fee_rows.append(["", "", Decimal("0.00"), Decimal("0.00"), Decimal("0.00"), "", "", "无差异"])
    write_table(fee_sheet, fee_rows)
    color_summary_rows(fee_sheet)

    # 凭证列表跨科目核对 Sheet（若有凭证列表）
    if has_vouchers:
        voucher_sheet = workbook.create_sheet("凭证列表-跨科目")
        voucher_rows = [[
            "凭证号", "日期", "状态", "科目编码", "科目名称",
            "借方金额", "贷方金额", "分录摘要", "客商", "银行账户", "分类", "说明",
        ]]
        # A. 走银行存款(100201)的POS到账
        for e in (bank_voucher_debits or []):
            voucher_rows.append([
                e.voucher_no,
                e.voucher_date.isoformat() if e.voucher_date else "",
                e.status,
                e.subject_code,
                e.subject_name,
                e.debit_amount,
                e.credit_amount,
                e.entry_summary[:50],
                e.counterparty_name,
                e.bank_account,
                "银行存款侧POS到账",
                "此笔走100201银行存款而非10120803 POS科目，辅助明细账看不到",
            ])
        # B. 保存态的POS科目凭证
        for e in (voucher_entries or []):
            if e.status == "保存态" and e.subject_code.startswith("10120803") and e.debit_amount > 0:
                voucher_rows.append([
                    e.voucher_no,
                    e.voucher_date.isoformat() if e.voucher_date else "",
                    e.status,
                    e.subject_code,
                    e.subject_name,
                    e.debit_amount,
                    e.credit_amount,
                    e.entry_summary[:50],
                    e.counterparty_name,
                    e.bank_account,
                    "保存态POS借方",
                    "未记账但已存在的POS科目借方凭证",
                ])
        # C. 保存态手续费凭证
        for e in (fee_voucher_entries or []):
            if e.status == "保存态":
                voucher_rows.append([
                    e.voucher_no,
                    e.voucher_date.isoformat() if e.voucher_date else "",
                    e.status,
                    e.subject_code,
                    e.subject_name,
                    e.debit_amount,
                    e.credit_amount,
                    e.entry_summary[:50],
                    e.counterparty_name,
                    e.bank_account,
                    "保存态手续费",
                    "未记账但已存在的手续费凭证",
                ])
        write_table(voucher_sheet, voucher_rows)
        color_summary_rows(voucher_sheet, type_col=11)

    files_sheet = workbook.create_sheet("文件")
    files_rows = [
        ["类别", "文件"],
        ["POS台账", str(pos_path)],
        ["辅助明细账", str(ledger_path)],
        ["认领记录", str(claims_path)],
    ]
    if vouchers_path:
        files_rows.append(["凭证列表(BIP)", str(vouchers_path)])
    write_table(files_sheet, files_rows)

    output = root / f"POS差异分析_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return save_workbook_with_fallback(workbook, output)


def main() -> None:
    args = parse_args()
    root = args.root.resolve()

    pos_path = args.pos.resolve() if args.pos else pick_workbook(root, ["POS项目台账*.xlsx", "*POS*台账*.xlsx"], ["已标注", "差异分析"])
    ledger_path = args.ledger.resolve() if args.ledger else pick_workbook(root, ["辅助明细账*.xlsx", "*辅助明细账*.xlsx"], ["已标注"])
    try:
        claims_path = args.claims.resolve() if args.claims else pick_workbook(
            root,
            ["认领记录*.xlsx", "*认领记录*.xlsx", "*认领明细*.xlsx", "*认领*.xlsx"],
            ["已标注"],
        )
    except FileNotFoundError:
        raise SystemExit(
            "未找到认领记录文件。请从认领系统导出后放到当前目录，\n"
            "或通过 --claims 参数指定路径。当前目录文件:\n  "
            + "\n  ".join(p.name for p in sorted(root.glob("*.xlsx")) if not p.name.startswith("~$"))
        )

    # 凭证列表(BIP导出)，可选数据源，找不到时只警告
    try:
        vouchers_path = args.vouchers.resolve() if args.vouchers else pick_workbook(
            root, ["凭证列表*.xlsx", "*凭证列表*.xlsx"], ["已标注"]
        )
    except FileNotFoundError:
        vouchers_path = None
        print("提示: 未找到凭证列表文件，将仅使用辅助明细账。"
              "建议从BIP导出凭证列表以获得更完整的跨科目对账。")

    pos_records = load_pos_records(pos_path)
    ledger_records = load_ledger_records(ledger_path)
    claim_records = load_claim_records(claims_path)
    voucher_entries = load_voucher_entries(vouchers_path) if vouchers_path else []
    if voucher_entries:
        print(f"已加载凭证列表: {vouchers_path.name}，共 {len(voucher_entries)} 条分录")

    project = infer_project(ledger_records, args.project)
    pos_code = PROJECT_TO_POS.get(project, "")
    pos_project_records = [record for record in pos_records if record.project == project]
    if not pos_project_records:
        raise SystemExit(f"POS 台账里未找到项目 {project} 的原始明细。")

    project_keywords = PROJECT_KEYWORDS.get(project, [project])

    def belongs_to_project(record: LedgerRecord) -> bool:
        if record.book_name == project:
            return True
        return any(kw in record.book_name for kw in project_keywords)

    project_ledger = [record for record in ledger_records if belongs_to_project(record)]

    def _is_settlement_claim(record: ClaimRecord) -> bool:
        if record.business_type != "账户划转":
            return False
        # 付款户名包含"待清算"即可，不要求完整账号
        if "待清算" not in record.payer_name:
            return False
        # POS 编号匹配放宽：匹配项目关键词或 POS 编号
        if not pos_code:
            return True
        if pos_code in record.purpose or pos_code in record.summary:
            return True
        for kw in project_keywords:
            if kw in record.purpose or kw in record.summary:
                return True
        return False

    settlement_claims = [record for record in claim_records if _is_settlement_claim(record)]
    settlement_ledger = [
        record
        for record in project_ledger
        if "待清算商户款项530945039" in record.summary and "手续费" not in record.summary
    ]
    fee_ledger = [record for record in project_ledger if is_pos_fee_ledger(record)]
    fee_ledger_rows = {record.row_no for record in fee_ledger}
    settlement_ledger_rows = {record.row_no for record in settlement_ledger}

    def is_debit_row(record: LedgerRecord) -> bool:
        # 借方金额>0且贷方=0即为借方记录。
        # 注意：direction 字段是余额方向(借/贷)，不是借贷方向，不能用作判断依据
        return record.debit_amount > 0 and record.credit_amount == 0

    manual_debit_ledger = [
        record
        for record in project_ledger
        if record.row_no not in settlement_ledger_rows
        and record.row_no not in fee_ledger_rows
        and is_debit_row(record)
        and record.debit_amount > 0
    ]

    # ===== 凭证列表跨科目视图（若有）=====
    # 从凭证列表提取走 POS科目(10120803) 和 银行存款(100201)侧的POS到账借方
    pos_voucher_debits: list[VoucherEntry] = []
    bank_voucher_debits: list[VoucherEntry] = []  # 走银行存款但应属POS的款项
    fee_voucher_entries: list[VoucherEntry] = []
    voucher_only_debits: list[VoucherEntry] = []  # 凭证列表有但辅助账无的借方

    if voucher_entries:
        # POS科目借方(含保存态)
        pos_voucher_debits = [
            e for e in voucher_entries
            if e.subject_code.startswith("10120803") and e.debit_amount > 0
        ]
        # 跨科目POS到账：走100201银行存款，但同凭证贷方不走10120803（非POS内部转账）
        # 这些是"收到（XXX)款项"的收款凭证，先走银行存款+待确认/预收，再认领到POS
        # 构建凭证号→贷方科目编码集合的映射
        voucher_credit_subjects: dict[str, set[str]] = {}
        for e in voucher_entries:
            if e.credit_amount > 0:
                voucher_credit_subjects.setdefault(e.voucher_no, set()).add(e.subject_code)
        bank_voucher_debits = [
            e for e in voucher_entries
            if e.subject_code.startswith("100201") and e.debit_amount > 0
            and "收到" in (e.entry_summary or e.voucher_summary)
            # 排除贷方走10120803的正常内部转账(POS->银行存款)
            and not voucher_credit_subjects.get(e.voucher_no, set()).intersection(
                {"10120803"}
            )
        ]
        # 手续费凭证(含保存态)
        fee_voucher_entries = [
            e for e in voucher_entries
            if e.subject_code.startswith(("660305", "660308"))
            or any(kw in e.entry_summary for kw in POS_FEE_KEYWORDS)
        ]

        # 构建辅助账已有凭证号集合，找出凭证列表有但辅助账无的
        ledger_voucher_nos = {r.voucher_no for r in project_ledger if r.voucher_no}
        voucher_only_debits = [
            e for e in pos_voucher_debits + bank_voucher_debits
            if e.voucher_no not in ledger_voucher_nos
        ]
        if voucher_only_debits:
            print(f"凭证列表有但辅助账无的借方凭证: {len(voucher_only_debits)} 条"
                  f"（含保存态/跨科目），已纳入匹配池")

    # 构建匹配池：优先用凭证列表(跨科目+保存态)，回退到辅助明细账
    # 将 VoucherEntry 转为 LedgerRecord 兼容结构
    def voucher_to_ledger_record(e: VoucherEntry) -> LedgerRecord:
        return LedgerRecord(
            row_no=e.row_no,
            account_code=e.subject_code,
            account_name=e.subject_name,
            book_name=project,
            entry_date=e.voucher_date,
            voucher_no=e.voucher_no,
            summary=e.entry_summary or e.voucher_summary,
            debit_amount=e.debit_amount,
            credit_amount=e.credit_amount,
            counter_name=e.counterparty_name,
            counter_code="",
            direction="",
        )

    if pos_voucher_debits or bank_voucher_debits:
        # 用凭证列表构建匹配池(POS科目 + 银行存款侧)
        manual_debit_pool = (
            [voucher_to_ledger_record(e) for e in pos_voucher_debits]
            + [voucher_to_ledger_record(e) for e in bank_voucher_debits]
        )
        # 去重：同一凭证号+金额的只保留一条
        seen_keys: set[tuple[str, Decimal]] = set()
        deduped_pool: list[LedgerRecord] = []
        for r in manual_debit_pool:
            key = (r.voucher_no, r.debit_amount)
            if key not in seen_keys:
                seen_keys.add(key)
                deduped_pool.append(r)
        manual_debit_pool = deduped_pool
    else:
        manual_debit_pool = manual_debit_ledger

    # 手工认领：保留人工录入/调整来源（需与辅助账借方凭证匹配），
    # 排除系统来源"认领"（通常为对公/电汇非POS渠道）和账户划转（走结算对账）
    MANUAL_SOURCES = {"录入", "录入调整", "认领调整"}
    manual_claims = [
        record
        for record in claim_records
        if record.source in MANUAL_SOURCES and record.business_type != "账户划转"
    ]

    # ===== 系统到账对账：POS 交易日 vs 认领/辅助账到账日（T+1 差异） =====
    # 策略：先按"合计金额"判断，再按"日期对齐后的 Counter"判断
    # POS 交易日通常比认领到账日早 1 天（T+1 到账）

    pos_by_date = settlement_amount_by_date(pos_project_records)
    claim_by_date: dict[date, Decimal] = {}
    for record in settlement_claims:
        if record.transaction_time:
            # 认领到账日通常 = POS 交易日 + 1，所以对齐时减 1 天
            aligned_date = record.transaction_time - __import__('datetime').timedelta(days=1)
            claim_by_date.setdefault(aligned_date, Decimal("0.00"))
            claim_by_date[aligned_date] += record.amount

    # 辅助账待清算商户款项：取贷方金额，按凭证日期对齐（同样减 1 天匹配 POS 交易日）
    ledger_by_date: dict[date, Decimal] = {}
    for record in settlement_ledger:
        if record.entry_date and record.credit_amount > 0:
            aligned_date = record.entry_date - __import__('datetime').timedelta(days=1)
            ledger_by_date.setdefault(aligned_date, Decimal("0.00"))
            ledger_by_date[aligned_date] += record.credit_amount

    # 金额合计比较
    pos_total = sum(pos_by_date.values(), Decimal("0.00"))
    claim_total = sum(claim_by_date.values(), Decimal("0.00"))
    ledger_total = sum(ledger_by_date.values(), Decimal("0.00"))

    # 凭证列表银行存款侧到账（跨科目的POS到账，如记-182走100201）
    voucher_bank_total = Decimal("0.00")
    if bank_voucher_debits:
        voucher_bank_total = sum((e.debit_amount for e in bank_voucher_debits), Decimal("0.00"))
        # 综合到账 = 辅助账POS科目到账 + 凭证列表银行存款侧到账
        combined_ledger_total = ledger_total + voucher_bank_total
    else:
        combined_ledger_total = ledger_total

    total_diff = abs(pos_total - claim_total) + abs(pos_total - combined_ledger_total) + abs(claim_total - combined_ledger_total)

    # Counter 比较（日期对齐后）
    pos_counter = Counter(pos_by_date.values())
    claim_counter = Counter(claim_by_date.values())
    ledger_counter = Counter(ledger_by_date.values())

    settlement_ok = (
        total_diff <= Decimal("0.01")
        and pos_counter == claim_counter == ledger_counter
    )
    settlement_total = pos_total
    pos_settlement_total = pos_total
    claim_settlement_total = claim_total
    ledger_settlement_total = ledger_total

    fee_findings, pos_fee_total, ledger_fee_total = compute_fee_diff(pos_project_records, fee_ledger)

    # 凭证列表手续费补充：含保存态手续费凭证
    voucher_fee_total: Decimal | None = None
    if fee_voucher_entries:
        voucher_fee_total = sum(
            (e.debit_amount - e.credit_amount for e in fee_voucher_entries),
            Decimal("0.00"),
        ).quantize(MONEY)

    fee_ok = pos_fee_total == ledger_fee_total and not fee_findings
    if voucher_fee_total is not None and voucher_fee_total != pos_fee_total:
        fee_ok = False

    matches, unmatched_claims, unmatched_ledger = match_manual_claims_to_ledger(manual_claims, manual_debit_pool)
    matched_claim_rows = list(matches.keys())
    matched_ledger_row_set = set(matches.values())
    matched_ledger_records = [record for record in manual_debit_pool if record.row_no in matched_ledger_row_set]
    # 孤立凭证只统计POS科目(10120803)的未匹配借方，银行存款跨科目的不算（它们是对公/电汇收款）
    unmatched_ledger = [r for r in unmatched_ledger if r.account_code.startswith("10120803")]
    missing, review = match_unmatched_claims_to_pos(unmatched_claims, pos_project_records)

    analysis_path = build_analysis_workbook(
        root=root,
        project=project,
        pos_path=pos_path,
        ledger_path=ledger_path,
        claims_path=claims_path,
        missing=missing,
        review=review,
        unmatched_ledger=unmatched_ledger,
        settlement_ok=settlement_ok,
        settlement_total=settlement_total,
        fee_ok=fee_ok,
        fee_total_value=pos_fee_total,
        fee_findings=fee_findings,
        ledger_fee_total_value=ledger_fee_total,
        pos_settlement_total=pos_settlement_total,
        claim_settlement_total=claim_settlement_total,
        ledger_settlement_total=ledger_settlement_total,
        vouchers_path=vouchers_path,
        voucher_entries=voucher_entries,
        bank_voucher_debits=bank_voucher_debits,
        fee_voucher_entries=fee_voucher_entries,
        voucher_only_debits=voucher_only_debits,
        voucher_fee_total=voucher_fee_total,
        voucher_bank_total=voucher_bank_total,
    )
    pos_marked_path = annotate_pos_workbook(
        source_path=pos_path,
        missing=missing,
        review=review,
        settlement_ok=settlement_ok,
        settlement_total=settlement_total,
        fee_ok=fee_ok,
        fee_total_value=pos_fee_total,
    )
    claims_marked_path = annotate_claim_workbook(claims_path, missing, review, matched_claim_rows=matched_claim_rows)
    ledger_marked_path = annotate_ledger_workbook(
        source_path=ledger_path,
        missing=missing,
        review=review,
        settlement_ok=settlement_ok,
        settlement_total=settlement_total,
        fee_ok=fee_ok,
        fee_total_value=pos_fee_total,
        fee_rows=fee_ledger,
        matched_manual_rows=matched_ledger_records,
        settlement_ledger_rows=settlement_ledger,
        unmatched_ledger_rows=unmatched_ledger,
        fee_findings=fee_findings,
        ledger_fee_total_value=ledger_fee_total,
    )

    print(f"项目: {project}")
    print(f"POS台账: {pos_path.name}")
    print(f"辅助明细账: {ledger_path.name}")
    print(f"认领记录: {claims_path.name}")
    if vouchers_path:
        print(f"凭证列表(BIP): {vouchers_path.name}，{len(voucher_entries)} 条分录")
        if bank_voucher_debits:
            print(f"  跨科目POS到账(走银行存款): {len(bank_voucher_debits)} 笔, 合计 {voucher_bank_total}")
        if voucher_only_debits:
            print(f"  凭证列表有但辅助账无: {len(voucher_only_debits)} 条(含保存态/跨科目)")
    print(f"系统到账是否一致: {'是' if settlement_ok else '否'}")
    print(f"手续费是否一致: {'是' if fee_ok else '否'}"
          + (f" (POS={pos_fee_total} 辅助账={ledger_fee_total} 凭证列表={voucher_fee_total})" if voucher_fee_total is not None and not fee_ok else ""))
    print(f"确认缺失借方凭证: {len(missing)} 笔, 合计 {sum((item.amount for item in missing), Decimal('0.00'))}")
    print(f"待复核项目: {len(review)} 笔, 合计 {sum((item.amount for item in review), Decimal('0.00'))}")
    print(f"分析文件: {analysis_path}")
    print(f"POS标注文件: {pos_marked_path}")
    print(f"认领标注文件: {claims_marked_path}")
    print(f"辅助账标注文件: {ledger_marked_path}")


if __name__ == "__main__":
    main()
