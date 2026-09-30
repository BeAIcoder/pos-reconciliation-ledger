"""POS对账单数据加载器：从zip/xlsx提取按项目分组的交易小计。

独立于现有generate_pos_ledger.py，用表头驱动解析，兼容不同列布局。
"""
from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import openpyxl

from config import (
    PROJECT_BY_POS_CODE,
    MERCHANT_ID,
    POS_FILE_DATE_PATTERN,
)


@dataclass
class PosSubtotal:
    """单个POS终端的一天交易小计。"""
    project_code: str         # POS编号后4位（0002/0005/0006）
    project_name: str         # 项目名（金阶/园城/茶马）
    statement_date: date      # 对账单报表日期（从文件名提取）
    gross_amount: Decimal     # 交易金额合计
    fee_amount: Decimal       # 手续费合计
    settle_amount: Decimal    # 划账金额合计
    txn_count: int            # 交易笔数
    source_file: str          # 来源文件名
    source_sheet: str         # 来源sheet名


POS_CODE_PATTERN = re.compile(r"#(\d{4})")
DETAIL_HEADER = "终端交易明细"
SUBTOTAL_LABEL = "终端小计"
COUNT_LABEL = "笔数"


def _parse_decimal(value) -> Decimal:
    if value is None or value == "" or value == "-":
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    cleaned = str(value).strip().replace(",", "")
    if cleaned in ("", "-"):
        return Decimal("0")
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return Decimal("0")


def _extract_date_from_filename(filename: str) -> date | None:
    m = re.search(POS_FILE_DATE_PATTERN, filename)
    if not m:
        m = re.search(r"\.(\d{8})\.", filename)
    if not m:
        return None
    raw = m.group(1)
    try:
        return datetime.strptime(raw, "%Y%m%d").date()
    except ValueError:
        return None


def _build_header_map(row: tuple) -> dict[str, int]:
    result = {}
    for i, cell in enumerate(row):
        if cell is not None and str(cell).strip():
            result[str(cell).strip()] = i
    return result


def _find_pos_code(row: tuple) -> str | None:
    for cell in row:
        if cell is None:
            continue
        m = POS_CODE_PATTERN.search(str(cell))
        if m:
            return m.group(1)
    return None


def _find_count_value(row: tuple, header_map: dict[str, int]) -> int:
    for i, cell in enumerate(row):
        if cell is not None and COUNT_LABEL in str(cell):
            for j in range(i + 1, len(row)):
                val = row[j]
                if val is not None and str(val).strip():
                    try:
                        return int(val)
                    except (ValueError, TypeError):
                        return 0
            return 0
    return 0


def parse_xlsx(xlsx_bytes: bytes, source_file: str, statement_date: date) -> list[PosSubtotal]:
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    ws = wb[wb.sheetnames[0]]
    source_sheet = wb.sheetnames[0]

    subtotals: list[PosSubtotal] = []
    in_detail = False
    header_map: dict[str, int] | None = None
    pending_pos_code: str | None = None

    for row in ws.iter_rows(values_only=True):
        row_text = [str(c).strip() if c else "" for c in row]

        if any(DETAIL_HEADER in t for t in row_text):
            in_detail = True
            header_map = None
            continue

        if not in_detail:
            continue

        if any(t == "终端号" for t in row_text):
            header_map = _build_header_map(row)
            continue

        pos_code = _find_pos_code(row)
        if pos_code:
            pending_pos_code = pos_code

        if any(SUBTOTAL_LABEL in t for t in row_text) and pending_pos_code:
            if not header_map:
                continue

            project_name = PROJECT_BY_POS_CODE.get(pending_pos_code, "未知")
            gross_idx = header_map.get("交易金额")
            fee_idx = header_map.get("银行手续费")
            settle_idx = header_map.get("划账金额")
            count = _find_count_value(row, header_map)

            subtotals.append(PosSubtotal(
                project_code=pending_pos_code,
                project_name=project_name,
                statement_date=statement_date,
                gross_amount=_parse_decimal(row[gross_idx] if gross_idx is not None and gross_idx < len(row) else None),
                fee_amount=_parse_decimal(row[fee_idx] if fee_idx is not None and fee_idx < len(row) else None),
                settle_amount=_parse_decimal(row[settle_idx] if settle_idx is not None and settle_idx < len(row) else None),
                txn_count=count,
                source_file=source_file,
                source_sheet=source_sheet,
            ))
            pending_pos_code = None

    return subtotals


def parse_zip(zip_path: Path) -> list[PosSubtotal]:
    statement_date = _extract_date_from_filename(zip_path.name)
    if statement_date is None:
        return []

    with zipfile.ZipFile(zip_path) as z:
        names = z.namelist()
        if not names:
            return []
        xlsx_bytes = z.read(names[0])

    return parse_xlsx(xlsx_bytes, zip_path.name, statement_date)


def _deduplicate_subtotals(subtotals: list[PosSubtotal]) -> list[PosSubtotal]:
    """去重：同一POS文件可能同时以zip和xlsx形式存在，按业务键去重。

    去重键：(project_code, statement_date, settle_amount, txn_count)
    保留第一个出现的（优先zip来源），丢弃后续重复。
    """
    seen: set[tuple[str, date, Decimal, int]] = set()
    result: list[PosSubtotal] = []
    for s in subtotals:
        key = (s.project_code, s.statement_date, s.settle_amount, s.txn_count)
        if key not in seen:
            seen.add(key)
            result.append(s)
    return result


def load_pos_subtotals(root_dir: Path) -> list[PosSubtotal]:
    """从目录加载所有POS对账单数据，自动去重。

    扫描root_dir及其子目录下的：
    - SHOP.*.zip（压缩的xlsx对账单）
    - SHOP.*.xlsx（已解压的xlsx对账单）

    同一POS文件可能同时以zip和xlsx形式存在，
    按(project_code, statement_date, settle_amount, txn_count)去重。
    """
    subtotals: list[PosSubtotal] = []

    for zip_path in sorted(root_dir.rglob("SHOP.*.zip")):
        subtotals.extend(parse_zip(zip_path))

    for xlsx_path in sorted(root_dir.rglob("SHOP.*.xlsx")):
        statement_date = _extract_date_from_filename(xlsx_path.name)
        if statement_date is None:
            continue
        with open(xlsx_path, "rb") as f:
            xlsx_bytes = f.read()
        subtotals.extend(parse_xlsx(xlsx_bytes, xlsx_path.name, statement_date))

    return _deduplicate_subtotals(subtotals)
