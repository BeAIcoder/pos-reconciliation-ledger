from __future__ import annotations

import argparse
import io
import re
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


PROJECT_BY_POS = {
    "0006": "茶马",
    "0005": "园城",
    "0002": "金阶",
}

DETAIL_HEADER = "终端交易明细"
HEADER_LABEL = "终端号"
SUBTOTAL_LABEL = "终端小计"
POS_PATTERN = re.compile(r"#(\d{4})")


@dataclass
class TransactionRecord:
    project: str
    pos_code: str
    statement_year: int
    statement_month: int
    transaction_date: date
    amount: Decimal
    fee: Decimal
    settle_amount: Decimal
    terminal_no: str
    txn_type: str
    source_note: str
    note1: str
    note2: str
    order_no: str
    source_zip: str
    source_xlsx: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成 POS 项目台账 Excel")
    parser.add_argument(
        "--root",
        type=Path,
        default=Path.cwd(),
        help="账单根目录，默认当前目录",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="输出 Excel 路径，默认写到根目录下 POS项目台账_年份.xlsx",
    )
    return parser.parse_args()


def text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def decimal_value(value: object) -> Decimal:
    if value in (None, "", "-"):
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    raw = str(value).strip().replace(",", "")
    if raw in {"", "-"}:
        return Decimal("0")
    try:
        return Decimal(raw)
    except InvalidOperation as exc:
        raise ValueError(f"无法解析金额: {value!r}") from exc


def parse_date_value(value: object) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = text(value)
    if not raw:
        raise ValueError("缺少交易日期")
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"无法解析日期: {value!r}")


def row_has_value(row: tuple[object, ...], target: str) -> bool:
    return any(text(cell) == target for cell in row)


def find_pos_code(row: tuple[object, ...]) -> str | None:
    for cell in row:
        match = POS_PATTERN.search(text(cell))
        if match:
            return match.group(1)
    return None


def build_header_map(row: tuple[object, ...]) -> dict[str, int]:
    return {text(cell): index for index, cell in enumerate(row) if text(cell)}


def first_present(row: tuple[object, ...], indexes: list[int]) -> str:
    for index in indexes:
        if index < len(row):
            raw = text(row[index])
            if raw:
                return raw
    return ""


def normalized_note_value(value: object) -> str:
    raw = text(value)
    if raw in {"", "-", "--"}:
        return ""
    return raw


def combine_note_parts(*parts: str) -> str:
    merged: list[str] = []
    for part in parts:
        value = normalized_note_value(part)
        if value and value not in merged:
            merged.append(value)
    return " | ".join(merged)


def extract_statement_year_month_from_path(statement_path: Path) -> tuple[int, int]:
    month_match = re.search(r"(\d{1,2})", statement_path.parent.name)
    if not month_match:
        month_match = re.search(r"(\d{1,2})", statement_path.name)
    if not month_match:
        raise ValueError(f"无法从路径识别月份: {statement_path}")
    statement_month = int(month_match.group(1))
    if not 1 <= statement_month <= 12:
        raise ValueError(f"月份超出范围: {month_match.group(1)}  ({statement_path})")

    statement_year: int | None = None
    for parent in (statement_path, *statement_path.parents):
        year_match = re.search(r"(20\d{2})", parent.name)
        if year_match:
            statement_year = int(year_match.group(1))
            break
    if statement_year is None:
        raise ValueError(f"无法从路径识别年份: {statement_path}")

    return statement_year, statement_month


def build_records_for_group(
    pending_rows: list[tuple[object, ...]],
    header_map: dict[str, int],
    project: str,
    pos_code: str,
    statement_year: int,
    statement_month: int,
    source_zip: str | None,
    source_xlsx: str,
) -> list[TransactionRecord]:
    records: list[TransactionRecord] = []

    for row in pending_rows:
        transaction_date = parse_date_value(row[header_map["交易日期"]])
        amount = decimal_value(row[header_map["交易金额"]])
        fee = decimal_value(row[header_map["银行手续费"]]) if "银行手续费" in header_map else Decimal("0")
        settle_amount = decimal_value(row[header_map["划账金额"]]) if "划账金额" in header_map else amount - fee
        terminal_no = text(row[header_map["终端号"]]) if "终端号" in header_map else ""
        txn_type = text(row[header_map["交易类型"]]) if "交易类型" in header_map else ""
        note1 = normalized_note_value(row[header_map["备注1"]]) if "备注1" in header_map else ""
        note2 = normalized_note_value(row[header_map["备注2"]]) if "备注2" in header_map else ""
        order_no = normalized_note_value(row[header_map["订单号"]]) if "订单号" in header_map else ""
        source_note = combine_note_parts(note1, note2, order_no)

        records.append(
            TransactionRecord(
                project=project,
                pos_code=pos_code,
                statement_year=statement_year,
                statement_month=statement_month,
                transaction_date=transaction_date,
                amount=amount,
                fee=fee,
                settle_amount=settle_amount,
                terminal_no=terminal_no,
                txn_type=txn_type,
                source_note=source_note,
                note1=note1,
                note2=note2,
                order_no=order_no,
                source_zip=source_zip or "",
                source_xlsx=source_xlsx,
            )
        )

    return records


def build_records_for_workbook(
    workbook,
    statement_year: int,
    statement_month: int,
    source_zip: str | None,
    source_xlsx: str,
) -> list[TransactionRecord]:
    worksheet = workbook[workbook.sheetnames[0]]
    records: list[TransactionRecord] = []
    in_detail_section = False
    header_map: dict[str, int] | None = None
    pending_rows: list[tuple[object, ...]] = []

    for row in worksheet.iter_rows(values_only=True):
        if row_has_value(row, DETAIL_HEADER):
            in_detail_section = True
            header_map = None
            pending_rows = []
            continue

        if not in_detail_section:
            continue

        if row_has_value(row, HEADER_LABEL):
            header_map = build_header_map(row)
            pending_rows = []
            continue

        pos_code = find_pos_code(row)
        if pos_code and row_has_value(row, SUBTOTAL_LABEL):
            project = PROJECT_BY_POS.get(pos_code)
            if project and header_map:
                records.extend(
                    build_records_for_group(
                        pending_rows=pending_rows,
                        header_map=header_map,
                        project=project,
                        pos_code=pos_code,
                        statement_year=statement_year,
                        statement_month=statement_month,
                        source_zip=source_zip,
                        source_xlsx=source_xlsx,
                    )
                )
            pending_rows = []
            continue

        if not header_map:
            continue

        date_index = header_map.get("交易日期")
        amount_index = header_map.get("交易金额")
        if date_index is None or amount_index is None:
            continue
        if date_index >= len(row) or amount_index >= len(row):
            continue
        if text(row[date_index]) and text(row[amount_index]):
            pending_rows.append(row)

    return records


def parse_statement(zip_path: Path) -> list[TransactionRecord]:
    statement_year, statement_month = extract_statement_year_month_from_path(zip_path)
    with zipfile.ZipFile(zip_path) as archive:
        names = archive.namelist()
        if not names:
            return []
        xlsx_name = names[0]
        workbook_bytes = archive.read(xlsx_name)

    workbook = load_workbook(io.BytesIO(workbook_bytes), data_only=True)
    records = build_records_for_workbook(
        workbook,
        statement_year=statement_year,
        statement_month=statement_month,
        source_zip=zip_path.name,
        source_xlsx=xlsx_name,
    )
    workbook.close()
    return records


def parse_unzipped_statement(xlsx_path: Path) -> list[TransactionRecord]:
    statement_year, statement_month = extract_statement_year_month_from_path(xlsx_path)
    workbook = load_workbook(xlsx_path, data_only=True)
    records = build_records_for_workbook(
        workbook,
        statement_year=statement_year,
        statement_month=statement_month,
        source_zip=None,
        source_xlsx=xlsx_path.name,
    )
    workbook.close()
    return records


def collect_records(root: Path) -> list[TransactionRecord]:
    direct_zips = sorted(root.glob("*.zip"))
    nested_zips = sorted(root.glob("*/*.zip"))
    zip_files = direct_zips if direct_zips else nested_zips

    direct_xlsx = sorted(root.glob("*.xlsx"))
    nested_xlsx = sorted(root.glob("*/*.xlsx"))
    xlsx_files = direct_xlsx if direct_xlsx else nested_xlsx

    seen: set[str] = set()
    records: list[TransactionRecord] = []

    for zip_path in zip_files:
        records.extend(parse_statement(zip_path))
        seen.add(zip_path.name)

    for xlsx_path in xlsx_files:
        # 跳过 Excel 打开时生成的锁文件（~$开头）以及脚本自身产物
        if xlsx_path.name.startswith("~$"):
            continue
        if xlsx_path.name.startswith("POS项目台账_") or "_已标注" in xlsx_path.name or "差异分析" in xlsx_path.name:
            continue
        records.extend(parse_unzipped_statement(xlsx_path))
        seen.add(xlsx_path.name)

    if not records:
        raise SystemExit("未找到可解析的账单数据（zip 或 xlsx）。")

    print(f"已解析账单文件: {len(seen)} 份")
    return records


def aggregate_records(
    records: list[TransactionRecord],
) -> dict[str, list[dict[str, object]]]:
    grouped: dict[tuple[str, int, int, date], dict[str, object]] = {}

    for record in records:
        key = (
            record.project,
            record.statement_year,
            record.statement_month,
            record.transaction_date,
        )
        if key not in grouped:
            grouped[key] = {
                "project": record.project,
                "statement_year": record.statement_year,
                "statement_month": record.statement_month,
                "transaction_date": record.transaction_date,
                "amount": Decimal("0"),
                "fee": Decimal("0"),
                "settle_amount": Decimal("0"),
            }
        grouped[key]["amount"] += record.amount
        grouped[key]["fee"] += record.fee
        grouped[key]["settle_amount"] += record.settle_amount

    result: dict[str, list[dict[str, object]]] = {name: [] for name in PROJECT_BY_POS.values()}
    for item in grouped.values():
        result[item["project"]].append(item)

    for project in result:
        result[project].sort(
            key=lambda row: (
                row["statement_year"],
                row["statement_month"],
                row["transaction_date"],
            )
        )

    return result


def year_from_root(root: Path, records: list[TransactionRecord]) -> str:
    for candidate in (root, *root.parents):
        matched = re.search(r"(20\d{2})", candidate.name)
        if matched:
            return matched.group(1)
    if records:
        return str(records[0].statement_year)
    return datetime.now().strftime("%Y")


def create_workbook(
    aggregated: dict[str, list[dict[str, object]]],
    records: list[TransactionRecord],
    output_path: Path,
) -> Path:
    workbook = Workbook()
    workbook.calculation.calcMode = "auto"
    workbook.calculation.forceFullCalc = True
    workbook.calculation.fullCalcOnLoad = True
    ledger_sheet = workbook.active
    ledger_sheet.title = "项目台账"
    detail_sheet = workbook.create_sheet("原始明细")

    build_ledger_sheet(ledger_sheet, aggregated)
    build_detail_sheet(detail_sheet, records)

    return save_workbook_with_fallback(workbook, output_path)


def save_workbook_with_fallback(workbook: Workbook, output_path: Path) -> Path:
    try:
        workbook.save(output_path)
        return output_path
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback_path = output_path.with_name(f"{output_path.stem}_更新版_{timestamp}{output_path.suffix}")
        workbook.save(fallback_path)
        return fallback_path


def build_ledger_sheet(sheet, aggregated: dict[str, list[dict[str, object]]]) -> None:
    title_fill = PatternFill("solid", fgColor="FFF2CC")
    subtotal_fill = PatternFill("solid", fgColor="FFF200")
    header_fill = PatternFill("solid", fgColor="F2F2F2")
    thin = Side(style="thin", color="000000")
    border = Border(bottom=thin)
    title_font = Font(bold=True, size=12)
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    block_specs = {
        "茶马": 1,
        "园城": 8,
        "金阶": 15,
    }
    headers = ["统计年份", "统计月份", "交易日期", "交易金额", "手续费", "到账"]
    block_totals: dict[str, dict[str, int]] = {}

    for project, start_col in block_specs.items():
        end_col = start_col + len(headers) - 1
        sheet.merge_cells(
            start_row=1,
            start_column=start_col,
            end_row=1,
            end_column=end_col,
        )
        title_cell = sheet.cell(row=1, column=start_col)
        title_cell.value = project
        title_cell.font = title_font
        title_cell.fill = title_fill
        title_cell.alignment = center

        for offset, header in enumerate(headers):
            cell = sheet.cell(row=2, column=start_col + offset)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center
            cell.border = border

        project_rows = aggregated.get(project, [])
        data_start = 3
        current_row = data_start
        for item in project_rows:
            txn_date = item["transaction_date"]
            sheet.cell(row=current_row, column=start_col).value = item["statement_year"]
            sheet.cell(row=current_row, column=start_col + 1).value = item["statement_month"]
            sheet.cell(row=current_row, column=start_col + 2).value = txn_date
            sheet.cell(row=current_row, column=start_col + 3).value = float(item["amount"])
            sheet.cell(row=current_row, column=start_col + 4).value = float(item["fee"])
            sheet.cell(row=current_row, column=start_col + 5).value = float(item["settle_amount"])
            current_row += 1

        subtotal_row = max(current_row, data_start)
        sheet.cell(row=subtotal_row, column=start_col).value = "小计"
        sheet.cell(row=subtotal_row, column=start_col).font = header_font
        block_totals[project] = {
            "row": subtotal_row,
            "amount_col": start_col + 3,
            "fee_col": start_col + 4,
            "settle_col": start_col + 5,
        }
        for offset in range(len(headers)):
            cell = sheet.cell(row=subtotal_row, column=start_col + offset)
            cell.fill = subtotal_fill
            cell.border = border
        if current_row > data_start:
            amount_col = get_column_letter(start_col + 3)
            fee_col = get_column_letter(start_col + 4)
            settle_col = get_column_letter(start_col + 5)
            sheet.cell(row=subtotal_row, column=start_col + 3).value = f"=SUM({amount_col}{data_start}:{amount_col}{current_row - 1})"
            sheet.cell(row=subtotal_row, column=start_col + 4).value = f"=SUM({fee_col}{data_start}:{fee_col}{current_row - 1})"
            sheet.cell(row=subtotal_row, column=start_col + 5).value = f"=SUM({settle_col}{data_start}:{settle_col}{current_row - 1})"
        else:
            sheet.cell(row=subtotal_row, column=start_col + 3).value = 0
            sheet.cell(row=subtotal_row, column=start_col + 4).value = 0
            sheet.cell(row=subtotal_row, column=start_col + 5).value = 0

        for row_idx in range(data_start, subtotal_row + 1):
            sheet.cell(row=row_idx, column=start_col).alignment = center
            sheet.cell(row=row_idx, column=start_col + 1).alignment = center
            date_cell = sheet.cell(row=row_idx, column=start_col + 2)
            date_cell.alignment = center
            if isinstance(date_cell.value, date):
                date_cell.number_format = "yyyy.m.d"
            for amount_col in range(start_col + 3, start_col + 6):
                sheet.cell(row=row_idx, column=amount_col).number_format = "0.00"
                sheet.cell(row=row_idx, column=amount_col).alignment = right

        for col in range(start_col, end_col + 1):
            sheet.column_dimensions[get_column_letter(col)].width = 14

    summary_col = 23
    sheet.cell(row=1, column=summary_col).value = "汇总总额"
    sheet.cell(row=1, column=summary_col).font = title_font
    sheet.cell(row=1, column=summary_col).fill = title_fill
    sheet.cell(row=1, column=summary_col).alignment = center
    sheet.merge_cells(start_row=1, start_column=summary_col, end_row=1, end_column=summary_col + 3)

    summary_headers = ["项目", "交易金额", "手续费", "到账金额"]
    for offset, header in enumerate(summary_headers):
        cell = sheet.cell(row=2, column=summary_col + offset)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    summary_rows = {
        "茶马": 3,
        "园城": 4,
        "金阶": 5,
    }
    for project, row_idx in summary_rows.items():
        sheet.cell(row=row_idx, column=summary_col).value = project
        sheet.cell(row=row_idx, column=summary_col).font = header_font
        totals = block_totals[project]
        amount_ref = f"{get_column_letter(totals['amount_col'])}{totals['row']}"
        fee_ref = f"{get_column_letter(totals['fee_col'])}{totals['row']}"
        settle_ref = f"{get_column_letter(totals['settle_col'])}{totals['row']}"
        sheet.cell(row=row_idx, column=summary_col + 1).value = f"={amount_ref}"
        sheet.cell(row=row_idx, column=summary_col + 2).value = f"={fee_ref}"
        sheet.cell(row=row_idx, column=summary_col + 3).value = f"={settle_ref}"

    total_row = 6
    sheet.cell(row=total_row, column=summary_col).value = "总计"
    sheet.cell(row=total_row, column=summary_col).font = header_font
    sheet.cell(row=total_row, column=summary_col).fill = subtotal_fill
    for offset in range(1, 4):
        cell = sheet.cell(row=total_row, column=summary_col + offset)
        col_letter = get_column_letter(summary_col + offset)
        cell.value = f"=SUM({col_letter}3:{col_letter}5)"
        cell.fill = subtotal_fill
        cell.number_format = "0.00"
        cell.alignment = right
    for row_idx in range(3, 6):
        for offset in range(1, 4):
            sheet.cell(row=row_idx, column=summary_col + offset).number_format = "0.00"
            sheet.cell(row=row_idx, column=summary_col + offset).alignment = right

    for col in range(summary_col, summary_col + 4):
        sheet.column_dimensions[get_column_letter(col)].width = 14

    sheet.freeze_panes = "A2"


def build_detail_sheet(sheet, records: list[TransactionRecord]) -> None:
    headers = [
        "项目",
        "POS编号",
        "统计年份",
        "统计月份",
        "交易日期",
        "交易金额",
        "手续费",
        "到账金额",
        "终端号",
        "交易类型",
        "来源备注",
        "备注1",
        "备注2",
        "订单号",
        "来源压缩包",
        "来源Excel",
    ]

    header_fill = PatternFill("solid", fgColor="D9EAD3")
    header_font = Font(bold=True)

    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, record in enumerate(
        sorted(
            records,
            key=lambda item: (
                item.statement_year,
                item.statement_month,
                item.transaction_date,
                item.project,
                item.pos_code,
                item.amount,
            ),
        ),
        start=2,
    ):
        sheet.cell(row=row_idx, column=1).value = record.project
        sheet.cell(row=row_idx, column=2).value = record.pos_code
        sheet.cell(row=row_idx, column=3).value = record.statement_year
        sheet.cell(row=row_idx, column=4).value = record.statement_month
        sheet.cell(row=row_idx, column=5).value = record.transaction_date
        sheet.cell(row=row_idx, column=6).value = float(record.amount)
        sheet.cell(row=row_idx, column=7).value = float(record.fee)
        sheet.cell(row=row_idx, column=8).value = float(record.settle_amount)
        sheet.cell(row=row_idx, column=9).value = record.terminal_no
        sheet.cell(row=row_idx, column=10).value = record.txn_type
        sheet.cell(row=row_idx, column=11).value = record.source_note
        sheet.cell(row=row_idx, column=12).value = record.note1
        sheet.cell(row=row_idx, column=13).value = record.note2
        sheet.cell(row=row_idx, column=14).value = record.order_no
        sheet.cell(row=row_idx, column=15).value = record.source_zip
        sheet.cell(row=row_idx, column=16).value = record.source_xlsx

    for row in range(2, sheet.max_row + 1):
        sheet.cell(row=row, column=5).number_format = "yyyy-mm-dd"
        for col in (6, 7, 8):
            sheet.cell(row=row, column=col).number_format = "0.00"
        for col in (11, 12, 13, 14, 15, 16):
            sheet.cell(row=row, column=col).alignment = Alignment(vertical="top", wrap_text=True)

    widths = {
        1: 10,
        2: 10,
        3: 8,
        4: 8,
        5: 12,
        6: 12,
        7: 12,
        8: 12,
        9: 12,
        10: 14,
        11: 28,
        12: 24,
        13: 24,
        14: 24,
        15: 36,
        16: 42,
    }
    for col_idx, width in widths.items():
        sheet.column_dimensions[get_column_letter(col_idx)].width = width

    sheet.freeze_panes = "A2"


def main() -> None:
    args = parse_args()
    root = args.root.resolve()
    records = collect_records(root)
    if not records:
        raise SystemExit("未找到可解析的账单数据。")

    aggregated = aggregate_records(records)
    year = year_from_root(root, records)
    output_path = args.output or root / f"POS项目台账_{year}.xlsx"
    actual_output_path = create_workbook(aggregated=aggregated, records=records, output_path=output_path)

    project_summary = []
    for project in ("茶马", "园城", "金阶"):
        project_summary.append(f"{project}:{len(aggregated.get(project, []))}天")

    print(f"已生成: {actual_output_path}")
    if actual_output_path != output_path:
        print(f"注意: 原文件可能正在被 Excel 占用，已另存为更新版。目标文件是: {output_path}")
    print("项目汇总:", " / ".join(project_summary))
    print(f"原始明细笔数: {len(records)}")


if __name__ == "__main__":
    main()
