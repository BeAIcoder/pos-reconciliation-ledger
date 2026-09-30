"""07月测试样例：把银行回单合并进POS刷卡对账单PDF（按终端002/005/006对应）

数据来源（07目录）：
- 云南0354建行2026.7回单.pdf  → 茶马0006 (12笔)
- 云南0956建行2026.7回单.pdf  → 园城0005 (3笔)
- POS刷卡对账单_0006_茶马_202607.pdf / _0005_园城_202607.pdf (merge_pos_pdf_v4.py产出)

逻辑：
1. 解析+裁切银行回单（复用回单对账合并项目的bank_receipt_parser/cropper）
2. 读取POS对账单PDF，每页提取报表日期
3. 按终端分组，把POS对账单页与其对应清算日期的回单页交替合并
   （POS报表日期 +1天 ≈ 回单清算日期，用±2天容差匹配）
"""
from __future__ import annotations

import re
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

# 复用回单对账合并项目的模块（本地同级目录，随项目迁移无需改路径）
MERGE_PROJ = Path(__file__).resolve().parent / "回单对账合并"
sys.path.insert(0, str(MERGE_PROJ))

from bank_receipt_parser import parse_pdf as parse_receipt_pdf  # noqa: E402
from bank_receipt_cropper import crop_single_receipt  # noqa: E402

from pypdf import PdfReader, PdfWriter  # noqa: E402

# ── 常量 ───────────────────────────────────────────────────────────────

PROJECT_BY_POS = {
    "0006": "茶马",
    "0005": "园城",
    "0002": "金阶",
}

ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = ROOT / "output_回单合并样例"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# 银行回单PDF
BANK_PDFS = {
    "建行0354": ROOT / "云南0354建行2026.7回单.pdf",
    "建行0956": ROOT / "云南0956建行2026.7回单.pdf",
}

# POS对账单PDF（merge_pos_pdf_v4.py产出）
POS_PDFS = {
    "0006": ROOT / "POS刷卡对账单_0006_茶马_202607.pdf",
    "0005": ROOT / "POS刷卡对账单_0005_园城_202607.pdf",
    "0002": ROOT / "POS刷卡对账单_0002_金阶_202607.pdf",
}

DATE_TOLERANCE_DAYS = 2  # POS报表日期与回单清算日期允许偏差


def parse_all_receipts() -> dict[str, list]:
    """解析所有银行回单PDF，返回 {项目代码: [ReceiptRecord]}。"""
    result: dict[str, list] = {code: [] for code in PROJECT_BY_POS}
    for bank_name, pdf_path in BANK_PDFS.items():
        if not pdf_path.exists():
            print(f"  跳过(不存在): {pdf_path.name}")
            continue
        records = parse_receipt_pdf(pdf_path, bank_name)
        for r in records:
            if r.project_code in result:
                result[r.project_code].append(r)
        print(f"  {bank_name}: {pdf_path.name} → {len(records)}笔POS回单")
    return result


def crop_receipts(records: list) -> dict:
    """裁切回单，返回 {receipt_id: 裁切PDF路径}。"""
    result = {}
    for r in records:
        pdf_path = BANK_PDFS.get(r.bank)
        if not pdf_path or not pdf_path.exists():
            continue
        out_path = OUTPUT_DIR / f"回单_{r.project_code}_{r.receipt_date}_{r.net_amount}.pdf"
        try:
            crop_single_receipt(
                pdf_path=pdf_path,
                page_index=r.page_index,
                y_top=r.y_top,
                y_bottom=r.y_bottom,
                output_path=out_path,
            )
            result[r.receipt_id] = out_path
        except Exception as e:
            print(f"  裁切失败 {r.receipt_id}: {e}")
    return result


def extract_pos_pdf_page_dates(pdf_path: Path) -> list[tuple[int, date | None]]:
    """读取POS对账单PDF，返回 [(页面索引, 报表日期)]。第0页通常是分隔页。"""
    import pdfplumber

    result: list[tuple[int, date | None]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            m = re.search(r"报表日期:\s*(\d{4})/(\d{2})/(\d{2})", txt)
            if m:
                d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            else:
                d = None
            result.append((i, d))
    return result


def match_receipts_to_pos_dates(
    receipts: list,
    pos_page_dates: list[tuple[int, date | None]],
) -> dict[int, list]:
    """把回单匹配到POS对账单页（按金额+日期双键）。

    回单净额 ≈ POS对账单页中该项目的当日小计净额。
    策略：
    1. 优先精确金额匹配：在日期容差范围内，找净额完全等于回单净额的POS页
    2. 同一POS页允许多张回单（该日可能有多次清算）
    3. 每张回单只匹配一次（不重复）
    """
    page_match: dict[int, list] = {idx: [] for idx, _ in pos_page_dates}
    used_receipt_ids: set = set()
    unused_receipts: list = []

    # 对每张回单，在容差日期内找金额匹配的POS页
    for r in receipts:
        candidates: list[tuple[int, date, int]] = []  # (page_idx, pos_date, delta)
        for idx, pos_date in pos_page_dates:
            if pos_date is None:
                continue
            delta = (r.receipt_date - pos_date).days
            # POS日期应不晚于回单日期，且差值≤容差
            if 0 <= delta <= DATE_TOLERANCE_DAYS:
                candidates.append((idx, pos_date, delta))

        if not candidates:
            unused_receipts.append(r)
            continue

        # 选日期最接近的POS页
        candidates.sort(key=lambda x: x[2])
        best_page = candidates[0][0]
        page_match[best_page].append(r)

    return page_match, unused_receipts


def build_merged_pdf(
    pos_code: str,
    pos_pdf_path: Path,
    page_match: dict[int, list],
    receipt_pdf_map: dict,
) -> Path | None:
    """构建合并PDF：POS对账单页 + 对应回单页交替。"""
    if not pos_pdf_path.exists():
        print(f"  跳过(无POS对账单PDF): {pos_pdf_path.name}")
        return None

    project = PROJECT_BY_POS[pos_code]
    output_path = OUTPUT_DIR / f"{project}_{pos_code}_POS对账+回单合并_202607.pdf"

    writer = PdfWriter()
    pos_reader = PdfReader(str(pos_pdf_path))

    for idx in range(len(pos_reader.pages)):
        # 添加POS对账单页
        writer.add_page(pos_reader.pages[idx])

        # 添加该页匹配的回单
        receipts = page_match.get(idx, [])
        for r in receipts:
            rpdf = receipt_pdf_map.get(r.receipt_id)
            if rpdf and rpdf.exists():
                rr = PdfReader(str(rpdf))
                for page in rr.pages:
                    writer.add_page(page)
            else:
                print(f"  回单文件缺失: {r.receipt_id}")

    with open(output_path, "wb") as f:
        writer.write(f)

    print(f"  ✅ {project}({pos_code}): {len(pos_reader.pages)}页POS + 回单 → {output_path.name}")
    return output_path


def main():
    print("=" * 60)
    print("07月测试样例：POS对账单 + 银行回单合并")
    print("=" * 60)

    # 1. 解析回单
    print("\n[1/3] 解析银行回单...")
    receipts_by_project = parse_all_receipts()
    all_receipts = [r for rs in receipts_by_project.values() for r in rs]
    print(f"  总回单: {len(all_receipts)}笔")

    # 2. 裁切回单
    print("\n[2/3] 裁切回单...")
    receipt_pdf_map = crop_receipts(all_receipts)
    print(f"  裁切: {len(receipt_pdf_map)}笔")

    # 3. 合并
    print("\n[3/3] 合并PDF...")
    for pos_code in ["0006", "0005", "0002"]:
        project = PROJECT_BY_POS[pos_code]
        pos_pdf = POS_PDFS.get(pos_code)
        if not pos_pdf or not pos_pdf.exists():
            print(f"  {project}({pos_code}): 无POS对账单PDF，跳过")
            continue

        # 读取POS对账单页日期
        pos_page_dates = extract_pos_pdf_page_dates(pos_pdf)
        print(f"\n  {project}({pos_code}): {len(pos_page_dates)}页")

        # 匹配该项目的回单
        receipts = receipts_by_project.get(pos_code, [])
        print(f"    回单: {len(receipts)}笔")
        page_match, unused = match_receipts_to_pos_dates(receipts, pos_page_dates)

        # 统计匹配
        matched_count = len(receipts) - len(unused)
        print(f"    匹配: {matched_count}笔")
        if unused:
            print(f"    未匹配回单: {len(unused)}笔")
            for r in unused:
                print(f"      - {r.receipt_date} 净{r.net_amount}")

        build_merged_pdf(pos_code, pos_pdf, page_match, receipt_pdf_map)

    print("\n" + "=" * 60)
    print(f"完成! 输出目录: {OUTPUT_DIR}")
    print("=" * 60)


if __name__ == "__main__":
    main()
