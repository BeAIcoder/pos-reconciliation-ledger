"""阶段3入口：关联合并，生成最终项目分组PDF。

用法: python run_phase3.py
前置: 阶段1(匹配结果) + 阶段2(裁切回单) 已完成
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from bank_receipt_parser import parse_all_banks
from pos_data_loader import load_pos_subtotals
from receipt_pos_matcher import match_receipts_to_pos, MatchStatus
from bank_receipt_cropper import crop_receipts_from_records
from merge_pdf_builder import build_all_project_pdfs
from pos_pdf_generator import generate_all_pos_pdfs, POS_PDF_DIR
from config import WORKSPACE_ROOT, POS_STATEMENTS_DIR, RECEIPTS_DIR, MERGED_DIR, YEAR_DIR


def main():
    print("=" * 60)
    print("阶段3：关联合并PDF")
    print("=" * 60)

    # 1. 重新解析+匹配（确保数据一致）
    print("\n[1/5] 解析回单+POS数据...")
    receipts = parse_all_banks(WORKSPACE_ROOT)
    pos_subtotals = load_pos_subtotals(POS_STATEMENTS_DIR)
    print(f"  回单: {len(receipts)} 张, POS小计: {len(pos_subtotals)} 条")

    print("\n[2/5] 执行匹配...")
    results = match_receipts_to_pos(receipts, pos_subtotals)
    matched = [r for r in results if r.status in (MatchStatus.EXACT, MatchStatus.EXACT_AFTER_DISAMBIG, MatchStatus.FUZZY)]
    print(f"  匹配成功: {len(matched)}/{len(results)}")

    # 3. 裁切回单（复用阶段2逻辑）
    print("\n[3/5] 裁切匹配的回单...")
    matched_receipts = [r.receipt for r in matched]
    receipt_pdf_map = crop_receipts_from_records(matched_receipts, WORKSPACE_ROOT, RECEIPTS_DIR)
    print(f"  裁切完成: {len(receipt_pdf_map)} 张")

    # 4. 生成按日POS对账单PDF
    print("\n[4/5] 生成按日POS对账单PDF...")
    pos_pdf_map = generate_all_pos_pdfs(POS_STATEMENTS_DIR, POS_PDF_DIR)
    print(f"  生成POS PDF: {len(pos_pdf_map)} 份")
    pos_pdf_dir = POS_PDF_DIR if pos_pdf_map else MERGED_DIR

    # 5. 构建合并PDF
    print("\n[5/5] 构建项目合并PDF...")
    output_paths = build_all_project_pdfs(results, pos_pdf_dir, receipt_pdf_map)

    print("\n" + "=" * 60)
    print("阶段3完成 ✓ 最终合并PDF:")
    for p in output_paths:
        print(f"  {p}")
    print("=" * 60)


if __name__ == "__main__":
    main()
