"""阶段1入口：解析回单+加载POS+匹配+生成报告。

用法: python run_phase1.py
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from bank_receipt_parser import parse_all_banks
from pos_data_loader import load_pos_subtotals
from receipt_pos_matcher import match_receipts_to_pos, compute_match_rate, write_match_report
from config import WORKSPACE_ROOT, YEAR_DIR, REPORTS_DIR, POS_STATEMENTS_DIR


def main():
    print("=" * 60)
    print("阶段1：回单解析 + POS匹配 + 可行性验证")
    print("=" * 60)

    # 1. 解析银行回单PDF（所有已配置账户，见 config.BANK_ACCOUNTS）
    print("\n[1/4] 解析银行回单PDF...")
    receipts = parse_all_banks(WORKSPACE_ROOT)
    print(f"  找到POS清算回单: {len(receipts)} 张")

    if not receipts:
        print("  错误: 未找到任何POS清算回单，请检查PDF路径")
        sys.exit(1)

    # 2. 加载POS对账单数据
    print("\n[2/4] 加载POS对账单数据...")
    pos_subtotals = load_pos_subtotals(POS_STATEMENTS_DIR)
    print(f"  加载POS终端小计: {len(pos_subtotals)} 条")

    if not pos_subtotals:
        print("  错误: 未加载到任何POS数据，请检查POS目录")
        sys.exit(1)

    # 3. 匹配
    print("\n[3/4] 执行匹配...")
    results = match_receipts_to_pos(receipts, pos_subtotals)
    rate = compute_match_rate(results)

    from receipt_pos_matcher import MatchStatus
    exact = sum(1 for r in results if r.status == MatchStatus.EXACT)
    disambig = sum(1 for r in results if r.status == MatchStatus.EXACT_AFTER_DISAMBIG)
    fuzzy = sum(1 for r in results if r.status == MatchStatus.FUZZY)
    ambiguous = sum(1 for r in results if r.status == MatchStatus.AMBIGUOUS)
    not_found = sum(1 for r in results if r.status == MatchStatus.NOT_FOUND)

    print(f"  精确匹配: {exact}")
    print(f"  消歧后匹配: {disambig}")
    print(f"  模糊匹配: {fuzzy}")
    print(f"  歧义: {ambiguous}")
    print(f"  未匹配: {not_found}")
    print(f"\n  ★ 匹配率: {rate:.1%} {'✓ 通过(≥95%)' if rate >= 0.95 else '✗ 未达标(<95%)'}")

    # 4. 生成报告
    print("\n[4/4] 生成对账报告...")
    report_path = REPORTS_DIR / "阶段1_对账报告.xlsx"
    write_match_report(results, pos_subtotals, report_path)
    print(f"  报告已保存: {report_path}")

    missed = [r for r in results if r.status in (MatchStatus.NOT_FOUND, MatchStatus.AMBIGUOUS)]
    if missed:
        print(f"\n  需人工复核: {len(missed)} 条")
        for r in missed:
            print(f"    - {r.receipt.receipt_date} {r.receipt.project_name} "
                  f"净额={r.receipt.net_amount} 笔数={r.receipt.txn_count} [{r.status.value}] {r.reason}")

    print("\n" + "=" * 60)
    if rate >= 0.95:
        print("阶段1验证通过 ✓ 可进入阶段2（物理裁切）")
    else:
        print("阶段1验证未通过 ✗ 请检查未匹配项后调整算法")
    print("=" * 60)


if __name__ == "__main__":
    main()
