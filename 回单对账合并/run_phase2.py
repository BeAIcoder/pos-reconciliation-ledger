"""阶段2入口：裁切银行回单PDF为单笔PDF。

用法: python run_phase2.py
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from bank_receipt_parser import parse_all_banks
from bank_receipt_cropper import crop_receipts_from_records, verify_cropped_pdf
from config import WORKSPACE_ROOT, RECEIPTS_DIR


def main():
    print("=" * 60)
    print("阶段2：银行回单PDF物理裁切")
    print("=" * 60)

    # 1. 解析回单获取坐标（所有已配置银行）
    print("\n[1/3] 解析回单获取裁切坐标...")
    receipts = parse_all_banks(WORKSPACE_ROOT)
    print(f"  POS清算回单: {len(receipts)} 张")

    # 2. 批量裁切
    print("\n[2/3] 裁切回单...")
    receipt_pdf_map = crop_receipts_from_records(receipts, WORKSPACE_ROOT, RECEIPTS_DIR)
    print(f"  成功裁切: {len(receipt_pdf_map)} 张")
    print(f"  输出目录: {RECEIPTS_DIR}")

    # 3. 验证
    print("\n[3/3] 验证裁切结果...")
    verified = 0
    failed = []
    for receipt_id, pdf_path in receipt_pdf_map.items():
        if verify_cropped_pdf(pdf_path):
            verified += 1
        else:
            failed.append(receipt_id)

    print(f"  验证通过: {verified}/{len(receipt_pdf_map)}")
    if failed:
        print(f"  验证失败: {len(failed)} 张")
        for rid in failed[:5]:
            print(f"    - {rid}")

    print("\n" + "=" * 60)
    if not failed:
        print("阶段2完成 ✓ 所有回单裁切成功，可进入阶段3（合并PDF）")
    else:
        print(f"阶段2部分失败 ✗ {len(failed)} 张需检查")
    print("=" * 60)


if __name__ == "__main__":
    main()
