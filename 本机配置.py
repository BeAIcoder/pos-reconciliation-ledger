"""本机路径配置 —— 换电脑只需要改这个文件。

用法：
  1. 新电脑上装好 Python、Excel、百度网盘（或手动拷贝数据目录）
  2. 把下面 DATA_ROOT 改成新电脑上数据目录的实际位置
  3. 双击「环境自检.bat」确认全部通过即可

跨年说明：
  新年度（如2027年）数据目录建好后，改 YEAR_SUBDIR 末尾的年份即可。
  回单 PDF 文件名清单在 回单对账合并/config.py 的 BANK_ACCOUNTS 中维护。

环境变量覆盖（可选）：
  设置环境变量 POS_DATA_ROOT 可临时覆盖 DATA_ROOT，方便测试。
"""
from __future__ import annotations

import os
from pathlib import Path

# ── 数据根目录：百度网盘同步的日常工作目录（换机只改这一行） ────────────
DATA_ROOT = Path(r"D:\2022.5.24起财务工作存档\BaiduSyncdisk\0x09收款认领")

# 年度数据子目录：月份文件夹（01/02/...）与回单对账合并工作副本所在位置
YEAR_SUBDIR = r"POS刷卡清单\01_刷卡对账单_按年份\2026年"

# 环境变量覆盖
_env_root = os.environ.get("POS_DATA_ROOT")
if _env_root:
    DATA_ROOT = Path(_env_root)

# 推算出的年度数据目录（供 config.py 使用，勿手动改）
YEAR_DIR = DATA_ROOT / YEAR_SUBDIR


def as_dict() -> dict:
    """自检用：返回配置摘要。"""
    return {
        "DATA_ROOT": str(DATA_ROOT),
        "YEAR_SUBDIR": YEAR_SUBDIR,
        "YEAR_DIR": str(YEAR_DIR),
        "exists": DATA_ROOT.exists(),
        "year_dir_exists": (DATA_ROOT / YEAR_SUBDIR).exists(),
    }


if __name__ == "__main__":
    for k, v in as_dict().items():
        print(f"{k} = {v}")
