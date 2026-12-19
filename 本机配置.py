"""本机路径配置 —— 换电脑只需要改这个文件。

用法：
  1. 新电脑上装好 Python、Excel、百度网盘（或手动拷贝数据目录）
  2. 把下面 DATA_ROOT 改成新电脑上数据目录的实际位置
  3. 双击「环境自检.bat」确认全部通过即可

跨年说明：
  新年度（如2027年）数据目录建好后，改 YEAR_SUBDIR 末尾的年份即可。
  回单 PDF 文件名清单见下方"敏感项"说明（真实值在 本机配置.local.py）。

环境变量覆盖（可选）：
  设置环境变量 POS_DATA_ROOT 可临时覆盖 DATA_ROOT，方便测试。

敏感项（MERCHANT_ID / BANK_ACCOUNTS）—— 真实值禁止写在本文件：
  本文件入库 git。真实商户号与银行账户标识放在同目录的「本机配置.local.py」
  （已在 .gitignore 中忽略，不入库；config.py 读取时它覆盖本文件的同名变量）。
  没有 本机配置.local.py 时，回单对账合并/config.py 的 MERCHANT_ID 为空、
  BANK_ACCOUNTS 为空字典（脱敏占位），管线入口会报错提示配置。

  本机配置.local.py 示例（按实际替换尖括号内容）：
    MERCHANT_ID = "<15位POS收单商户号>"
    COMPANY_NAME = "<公司全称>"        # 回单分类合并判定收付款方用
    ACCOUNT_NUMBERS = {               # 回单分类合并用（按账户标签）
        "建行<尾号>": "<完整账号>", ...
    }
    BANK_ACCOUNTS = {
        "建行<账号尾号>": {          # 账户标签（会显示在匹配报告的"银行"列）
            "account_tail": "<账号尾号>",  # 自动发现用：回单文件名须含此 4 位尾号；
                                           #   可省略，缺省取账户标签末尾 4 位数字
            "pdf_files": [],          # 可选：显式回单 PDF 清单（相对 WORKSPACE_ROOT）；
                                      #   留空/缺省 = 自动发现（推荐，新增月份零配置）：
                                      #   扫描 WORKSPACE_ROOT 本级、WORKSPACE_ROOT/回单（递归）、
                                      #   YEAR_DIR 各月份目录（递归），按约定文件名
                                      #   云南<尾号>建行<期间>回单.pdf 识别并做回单页眉校验
            # 以下两项可省略，默认值见 config.DEFAULT_ACCOUNT_SETTINGS
            # "receipt_header": "中国建设银行单位客户专用回单",
            # "pos_purpose_keyword": "收单清算款",
        },
    }
  换电脑时把 本机配置.local.py 一并拷到新电脑同一位置即可（数据账户不变则无需改）。
"""
from __future__ import annotations

import os
from pathlib import Path

# ── 数据根目录：百度网盘同步的日常工作目录（换机只改这一行） ────────────
DATA_ROOT = Path(r"D:\2022.5.24起财务工作存档\BaiduSyncdisk\0x09收款认领")

# 年度数据子目录：月份文件夹（01/02/...）与回单对账合并工作副本所在位置
YEAR_SUBDIR = r"POS刷卡清单\01_刷卡对账单_按年份\2026年"

# ── 敏感项占位（真实值不要写在这里，写到 本机配置.local.py） ──────────────
MERCHANT_ID = ""
BANK_ACCOUNTS: dict = {}
# 回单分类合并用：公司全称 + 银行账号（键为账户标签，如 "建行0354"）
COMPANY_NAME = ""
ACCOUNT_NUMBERS: dict = {}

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
