"""回单对账合并项目配置。

敏感项外置（本文件入库 git，不含真实商户号与银行账户标识）：
  真实值由项目根目录的本机配置注入，沿用「本机配置.py」双源解析：
    1. 本机配置.py        —— 路径配置（DATA_ROOT / YEAR_DIR），可携带同名敏感项
    2. 本机配置.local.py  —— 敏感项覆盖文件（不入库，.gitignore 已忽略；同名变量优先）
  本地配置可提供的变量：
    MERCHANT_ID     POS 收单商户编号（15 位数字）
    BANK_ACCOUNTS   银行账户配置字典（键为账户标签，如 "建行<账号尾号>"）：
                    {
                        "<账户标签>": {
                            "account_tail": "<账号尾号>",   # 可选，自动发现用；缺省取账户标签末 4 位
                            "pdf_files": [...],             # 可选，显式回单 PDF 清单（相对 WORKSPACE_ROOT）
                                                            #   留空/缺省 = 自动发现（见文末常量）
                            "receipt_header": "...",        # 可选，默认见 DEFAULT_ACCOUNT_SETTINGS
                            "pos_purpose_keyword": "...",   # 可选，默认见 DEFAULT_ACCOUNT_SETTINGS
                        },
                    }
  缺省时 MERCHANT_ID 为空字符串、BANK_ACCOUNTS 为空字典（脱敏占位），
  SECRETS_CONFIGURED=False；管线入口会经 ensure_secrets_configured() 给出明确报错。
"""
from __future__ import annotations

import importlib.util
import re
from pathlib import Path

# 项目映射：POS终端编号后4位 → 项目名
PROJECT_BY_POS_CODE: dict[str, str] = {
    "0002": "金阶",
    "0005": "园城",
    "0006": "茶马",
}

# 银行账户公共属性默认值（非敏感；本地配置每个账户可单独覆盖）
DEFAULT_ACCOUNT_SETTINGS: dict[str, str] = {
    "receipt_header": "中国建设银行单位客户专用回单",
    "pos_purpose_keyword": "收单清算款",
}

# 正则模式
RECEIPT_HEADER_PATTERN = r"中国建设银行单位客户专用回单"
RECEIPT_NO_PATTERN = r"No[：:](\S+)"
DATE_PATTERN = r"(\d{4})年(\d{2})月(\d{2})日"
GROSS_AMOUNT_PATTERN = r"交易金额[：:]\s*￥([\d,.]+)"
FEE_AMOUNT_PATTERN = r"手续费[：:]\s*￥([\d,.]+)"
NET_AMOUNT_PATTERN = r"交易净计金额[：:]\s*￥([\d,.]+)"
TXN_COUNT_PATTERN = r"交易笔数[：:]\s*(\d+)\s*笔"

# POS文件日期提取（SHOP.<商户号>.20260525.zip → 20260525）
POS_FILE_DATE_PATTERN = r"\.(\d{8})\.zip"

# ── 回单 PDF 自动发现（账户 pdf_files 留空/缺省时启用，见 receipt_discovery.py）──
# 约定文件名：云南<账号尾号>建行<期间>回单....pdf
#   （如 云南<尾号>建行2026.10回单.pdf / 云南<尾号>建行2026.1-3回单.pdf /
#     云南<尾号>建行6.15-6.30回单(1).pdf；付款回单等非清算类文件名不匹配）
RECEIPT_FILE_NAME_PATTERN = (
    r"^云南(?P<tail>\d{4})建行(?:\d{4}\.)?\d{1,2}(?:\.\d{1,2})?"
    r"(?:[-~–]\d{1,2}(?:\.\d{1,2})?)?回单(?:\(\d+\))?\.pdf$"
)
# 文件名日期识别：云南<尾号>建行2026.10回单.pdf → (2026, 10)；2026.1-3 → (2026, 1)
RECEIPT_FILE_DATE_PATTERN = r"(?<!\d)(20\d{2})\.(\d{1,2})(?!\d)"
# 无年份的区间命名：6.15-6.30 → 取起始月 6
RECEIPT_FILE_MONTH_PATTERN = r"(?<!\d)(\d{1,2})\.(\d{1,2})\s*[-~–]\s*(\d{1,2})\.(\d{1,2})(?!\d)"

# 匹配参数
DATE_TOLERANCE_DAYS = 2
AMOUNT_TOLERANCE = 0.01

# 路径 —— 双源解析：
# 优先读上层「本机配置.py / 本机配置.local.py」（资产库部署形态，换机只改本机配置）；
# 找不到则按目录结构相对推算（网盘工作目录部署形态，行为与旧版完全一致）。
PROJECT_ROOT = Path(__file__).parent

_LOCAL_CONFIG_FILES = ("本机配置.py", "本机配置.local.py")
_LOCAL_CONFIG_KEYS = ("DATA_ROOT", "YEAR_DIR", "MERCHANT_ID", "BANK_ACCOUNTS")


def _load_module(path: Path):
    """按文件路径加载 Python 模块。"""
    mod_name = "pos_local_cfg_" + path.stem.replace(".", "_")
    spec = importlib.util.spec_from_file_location(mod_name, path)
    if spec is None or spec.loader is None:
        return None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)  # type: ignore[union-attr]
    return mod


def _load_local_config() -> dict:
    """读取 本机配置.py 与 本机配置.local.py（后者同名变量覆盖前者）。"""
    values: dict = {}
    for filename in _LOCAL_CONFIG_FILES:
        cfg_path = PROJECT_ROOT.parent / filename
        if not cfg_path.exists():
            continue
        mod = _load_module(cfg_path)
        if mod is None:
            continue
        for key in _LOCAL_CONFIG_KEYS:
            if hasattr(mod, key):
                values[key] = getattr(mod, key)
    return values


def _normalize_bank_accounts(raw: dict | None) -> dict[str, dict]:
    """补全每个账户的默认属性；忽略键为非空字符串以外的非法项。"""
    accounts: dict[str, dict] = {}
    for name, item in (raw or {}).items():
        if not isinstance(name, str) or not name or not isinstance(item, dict):
            continue
        merged: dict = dict(DEFAULT_ACCOUNT_SETTINGS)
        merged["pdf_files"] = []
        merged["account_tail"] = ""
        merged.update(item)
        merged["pdf_files"] = list(merged.get("pdf_files") or [])
        if not merged["account_tail"]:
            # 缺省从账户标签末尾 4 位数字推导（如 "建行0000" → "0000"）
            m = re.search(r"(\d{4})$", name)
            merged["account_tail"] = m.group(1) if m else str(merged["account_tail"] or "")
        accounts[name] = merged
    return accounts


_LOCAL_CFG = _load_local_config()

_DATA_ROOT = _LOCAL_CFG.get("DATA_ROOT")
_CFG_YEAR_DIR = _LOCAL_CFG.get("YEAR_DIR")

if _DATA_ROOT is not None and _CFG_YEAR_DIR is not None:
    # 资产库部署：路径来自 本机配置.py
    YEAR_DIR = _CFG_YEAR_DIR
    WORKSPACE_ROOT = _DATA_ROOT
else:
    # 网盘工作目录部署：沿用相对推算（2026年/回单对账合并/ → 上4层）
    YEAR_DIR = PROJECT_ROOT.parent  # 2026年/
    WORKSPACE_ROOT = YEAR_DIR.parent.parent.parent  # 0x09收款认领/

# 回单 PDF 自动发现约定目录（账户 pdf_files 留空/缺省时启用）：
#   (目录, 是否递归)；依次为 数据根目录本级（旧平铺布局）、回单归档目录（递归，含年份子目录）、
#   年度数据目录（递归，含各月份工作目录）
RECEIPT_AUTO_SEARCH_DIRS: tuple[tuple[Path, bool], ...] = (
    (WORKSPACE_ROOT, False),
    (WORKSPACE_ROOT / "回单", True),
    (YEAR_DIR, True),
)

# 商户编号（敏感项）：来自本机配置；未配置时为空字符串（脱敏占位）
MERCHANT_ID: str = str(_LOCAL_CFG.get("MERCHANT_ID") or "").strip()

# 银行账户配置（敏感项）：账户标签 → 配置项；未配置时为空字典（脱敏占位）
BANK_ACCOUNTS: dict[str, dict] = _normalize_bank_accounts(_LOCAL_CFG.get("BANK_ACCOUNTS"))

# 敏感项是否齐备（管线入口据此给出明确配置提示）
SECRETS_CONFIGURED: bool = bool(MERCHANT_ID) and bool(BANK_ACCOUNTS)

# 商户号 + 项目代码（POS编号后4位）提取；未配置商户号时用永不匹配的占位正则
PURPOSE_PROJECT_PATTERN = (
    rf"收单清算款{re.escape(MERCHANT_ID)}(\d{{4}})" if MERCHANT_ID else r"收单清算款(?!)"
)


def ensure_secrets_configured() -> None:
    """管线入口调用：本机敏感配置缺失时给出明确报错。"""
    if SECRETS_CONFIGURED:
        return
    raise RuntimeError(
        "缺少本机敏感配置（MERCHANT_ID / BANK_ACCOUNTS）。"
        "请在项目根目录创建 本机配置.local.py（不入库，.gitignore 已忽略），"
        "写入真实商户号与银行账户配置；格式说明见 本机配置.py 头部注释 与 换电脑迁移指南.md。"
    )


OUTPUT_DIR = PROJECT_ROOT / "output"
REPORTS_DIR = OUTPUT_DIR / "reports"
RECEIPTS_DIR = OUTPUT_DIR / "receipts"
MERGED_DIR = OUTPUT_DIR / "merged"

# POS对账单目录（按月份子目录）
POS_STATEMENTS_DIR = YEAR_DIR  # 2026年/01, 2026年/02, ...

# 确保输出目录存在
for d in (OUTPUT_DIR, REPORTS_DIR, RECEIPTS_DIR, MERGED_DIR):
    d.mkdir(parents=True, exist_ok=True)
