"""回单对账合并项目配置。"""
from __future__ import annotations

import importlib.util
from pathlib import Path

# 项目映射：POS终端编号后4位 → 项目名
PROJECT_BY_POS_CODE: dict[str, str] = {
    "0002": "金阶",
    "0005": "园城",
    "0006": "茶马",
}

# 商户编号
MERCHANT_ID = "105731065130066"

# 银行账户配置（建行0354=金阶/茶马清算，建行0956=园城清算）
BANK_ACCOUNTS: dict[str, dict] = {
    "建行0354": {
        "pdf_files": [
            "云南0354建行2026.1-3回单.pdf",
            "云南0354建行2026.4回单.pdf",
            "云南0354建行2026.5.1-6.15回单.pdf",
            "云南0354建行6.15-6.30回单(1).pdf",
        ],
        "receipt_header": "中国建设银行单位客户专用回单",
        "pos_purpose_keyword": "收单清算款",
    },
    "建行0956": {
        "pdf_files": [
            "云南0956建行2026.1-3回单.pdf",
            "云南0956建行2026.4回单.pdf",
            "云南0956建行2026.5.1-6.15回单.pdf",
        ],
        "receipt_header": "中国建设银行单位客户专用回单",
        "pos_purpose_keyword": "收单清算款",
    },
}

# 正则模式
RECEIPT_HEADER_PATTERN = r"中国建设银行单位客户专用回单"
RECEIPT_NO_PATTERN = r"No[：:](\S+)"
DATE_PATTERN = r"(\d{4})年(\d{2})月(\d{2})日"
GROSS_AMOUNT_PATTERN = r"交易金额[：:]\s*￥([\d,.]+)"
FEE_AMOUNT_PATTERN = r"手续费[：:]\s*￥([\d,.]+)"
NET_AMOUNT_PATTERN = r"交易净计金额[：:]\s*￥([\d,.]+)"
TXN_COUNT_PATTERN = r"交易笔数[：:]\s*(\d+)\s*笔"
PURPOSE_PROJECT_PATTERN = rf"收单清算款{MERCHANT_ID}(\d{{4}})"

# POS文件日期提取（SHOP.105731065130066.20260525.zip → 20260525）
POS_FILE_DATE_PATTERN = r"\.(\d{8})\.zip"

# 匹配参数
DATE_TOLERANCE_DAYS = 2
AMOUNT_TOLERANCE = 0.01

# 路径 —— 双源解析：
# 优先读上层「本机配置.py」（资产库部署形态，换机只改那一个文件）；
# 找不到则按目录结构相对推算（网盘工作目录部署形态，行为与旧版完全一致）。
PROJECT_ROOT = Path(__file__).parent


def _load_local_config() -> tuple[Path | None, Path | None]:
    """加载上层本机配置.py，返回 (DATA_ROOT, YEAR_DIR)；不存在则返回 (None, None)。"""
    local_cfg = PROJECT_ROOT.parent / "本机配置.py"
    if not local_cfg.exists():
        return None, None
    spec = importlib.util.spec_from_file_location("本机配置", local_cfg)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)  # type: ignore[union-attr]
    return mod.DATA_ROOT, mod.YEAR_DIR


_DATA_ROOT, _CFG_YEAR_DIR = _load_local_config()

if _DATA_ROOT is not None and _CFG_YEAR_DIR is not None:
    # 资产库部署：路径来自 本机配置.py
    YEAR_DIR = _CFG_YEAR_DIR
    WORKSPACE_ROOT = _DATA_ROOT
else:
    # 网盘工作目录部署：沿用相对推算（2026年/回单对账合并/ → 上4层）
    YEAR_DIR = PROJECT_ROOT.parent  # 2026年/
    WORKSPACE_ROOT = YEAR_DIR.parent.parent.parent  # 0x09收款认领/

OUTPUT_DIR = PROJECT_ROOT / "output"
REPORTS_DIR = OUTPUT_DIR / "reports"
RECEIPTS_DIR = OUTPUT_DIR / "receipts"
MERGED_DIR = OUTPUT_DIR / "merged"

# POS对账单目录（按月份子目录）
POS_STATEMENTS_DIR = YEAR_DIR  # 2026年/01, 2026年/02, ...

# 确保输出目录存在
for d in (OUTPUT_DIR, REPORTS_DIR, RECEIPTS_DIR, MERGED_DIR):
    d.mkdir(parents=True, exist_ok=True)
