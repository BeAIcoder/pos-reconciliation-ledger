"""银行回单分类合并工具（账期）。

把某个账期的银行回单按业务性质分成三类并各合并成一个 A4 PDF：

  1) 待清算：付款方为「待清算间联商户消费款户」/ 用途含「收单清算款」的 POS 清算回单。
     册内先给「POS 清算对账明细」，再按 3 联/页排清算回单。
  2) 纯支出：非待清算的付款回单（含工资、合同付款、报销、缴税、银行手续费）。
  3) 纯收入：非待清算的收款回单（含租金、燃气费、利息等）。

版式：A4；建行、平安 3 笔/页；中行 2 笔/页（按原回单比例缩放，不裁字）。

复用自 收款认领POS台账 现有资产的实现思路：
  - 页内多笔切分：回单对账合并/bank_receipt_parser.py 的「关键词 + Y 坐标」边界法
  - 单笔回单裁切：回单对账合并/bank_receipt_cropper.py 的 cropbox 思路（此处用 show_pdf_page clip）
  - POS 对账单解析：回单对账合并/pos_data_loader.py 的表头驱动解析
  - 回单↔POS 匹配：回单对账合并/receipt_pos_matcher.py 的多键组合匹配
  - 合并编排：回单对账合并/merge_pdf_builder.py

用法：
    python classify_merge_receipts.py --period 2026.09
    python classify_merge_receipts.py --period 2026.09 --start 2026-08-25 --end 2026-09-30
"""
from __future__ import annotations

import argparse
import io
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

import openpyxl
import pymupdf
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from zip_guard import ZipIntegrityError, verified_zip

PROJECT_ROOT = Path(__file__).resolve().parent.parent
_LOCAL_CONFIG_FILES = ("本机配置.py", "本机配置.local.py")
_LOCAL_CONFIG_KEYS = ("MERCHANT_ID", "COMPANY_NAME", "ACCOUNT_NUMBERS")


def _load_local_config() -> dict:
    """读取项目根目录本机配置（本机配置.local.py 同名变量覆盖 本机配置.py）。"""
    import importlib.util

    values: dict = {}
    for filename in _LOCAL_CONFIG_FILES:
        cfg_path = PROJECT_ROOT / filename
        if not cfg_path.exists():
            continue
        spec = importlib.util.spec_from_file_location(f"pos_local_cfg_{cfg_path.stem}", cfg_path)
        if spec is None or spec.loader is None:
            continue
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        for key in _LOCAL_CONFIG_KEYS:
            if hasattr(mod, key):
                values[key] = getattr(mod, key)
    return values


_LOCAL_CFG = _load_local_config()
COMPANY = str(_LOCAL_CFG.get("COMPANY_NAME") or "")
MERCHANT_ID = str(_LOCAL_CFG.get("MERCHANT_ID") or "")
ACCOUNT_NUMBERS: dict = dict(_LOCAL_CFG.get("ACCOUNT_NUMBERS") or {})
if not COMPANY or not MERCHANT_ID:
    raise RuntimeError(
        "缺少本机敏感配置（COMPANY_NAME / MERCHANT_ID）。"
        "请在项目根目录 本机配置.local.py 中配置（不入库）；格式见 本机配置.py 头部注释。"
    )
PURPOSE_PROJECT_PATTERN = (
    rf"收单清算款{re.escape(MERCHANT_ID)}(\d{{4}})" if MERCHANT_ID else r"收单清算款(?!)"
)
PROJECT_BY_CODE = {"0002": "金阶", "0005": "园城", "0006": "茶马"}

CCB_HEADER = "中国建设银行单位客户专用回单"
BOC_HEADERS = ["国内支付业务收款回单", "国内支付业务付款回单", "客户付费回单"]
PINGAN_HEADERS = ["收付款业务回单", "收费回单(付款通知)", "协定存款利息回单"]

CAT_CLEARING = "待清算"
CAT_EXPENSE = "纯支出"
CAT_INCOME = "纯收入"

# 册内银行顺序 & 每页联数
BANK_ORDER = ["建行0354", "建行0956", "中行", "平安5600", "平安8158"]
PAGE_CAPACITY = {"中行": 2}  # 其余默认 3

A4_W, A4_H = 595.28, 841.89
PAGE_MARGIN_X, PAGE_MARGIN_Y = 10.0, 12.0

DEFAULT_RECEIPT_DIR = Path(r"D:\2022.5.24起财务工作存档\BaiduSyncdisk\0x09收款认领\回单")
DEFAULT_POS_DIR = Path(
    r"D:\2022.5.24起财务工作存档\BaiduSyncdisk\0x09收款认领\POS刷卡清单\01_刷卡对账单_按年份"
)


# --------------------------------------------------------------------------
# 数据结构
# --------------------------------------------------------------------------
@dataclass
class Receipt:
    category: str
    bank: str
    kind: str
    rdate: date | None
    amount: Decimal
    payer: str
    payee: str
    purpose: str
    receipt_no: str
    source_pdf: str
    page: int
    clip: tuple[float, float, float, float]
    project: str = ""
    pos_date: date | None = None
    pos_count: int = 0
    pos_gross: Decimal = Decimal("0")
    pos_fee: Decimal = Decimal("0")
    pos_settle: Decimal = Decimal("0")
    pos_rows: list[dict] = field(default_factory=list)
    match_status: str = ""
    src_path: str = ""

    @property
    def counterparty(self) -> str:
        if self.category == CAT_INCOME:
            return self.payer or self.payee
        return self.payee or self.payer


@dataclass
class PosSubtotal:
    project_code: str
    statement_date: date
    gross: Decimal
    fee: Decimal
    settle: Decimal
    count: int
    source: str
    rows: list[dict]


# --------------------------------------------------------------------------
# 通用小工具
# --------------------------------------------------------------------------
def _dec(v) -> Decimal:
    if v is None or v == "" or v == "-":
        return Decimal("0")
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "")
    try:
        return Decimal(s)
    except InvalidOperation:
        return Decimal("0")


def _num(s: str) -> Decimal:
    return Decimal(s.replace(",", ""))


def _content_bottom(page: pymupdf.Page, top: float, bottom: float, pad: float = 2.0) -> float:
    """把下边界收到页内实际内容的最低点，避免末张回单下方拖出一大片空白。"""
    y1 = top
    for b in page.get_text("blocks"):
        if b[3] <= top or b[1] >= bottom:
            continue
        y1 = max(y1, b[3])
    for d in page.get_drawings():
        r = d["rect"]
        if r.y1 <= top or r.y0 >= bottom:
            continue
        y1 = max(y1, r.y1)
    for info in page.get_image_info():
        r = pymupdf.Rect(info["bbox"])
        if r.y1 <= top or r.y0 >= bottom:
            continue
        y1 = max(y1, r.y1)
    if y1 <= top:          # 没有可用内容，保守保持原边界
        return bottom
    return min(bottom, max(top + 40.0, y1 + pad))


def _find_blocks(page: pymupdf.Page, headers: list[str], bottom_gap: float = 10) -> list[tuple[float, float, str]]:
    """按关键词的 Y 坐标切分页内多张回单，返回 [(y0, y1, header)]。"""
    hits: list[tuple[float, str]] = []
    for h in headers:
        for r in page.search_for(h):
            hits.append((r.y0, h))
    hits.sort()
    out = []
    for i, (y0, h) in enumerate(hits):
        # 上边界多留 12pt 保证银行 logo/网点行完整；下边界留白避免带入下一张的边框
        top = max(0.0, y0 - 12)
        bottom = (hits[i + 1][0] - bottom_gap) if i + 1 < len(hits) else (page.rect.height - 4)
        bottom = min(page.rect.height, bottom)
        # 页内最后一张：按实际内容收边，避免把整页空白都带进版心
        if i + 1 == len(hits):
            bottom = _content_bottom(page, top, bottom)
        out.append((top, bottom, h))
    return out


def _amount_from_ccb(text: str) -> Decimal:
    for pat in (
        r"[（(]小写[）)]\s*[￥¥]\s*([\d,]+\.\d{2})",
        r"小写[（(]合计[）)]金额[：:]\s*[￥¥]\s*([\d,]+\.\d{2})",
    ):
        m = re.search(pat, text)
        if m:
            return _num(m.group(1))
    m = re.findall(r"[￥¥]\s*([\d,]+\.\d{2})", text)
    return _num(m[0]) if m else Decimal("0")


def _ccb_date(text: str) -> date | None:
    m = re.search(r"日\s*(\d{4})\s*(\d{2})\s*(\d{2})", text)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


# --------------------------------------------------------------------------
# 建行回单解析
# --------------------------------------------------------------------------
def parse_ccb(path: Path, bank: str) -> list[Receipt]:
    doc = pymupdf.open(path)
    recs: list[Receipt] = []

    for pno, page in enumerate(doc):
        blocks = _find_blocks(page, [CCB_HEADER])
        full = page.get_text()

        # 整页只有一张「电子缴税付款凭证」时没有专用回单表头
        if not blocks:
            if "电子缴税付款凭证" in full:
                payer = re.search(r"付款人全称[：:]\s*([^\n]+)", full)
                amt = _amount_from_ccb(full)
                d = _ccb_date(full)
                recs.append(Receipt(
                    category=CAT_EXPENSE, bank=bank, kind="电子缴税付款凭证",
                    rdate=d, amount=amt,
                    payer=payer.group(1).strip() if payer else COMPANY,
                    payee="国家金库", purpose="税款",
                    receipt_no=(re.search(r"凭证字号[：:]\s*(\d+)", full) or [None, ""])[1],
                    source_pdf=path.name, page=pno,
                    clip=(0, 0, page.rect.width, page.rect.height),
                ))
            continue

        for (y0, y1, _h) in blocks:
            clip = pymupdf.Rect(0, y0, page.rect.width, y1)
            t = page.get_text(clip=clip)
            if not t.strip():
                continue

            payer = re.search(r"付\s*款\s*人\s*全\s*称\s*\n?\s*([^\n]+)", t)
            payee = re.search(r"收\s*款\s*人\s*全\s*称\s*\n?\s*([^\n]+)", t)
            holder = re.search(r"户\s*名[：:]\s*([^\n]+)", t)
            payer_s = payer.group(1).strip().lstrip("：:　 ") if payer else ""
            payee_s = payee.group(1).strip().lstrip("：:　 ") if payee else ""
            purpose = re.search(r"用\s*途\s*\n?\s*(.+?)(?:\n交易笔数|\n打印柜员|\n$)", t, re.S)
            purpose_s = re.sub(r"\s+", "", purpose.group(1)) if purpose else ""
            purpose_s = re.split(
                r"交易日期|支付清算|业务类型|附言|实际收款人|汇款备注|收款人账号", purpose_s
            )[0][:30]
            proj = re.search(PURPOSE_PROJECT_PATTERN, t)
            if proj:
                purpose_s = f"收单清算款（{PROJECT_BY_CODE.get(proj.group(1), '未知')} {proj.group(1)}）"
            fee = re.search(r"手续费[：:]\s*[￥¥]([\d,]+\.\d{2})", t)
            net = re.search(r"交易净计金额[：:]\s*[￥¥]([\d,]+\.\d{2})", t)
            cnt = re.search(r"交易笔数[：:]\s*(\d+)\s*笔", t)
            no = re.search(r"No[：:]\s*(\d+)", t)

            is_clearing = ("待清算" in payer_s) or ("收单清算款" in t)
            if is_clearing:
                cat, kind = CAT_CLEARING, "收单清算回单"
            elif "活期利息" in t or ("利息" in t and "合计金额" in t):
                cat, kind = CAT_INCOME, "存款利息回单"
            elif "纳税人全称" in t or "缴款书交易流水号" in t:
                cat, kind = CAT_EXPENSE, "电子缴税付款凭证"
            elif "合计金额" in t and holder:
                cat, kind = CAT_EXPENSE, "收费回单"
            elif COMPANY in payer_s:
                cat, kind = CAT_EXPENSE, "付款回单"
            elif COMPANY in payee_s:
                cat, kind = CAT_INCOME, "收款回单"
            else:
                cat, kind = CAT_EXPENSE, "其他支出"

            if kind == "收费回单":
                payer_s, payee_s = COMPANY, "银行手续费"
            if kind == "存款利息回单":
                payer_s, payee_s = "银行利息", COMPANY
                purpose_s = purpose_s or "活期存款利息"
            if kind == "电子缴税付款凭证" and not payee_s:
                payee_s = "国家金库"

            recs.append(Receipt(
                category=cat, bank=bank, kind=kind,
                rdate=_ccb_date(t), amount=_amount_from_ccb(t),
                payer=payer_s, payee=payee_s,
                purpose=purpose_s or kind,
                receipt_no=no.group(1) if no else "",
                source_pdf=path.name, page=pno,
                clip=(0, y0, page.rect.width, y1),
                project=proj.group(1) if proj else "",
                pos_count=int(cnt.group(1)) if cnt else 0,
                pos_fee=_num(fee.group(1)) if fee else Decimal("0"),
                pos_settle=_num(net.group(1)) if net else Decimal("0"),
            ))
    doc.close()
    return recs


# --------------------------------------------------------------------------
# 中行回单解析
# --------------------------------------------------------------------------
def _boc_counterparty(text: str) -> str:
    """中行版式：账号行之后是户名（可能跨行），靠公司名反推对方户名。"""
    m = re.search(
        r"(?:付款人账号|收款人账号)[：:][^\n]*\n(?:收款人账号|付款人账号)[：:][^\n]*\n"
        r"([\s\S]*?)\n(?:收款人名称|付款人名称)[：:]",
        text,
    )
    if not m:
        m = re.search(r"付款人账号[：:][^\n]*\n([\s\S]*?)\n付款人名称[：:]", text)
    if not m:
        return ""
    raw = m.group(1).replace(COMPANY, "\n")
    parts = [re.sub(r"\s+", "", p) for p in raw.split("\n") if p.strip()]
    return "".join(parts).strip()


def parse_boc(path: Path, bank: str) -> list[Receipt]:
    doc = pymupdf.open(path)
    recs: list[Receipt] = []
    for pno, page in enumerate(doc):
        for (y0, y1, h) in _find_blocks(page, BOC_HEADERS, bottom_gap=16):
            clip = pymupdf.Rect(0, y0, page.rect.width, y1)
            t = page.get_text(clip=clip)
            if not t.strip():
                continue
            d = re.search(r"日期[：:]\s*(\d{4})年(\d{2})月(\d{2})日", t)
            amt = re.search(r"金额[：:]\s*CNY\s*([\d,]+\.?\d*)", t)
            other = _boc_counterparty(t)
            no = re.search(r"回单编号[：:]\s*(\d+)", t)

            if h == "国内支付业务收款回单":
                cat, kind, payer, payee = CAT_INCOME, "收款回单", other, COMPANY
            elif h == "国内支付业务付款回单":
                cat, kind, payer, payee = CAT_EXPENSE, "付款回单", COMPANY, other
            else:
                cat, kind, payer, payee = CAT_EXPENSE, "客户付费回单", COMPANY, "银行手续费"

            purpose = re.search(r"用\s*途[：:]\s*\n?([^\n]+)", t)
            pur_s = kind
            if purpose:
                pur = re.split(
                    r"附言|汇款备注|实收付款人|用户号|汇出行|业务类型|收款人账号|报文种类",
                    purpose.group(1),
                )[0]
                pur_s = re.sub(r"\s+", "", pur)[:30] or kind

            recs.append(Receipt(
                category=cat, bank=bank, kind=kind,
                rdate=date(int(d.group(1)), int(d.group(2)), int(d.group(3))) if d else None,
                amount=_num(amt.group(1)) if amt else Decimal("0"),
                payer=payer, payee=payee,
                purpose=pur_s,
                receipt_no=no.group(1) if no else "",
                source_pdf=path.name, page=pno,
                clip=(0, y0, page.rect.width, y1),
            ))
    doc.close()
    return recs


# --------------------------------------------------------------------------
# 平安回单解析
# --------------------------------------------------------------------------
def parse_pingan(path: Path, bank: str) -> list[Receipt]:
    doc = pymupdf.open(path)
    recs: list[Receipt] = []
    for pno, page in enumerate(doc):
        for (y0, y1, h) in _find_blocks(page, PINGAN_HEADERS, bottom_gap=10):
            clip = pymupdf.Rect(0, y0, page.rect.width, y1)
            t = page.get_text(clip=clip)
            if not t.strip():
                continue
            d = re.search(r"记账日期[：:]\s*\n?\s*(\d{4}-\d{2}-\d{2})", t)
            amt = re.search(r"小写[：:]\s*([\d,]+\.\d{2})", t)
            payer = re.search(r"付款人名称[：:]\s*\n?\s*([^\n]+)", t)
            payee = re.search(r"收款人名称[：:]\s*\n?\s*([^\n]+)", t)
            memo = re.search(r"备\s*注[：:]\s*([^\n]+)", t)
            no = re.search(r"回单号[：:]\s*(\d+)", t)
            payer_s = payer.group(1).strip() if payer else ""
            payee_s = payee.group(1).strip() if payee else ""

            if h == "协定存款利息回单":
                cat, kind = CAT_INCOME, "存款利息回单"
                payer_s, payee_s = "银行利息", COMPANY
            elif h == "收费回单(付款通知)":
                cat, kind = CAT_EXPENSE, "收费回单"
                payer_s, payee_s = COMPANY, "银行手续费"
            elif COMPANY in payer_s:
                cat, kind = CAT_EXPENSE, "付款回单"
            else:
                cat, kind = CAT_INCOME, "收款回单"

            recs.append(Receipt(
                category=cat, bank=bank, kind=kind,
                rdate=date.fromisoformat(d.group(1)) if d else None,
                amount=_num(amt.group(1)) if amt else Decimal("0"),
                payer=payer_s, payee=payee_s,
                purpose=(memo.group(1).strip()[:30] if memo else kind),
                receipt_no=no.group(1) if no else "",
                source_pdf=path.name, page=pno,
                clip=(0, y0, page.rect.width, y1),
            ))
    doc.close()
    return recs


# --------------------------------------------------------------------------
# POS 对账单解析（表头驱动，兼容 SHOP.*.zip / .xlsx）
# --------------------------------------------------------------------------
POS_CODE_RE = re.compile(r"#(\d{4})")


def parse_pos_xlsx(data: bytes, source: str, stmt_date: date) -> list[PosSubtotal]:
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    ws = wb[wb.sheetnames[0]]
    in_detail = False
    header: dict[str, int] = {}
    buffer: list[dict] = []
    subtotals: list[PosSubtotal] = []

    for row in ws.iter_rows(values_only=True):
        texts = [str(c).strip() if c is not None else "" for c in row]
        if any("终端交易明细" in t for t in texts):
            in_detail = True
            continue
        if not in_detail:
            continue
        if any(t == "终端号" for t in texts):
            header = {t: i for i, t in enumerate(texts) if t}
            continue
        if not header:
            continue

        code = None
        for c in row:
            if c is not None:
                m = POS_CODE_RE.search(str(c))
                if m:
                    code = m.group(1)
                    break

        if any("终端小计" in t for t in texts) and code:
            def cell(name: str):
                i = header.get(name)
                return row[i] if i is not None and i < len(row) else None

            count = 0
            for i, c in enumerate(row):
                if c is not None and "笔数" in str(c):
                    for j in range(i + 1, len(row)):
                        if row[j] not in (None, ""):
                            try:
                                count = int(row[j])
                            except (TypeError, ValueError):
                                count = 0
                            break
                    break

            subtotals.append(PosSubtotal(
                project_code=code,
                statement_date=stmt_date,
                gross=_dec(cell("交易金额")),
                fee=_dec(cell("银行手续费")),
                settle=_dec(cell("划账金额")),
                count=count,
                source=source,
                rows=buffer,
            ))
            buffer = []
            continue

        # 交易明细行：按表头取列，兼容不同列数的对账单版本
        def hcell(name: str):
            i = header.get(name)
            return row[i] if i is not None and i < len(row) else None

        tdate = hcell("交易日期")
        if tdate not in (None, "") and re.search(r"\d{4}[-/]\d{2}[-/]\d{2}", str(tdate)):
            buffer.append({
                "terminal": str(hcell("终端号") or "").strip(),
                "card": str(hcell("卡种") or "").strip(),
                "date": str(tdate)[:10],
                "time": str(hcell("交易时间") or "")[:8],
                "gross": str(hcell("交易金额") or ""),
                "fee": str(hcell("银行手续费") or ""),
                "settle": str(hcell("划账金额") or ""),
                "memo": str(hcell("备注1") or "").strip(),
            })
    return subtotals


def load_pos(pos_dirs: list[Path]) -> list[PosSubtotal]:
    out: list[PosSubtotal] = []
    seen: set[tuple] = set()
    for d in pos_dirs:
        if not d.exists():
            continue
        for zp in sorted(d.glob("SHOP.*.zip")):
            m = re.search(r"\.(\d{8})\.", zp.name)
            if not m:
                continue
            stmt = datetime.strptime(m.group(1), "%Y%m%d").date()
            with verified_zip(zp) as z:
                names = z.namelist()
                if not names:
                    continue
                data = z.read(names[0])
            for s in parse_pos_xlsx(data, zp.name, stmt):
                key = (s.project_code, s.statement_date, s.settle, s.count)
                if key not in seen:
                    seen.add(key)
                    out.append(s)
        for xp in sorted(d.glob("SHOP.*.xlsx")):
            m = re.search(r"\.(\d{8})\.", xp.name)
            if not m:
                continue
            stmt = datetime.strptime(m.group(1), "%Y%m%d").date()
            for s in parse_pos_xlsx(xp.read_bytes(), xp.name, stmt):
                key = (s.project_code, s.statement_date, s.settle, s.count)
                if key not in seen:
                    seen.add(key)
                    out.append(s)
    return out


def match_clearing(recs: list[Receipt], subs: list[PosSubtotal]) -> None:
    """待清算回单 ↔ POS 终端日小计：项目 + 金额 + 日期（回单日 ≥ 报表日，T+1 清算）。"""
    for r in recs:
        if r.category != CAT_CLEARING:
            continue
        target = r.pos_settle or r.amount
        cands = [
            s for s in subs
            if s.project_code == r.project
            and abs(s.settle - target) <= Decimal("0.01")
            and r.rdate and 0 <= (r.rdate - s.statement_date).days <= 3
        ]
        if len(cands) > 1:
            cands.sort(key=lambda s: (r.rdate - s.statement_date).days)
        if cands:
            s = cands[0]
            r.pos_date = s.statement_date
            r.pos_count = s.count
            r.pos_gross = s.gross
            r.pos_fee = s.fee
            r.pos_settle = s.settle
            r.pos_rows = s.rows
            r.match_status = "已匹配POS明细"
        else:
            r.match_status = "未匹配POS明细"


# --------------------------------------------------------------------------
# reportlab 组件：封面/目录、POS 对账明细
# --------------------------------------------------------------------------
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
FONT = "STSong-Light"


def build_front_matter(title: str, subtitle: str, summary: list[tuple[str, str]],
                       index_rows: list[list[str]]) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=18 * mm, rightMargin=18 * mm,
        topMargin=18 * mm, bottomMargin=16 * mm,
        title=title,
    )
    h1 = ParagraphStyle("h1", fontName=FONT, fontSize=18, leading=26, spaceAfter=6)
    h2 = ParagraphStyle("h2", fontName=FONT, fontSize=11, leading=18, textColor=colors.HexColor("#444444"))
    cell = ParagraphStyle("cell", fontName=FONT, fontSize=8, leading=10)
    head = ParagraphStyle("head", fontName=FONT, fontSize=8, leading=10, textColor=colors.white)

    story = [Paragraph(title, h1), Paragraph(subtitle, h2), Spacer(1, 8)]

    if summary:
        t = Table([[Paragraph(k, cell), Paragraph(v, cell)] for k, v in summary], colWidths=[45 * mm, 120 * mm])
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F2F5F9")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story += [t, Spacer(1, 10)]

    if index_rows:
        story.append(Paragraph("目录", ParagraphStyle("h3", fontName=FONT, fontSize=11, spaceAfter=4)))
        data = [[Paragraph(h, head) for h in ["序号", "日期", "银行", "分类/项目", "对方单位/摘要", "金额(元)", "页码"]]]
        for row in index_rows:
            data.append([Paragraph(str(c), cell) for c in row])
        tbl = Table(data, colWidths=[10 * mm, 18 * mm, 18 * mm, 24 * mm, 70 * mm, 24 * mm, 10 * mm], repeatRows=1)
        tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (5, 1), (5, -1), "RIGHT"),
            ("ALIGN", (6, 1), (6, -1), "CENTER"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(tbl)

    doc.build(story)
    return buf.getvalue()


def build_pos_section(records: list[Receipt]) -> bytes:
    """待清算册的 POS 对账明细：汇总表 + 逐笔流水。"""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=15 * mm, bottomMargin=12 * mm)
    h1 = ParagraphStyle("h1", fontName=FONT, fontSize=15, leading=22, spaceAfter=4)
    h3 = ParagraphStyle("h3", fontName=FONT, fontSize=10, leading=14, spaceBefore=6, spaceAfter=4)
    cell = ParagraphStyle("c", fontName=FONT, fontSize=7.2, leading=9)
    head = ParagraphStyle("h", fontName=FONT, fontSize=7.2, leading=9, textColor=colors.white)
    note = ParagraphStyle("n", fontName=FONT, fontSize=8, leading=12, textColor=colors.HexColor("#555555"))

    story = [
        Paragraph("POS 清算对账明细", h1),
        Paragraph(
            "清算回单按「项目代码 + 交易净额 + 日期（回单日 = POS 报表日 + 1）」匹配 POS 对账单；"
            "下表序号与后附回单页顺序一致。",
            note,
        ),
    ]

    data = [[Paragraph(h, head) for h in
             ["序号", "清算日", "项目", "POS报表日", "笔数", "交易金额", "手续费", "清算金额", "匹配"]]]
    for i, r in enumerate(records, 1):
        data.append([Paragraph(str(v), cell) for v in [
            i,
            r.rdate.strftime("%m-%d") if r.rdate else "",
            f"{PROJECT_BY_CODE.get(r.project, r.project)}{r.project}",
            r.pos_date.strftime("%m-%d") if r.pos_date else "",
            r.pos_count or "",
            f"{r.pos_gross:,.2f}" if r.pos_date else "",
            f"{r.pos_fee:,.2f}" if r.pos_date else "",
            f"{(r.pos_settle or r.amount):,.2f}",
            "✓" if r.pos_date else "未匹配",
        ]])
    t = Table(data, colWidths=[11 * mm, 16 * mm, 20 * mm, 20 * mm, 12 * mm, 26 * mm, 22 * mm, 26 * mm, 14 * mm],
              repeatRows=1)
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (4, 1), (7, -1), "RIGHT"),
        ("ALIGN", (8, 1), (8, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
    ]))
    story += [Spacer(1, 4), t]

    # 逐笔流水
    flow = [[Paragraph(h, head) for h in
             ["序", "项目", "交易日期", "时间", "卡种", "交易金额", "手续费", "划账金额", "备注"]]]
    for i, r in enumerate(records, 1):
        for row in r.pos_rows:
            flow.append([Paragraph(str(v), cell) for v in [
                i,
                PROJECT_BY_CODE.get(r.project, r.project),
                row.get("date", ""),
                row.get("time", ""),
                row.get("card", ""),
                row.get("gross", ""),
                row.get("fee", ""),
                row.get("settle", ""),
                (row.get("memo", "") or "")[:22],
            ]])
    if len(flow) > 1:
        story += [Paragraph("POS 交易流水", h3)]
        ft = Table(flow, colWidths=[8 * mm, 12 * mm, 20 * mm, 14 * mm, 24 * mm, 22 * mm, 18 * mm, 22 * mm, 45 * mm],
                   repeatRows=1)
        ft.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (5, 1), (7, -1), "RIGHT"),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        story.append(ft)

    doc.build(story)
    return buf.getvalue()


# --------------------------------------------------------------------------
# 合并（A4 多联排版）
# --------------------------------------------------------------------------
def _money(v: Decimal) -> str:
    return f"{v:,.2f}"


def _capacity(bank: str) -> int:
    return PAGE_CAPACITY.get(bank, 3)


def _needs_full_page(r: Receipt) -> bool:
    """横版大票（如 A3 电子缴税付款凭证）单独占一页，避免缩得看不清。"""
    w = r.clip[2] - r.clip[0]
    h = r.clip[3] - r.clip[1]
    return w > 700 or h > 500


def _balanced_sizes(n: int, cap: int) -> list[int]:
    """把 n 张回单均衡分到 ceil(n/cap) 页，避免末页只剩孤零零一张。"""
    if n <= 0:
        return []
    pages = -(-n // cap)
    base, rem = divmod(n, pages)
    return [base + (1 if i < rem else 0) for i in range(pages)]


def _group_chunks(records: list[Receipt], group_by_bank: bool = True) -> list[tuple[str, list[Receipt]]]:
    """按银行分组（或按传入顺序），再按每页联数切块；横版大票单独成页。"""
    chunks: list[tuple[str, list[Receipt]]] = []
    if group_by_bank:
        banks = [b for b in BANK_ORDER if any(r.bank == b for r in records)]
        banks += sorted({r.bank for r in records} - set(banks))
        groups = [(b, [r for r in records if r.bank == b]) for b in banks]
    else:
        groups = []
        for r in records:
            if groups and groups[-1][0] == r.bank:
                groups[-1][1].append(r)
            else:
                groups.append((r.bank, [r]))
    for bank, sub in groups:
        cap = _capacity(bank)
        buf: list[Receipt] = []
        for r in sub:
            if _needs_full_page(r):
                if buf:
                    chunks.append((bank, buf))
                    buf = []
                chunks.append((bank, [r]))
                continue
            buf.append(r)
        # 常规回单按均衡页数切块（3/3/3/2/2 优于 3/3/3/3/1）
        i = 0
        for size in _balanced_sizes(len(buf), cap):
            chunks.append((bank, buf[i:i + size]))
            i += size
    return chunks


def _place_chunk(page: pymupdf.Page, chunk: list[Receipt], src_cache: dict[str, pymupdf.Document],
                 source_dir: Path) -> None:
    """把同一页的多张回单按原比例纵向排布，宽度撑满版心。"""
    pw, ph = page.rect.width, page.rect.height
    avail_w = pw - 2 * PAGE_MARGIN_X
    avail_h = ph - 2 * PAGE_MARGIN_Y
    slot_h = avail_h / len(chunk)

    for i, r in enumerate(chunk):
        src = src_cache.get(r.source_pdf)
        if src is None:
            src = pymupdf.open(r.src_path or (source_dir / r.source_pdf))
            src_cache[r.source_pdf] = src
        x0, y0, x1, y1 = r.clip
        w, h = x1 - x0, y1 - y0
        scale = min(avail_w / w, (slot_h - 4) / h)
        tw, th = w * scale, h * scale
        x = (pw - tw) / 2
        y = PAGE_MARGIN_Y + i * slot_h + (slot_h - th) / 2
        page.show_pdf_page(pymupdf.Rect(x, y, x + tw, y + th), src, r.page,
                           clip=pymupdf.Rect(x0, y0, x1, y1))


def build_pdf(
    out_path: Path,
    title: str,
    subtitle: str,
    records: list[Receipt],
    source_dir: Path,
    extra_docs: list[bytes] | None = None,
    group_by_bank: bool = True,
) -> None:
    extra_docs = extra_docs or []
    chunks = _group_chunks(records, group_by_bank)
    ordered = [r for _b, chunk in chunks for r in chunk]

    # 每笔记录所在页码（内容页从 prefix+1 开始）
    rec_page: dict[int, int] = {}
    for idx, (_bank, chunk) in enumerate(chunks):
        for r in chunk:
            rec_page[id(r)] = idx + 1  # 先记相对页序，稍后加前缀

    total = sum((r.amount for r in records), Decimal("0"))
    summary = [
        ("所属期间", subtitle),
        ("单据笔数", f"{len(records)} 笔"),
        ("金额合计", f"￥{_money(total)}"),
        ("版式", "A4｜建行/平安 3 联/页，中行 2 联/页"),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]

    index_rows: list[list[str]] = []
    for i, r in enumerate(ordered, 1):
        if r.category == CAT_CLEARING:
            proj = PROJECT_BY_CODE.get(r.project, r.project)
            tag = f"待清算｜{proj}"
            party = "待清算间联商户消费款户"
            memo = f"{proj}收单清算款"
        else:
            tag = r.kind
            party = r.counterparty or ""
            memo = r.purpose or r.kind
        index_rows.append([
            i,
            r.rdate.strftime("%m-%d") if r.rdate else "",
            r.bank,
            tag,
            f"{party}｜{memo}" if memo else party,
            _money(r.amount),
            "",  # 页码稍后回填
        ])

    # 先确定前置页数：封面/目录 + 附加明细
    extra_pages = 0
    for b in extra_docs:
        d = pymupdf.open("pdf", b)
        extra_pages += d.page_count
        d.close()

    front_bytes = build_front_matter(title, subtitle, summary, index_rows)
    front = pymupdf.open("pdf", front_bytes)
    front_pages = front.page_count
    front.close()

    prefix = front_pages + extra_pages
    for row, r in zip(index_rows, ordered):
        row[6] = rec_page[id(r)] + prefix

    # 页码位数变化可能让目录换页，再校正一次
    front_bytes = build_front_matter(title, subtitle, summary, index_rows)
    front = pymupdf.open("pdf", front_bytes)
    if front.page_count != front_pages:
        prefix = front.page_count + extra_pages
        for row, r in zip(index_rows, ordered):
            row[6] = rec_page[id(r)] + prefix
        front.close()
        front = pymupdf.open("pdf", build_front_matter(title, subtitle, summary, index_rows))

    out = pymupdf.open()
    out.insert_pdf(front)
    front.close()
    for b in extra_docs:
        d = pymupdf.open("pdf", b)
        out.insert_pdf(d)
        d.close()

    src_cache: dict[str, pymupdf.Document] = {}
    for _bank, chunk in chunks:
        if len(chunk) == 1 and _needs_full_page(chunk[0]):
            page = out.new_page(width=A4_H, height=A4_W)  # 横版大票用 A4 横向
        else:
            page = out.new_page(width=A4_W, height=A4_H)
        _place_chunk(page, chunk, src_cache, source_dir)

    out.save(out_path, garbage=3, deflate=True)
    out.close()
    for d in src_cache.values():
        d.close()


# --------------------------------------------------------------------------
# 报表
# --------------------------------------------------------------------------
def write_report(recs: list[Receipt], out_path: Path, period: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分类明细"
    headers = ["序号", "分类", "银行", "回单类型", "日期", "金额(元)", "付款人", "收款人",
               "用途/摘要", "项目", "回单号", "来源PDF", "页码", "POS报表日", "POS笔数", "配对状态"]
    fill = PatternFill("solid", fgColor="2F5597")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = fill
        cell.font = Font(bold=True, color="FFFFFF")
    colors_map = {CAT_CLEARING: "FFF2CC", CAT_EXPENSE: "FCE4D6", CAT_INCOME: "E2EFDA"}
    for i, r in enumerate(recs, 2):
        vals = [i - 1, r.category, r.bank, r.kind,
                r.rdate.strftime("%Y-%m-%d") if r.rdate else "",
                float(r.amount), r.payer, r.payee, r.purpose,
                PROJECT_BY_CODE.get(r.project, r.project),
                r.receipt_no, r.source_pdf, r.page + 1,
                r.pos_date.strftime("%Y-%m-%d") if r.pos_date else "",
                r.pos_count or "", r.match_status]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.fill = PatternFill("solid", fgColor=colors_map[r.category])
            cell.alignment = Alignment(vertical="center", wrap_text=(c in (8, 9)))
    widths = [6, 9, 10, 16, 11, 13, 24, 24, 30, 8, 9, 28, 6, 11, 8, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("分类汇总")
    ws2.append(["分类", "笔数", "金额合计(元)"])
    for c in range(1, 4):
        ws2.cell(row=1, column=c).fill = fill
        ws2.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
    for cat in (CAT_CLEARING, CAT_EXPENSE, CAT_INCOME):
        sub = [r for r in recs if r.category == cat]
        ws2.append([cat, len(sub), float(sum((r.amount for r in sub), Decimal("0")))])
    ws2.append(["合计", len(recs), float(sum((r.amount for r in recs), Decimal("0")))])
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, min_col=2, max_col=3):
        for cell in row:
            if isinstance(cell.value, float):
                cell.number_format = "#,##0.00"
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 10
    ws2.column_dimensions["C"].width = 18
    wb.save(out_path)


# --------------------------------------------------------------------------
# 文件发现
# --------------------------------------------------------------------------
def _file_month_range(name: str) -> tuple[int, int] | None:
    """从文件名解析月份范围，如 2026.5.1-6.15 → (5,6)，2026.9 → (9,9)。"""
    m = re.search(r"(\d{4})\.(\d{1,2})(?:\.\d{1,2})?(?:\s*[-–]\s*(\d{1,2}))?", name)
    if m:
        a = int(m.group(2))
        b = int(m.group(3)) if m.group(3) else a
        return (min(a, b), max(a, b))
    m = re.search(r"(\d{1,2})\.\d{1,2}-(\d{1,2})\.\d{1,2}", name)
    if m:
        return (min(int(m.group(1)), int(m.group(2))), max(int(m.group(1)), int(m.group(2))))
    return None


def discover_pdfs(receipt_dir: Path, months: set[int]) -> list[Path]:
    out = []
    for f in sorted(receipt_dir.glob("*回单.pdf")):
        if "对账单" in f.name or "待清算刷卡回单" in f.name:
            continue
        mr = _file_month_range(f.name)
        if mr and months & set(range(mr[0], mr[1] + 1)):
            out.append(f)
    return out


def discover_pingan_zips(receipt_dir: Path, start: date, end: date) -> list[Path]:
    out = []
    for f in sorted(receipt_dir.glob("15000*.zip")):
        m = re.search(r"_(\d{8})-(\d{8})_", f.name)
        if not m:
            continue
        s = datetime.strptime(m.group(1), "%Y%m%d").date()
        e = datetime.strptime(m.group(2), "%Y%m%d").date()
        if s <= end and e >= start:
            out.append(f)
    return out


def bank_of(name: str) -> str:
    if "0354" in name:
        return "建行0354"
    if "0956" in name:
        return "建行0956"
    if "中行" in name:
        return "中行"
    if ACCOUNT_NUMBERS.get("平安5600") and ACCOUNT_NUMBERS["平安5600"] in name:
        return "平安5600"
    if ACCOUNT_NUMBERS.get("平安8158") and ACCOUNT_NUMBERS["平安8158"] in name:
        return "平安8158"
    if "平安" in name:
        return "平安"
    return "其他"


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--period", default="2026.09", help="账期，如 2026.09；默认起始日为上月 25 日")
    ap.add_argument("--start", default="", help="起始日期 YYYY-MM-DD，默认 period 上月 25 日")
    ap.add_argument("--end", default="", help="结束日期 YYYY-MM-DD，默认 period 当月最后一天")
    ap.add_argument("--receipt-dir", default=str(DEFAULT_RECEIPT_DIR))
    ap.add_argument("--pos-root", default=str(DEFAULT_POS_DIR))
    ap.add_argument("--output-dir", default="")
    args = ap.parse_args()

    y, m = (int(x) for x in args.period.split("."))
    if args.start:
        start = date.fromisoformat(args.start)
    else:
        py, pm = (y - 1, 12) if m == 1 else (y, m - 1)
        start = date(py, pm, 25)
    if args.end:
        end = date.fromisoformat(args.end)
    else:
        ny, nm = (y + 1, 1) if m == 12 else (y, m + 1)
        end = date(ny, nm, 1) - timedelta(days=1)

    receipt_dir = Path(args.receipt_dir)
    pos_root = Path(args.pos_root)
    if args.output_dir:
        out_dir = Path(args.output_dir)
    else:
        # 沿用既有目录命名习惯（2026.9分类合并，月份不补零）；若补零版本已存在则复用之
        cand = [receipt_dir / f"{y}.{m}分类合并", receipt_dir / f"{y}.{m:02d}分类合并"]
        out_dir = next((p for p in cand if p.exists()), cand[0])
    out_dir.mkdir(parents=True, exist_ok=True)

    months = {start.month, end.month}
    pdfs = discover_pdfs(receipt_dir, months)
    zips = discover_pingan_zips(receipt_dir, start, end)
    if not pdfs and not zips:
        print(f"[!] {receipt_dir} 下未找到 {start}~{end} 的回单")
        return 1

    recs: list[Receipt] = []
    src_dir = out_dir / "_src"
    src_dir.mkdir(exist_ok=True)
    for f in pdfs:
        bank = bank_of(f.name)
        if "建行" in bank:
            recs.extend(parse_ccb(f, bank))
        elif bank == "中行":
            recs.extend(parse_boc(f, bank))
        elif "平安" in bank:
            recs.extend(parse_pingan(f, bank))
        print(f"[+] {f.name}")

    try:
        for z in zips:
            bank = bank_of(z.name)
            with verified_zip(z) as zf:
                for n in zf.namelist():
                    if not n.lower().endswith(".pdf"):
                        continue
                    p = src_dir / f"{z.stem}_{Path(n).name}"
                    p.write_bytes(zf.read(n))
                    for rec in parse_pingan(p, bank):
                        rec.src_path = str(p)
                        recs.append(rec)
            print(f"[+] {z.name} → {bank}")
    except ZipIntegrityError as e:
        print(f"[!] {e}")
        shutil.rmtree(src_dir, ignore_errors=True)
        return 1

    # 账期过滤 + 去重
    recs = [r for r in recs if r.rdate and start <= r.rdate <= end]
    seen: set[tuple] = set()
    uniq: list[Receipt] = []
    for r in recs:
        key = (r.bank, r.receipt_no, r.rdate, r.amount, r.kind)
        if key in seen:
            continue
        seen.add(key)
        uniq.append(r)
    recs = uniq
    if not recs:
        print(f"[!] {start}~{end} 未解析出任何回单，已中止（未覆盖 {out_dir}）")
        shutil.rmtree(src_dir, ignore_errors=True)
        return 1

    # POS 对账单：账期上月、当月、次月（覆盖跨月清算）
    pos_dirs = []
    for yy, mm in ((start.year, start.month - 1), (start.year, start.month),
                   (end.year, end.month), (end.year, end.month + 1)):
        if mm == 0:
            yy, mm = yy - 1, 12
        if mm == 13:
            yy, mm = yy + 1, 1
        d = pos_root / f"{yy}年" / f"{mm:02d}"
        if d not in pos_dirs:
            pos_dirs.append(d)
    try:
        subs = load_pos(pos_dirs)
    except ZipIntegrityError as e:
        print(f"[!] {e}")
        shutil.rmtree(src_dir, ignore_errors=True)
        return 1
    print(f"[+] POS 终端日小计: {len(subs)} 条（{', '.join(p.name for p in pos_dirs if p.exists())}）")

    match_clearing(recs, subs)

    # 三册统一「账户 → 日期」装订：同账户内日期连续，页面基本页页排满；
    # 待清算册据此与前置 POS 对账明细的序号严格对齐。
    def _bank_rank(r: Receipt) -> int:
        return BANK_ORDER.index(r.bank) if r.bank in BANK_ORDER else len(BANK_ORDER)

    clearing = sorted([r for r in recs if r.category == CAT_CLEARING],
                      key=lambda r: (_bank_rank(r), r.rdate or date.min, r.project))
    expense = sorted([r for r in recs if r.category == CAT_EXPENSE],
                     key=lambda r: (_bank_rank(r), r.rdate or date.min))
    income = sorted([r for r in recs if r.category == CAT_INCOME],
                    key=lambda r: (_bank_rank(r), r.rdate or date.min))

    period_cn = f"{start:%Y.%m.%d} ~ {end:%Y.%m.%d}"
    outputs = [
        ("01_待清算_POS对账+清算回单", clearing, "一、待清算（POS 清算回单）"),
        ("02_纯支出回单", expense, "二、纯支出（非待清算付款回单）"),
        ("03_纯收入回单", income, "三、纯收入（非待清算收款回单）"),
    ]
    for stem, group, title in outputs:
        if not group:
            continue
        path = out_dir / f"{stem}_{y}.{m:02d}.pdf"
        is_clearing = group is clearing and bool(clearing)
        extra = [build_pos_section(clearing)] if is_clearing else []
        # 待清算册前置 POS 对账明细，其序号即回单页序；收支册无前置页
        build_pdf(path, title, f"{period_cn}　共 {len(group)} 笔", group, receipt_dir, extra,
                  group_by_bank=True)
        print(f"[+] 生成 {path.name}（{len(group)} 笔）")

    report = out_dir / f"回单分类明细_{y}.{m:02d}.xlsx"
    order = {CAT_CLEARING: 0, CAT_EXPENSE: 1, CAT_INCOME: 2}
    write_report(sorted(recs, key=lambda r: (order.get(r.category, 9), r.rdate or date.min)), report, args.period)
    print(f"[+] 生成 {report.name}")

    matched = sum(1 for r in clearing if r.match_status == "已匹配POS明细")
    print("\n===== 汇总 =====")
    for cat, grp in (("待清算", clearing), ("纯支出", expense), ("纯收入", income)):
        print(f"{cat}: {len(grp)} 笔  ￥{sum((r.amount for r in grp), Decimal('0')):,.2f}")
    print(f"待清算中已匹配 POS 明细: {matched}/{len(clearing)}")

    # 平安 zip 解出的中间 PDF 已嵌入成品，清掉保持输出目录干净
    shutil.rmtree(src_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
