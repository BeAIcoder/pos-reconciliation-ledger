"""银行回单按账户归档（收入 / 支出 / 利息与手续费 三类分册）。

与 classify_merge_receipts.py 的区别：
  - 不按「待清算 / 纯支出 / 纯收入」分册，改为**按银行账号独立成册**，并区分收入与支出；
  - 每页固定槽位（建行 / 平安 3 笔、中行 2 笔），不足时保留空槽位，不拉伸、不均衡分页；
  - 银行利息、银行手续费单独抽出，合并为独立的「利息与手续费」册（建行+平安 3 联/页、中行 2 联/页）；
  - 每页页眉标注：银行、账号、收支类型、本页笔数与金额、全册笔数、页码；
  - 生成总目录册（含回单与对账单的双向核对结果）。

用法：
    python classify_by_account.py --period 2026.10
    python classify_by_account.py --period 2026.10 --out "D:\\...\\2026.10分类合并"
"""
from __future__ import annotations

import argparse
import io
import re
import shutil
import sys
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pymupdf
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

from zip_guard import ZipIntegrityError, verified_zip

import classify_merge_receipts as base
from classify_merge_receipts import Receipt

COMPANY = base.COMPANY
RD_DEFAULT = base.DEFAULT_RECEIPT_DIR
A4_W, A4_H = 595.28, 841.89

# 页眉字体
FONT_FILE = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"

MONTH_CN = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五", 6: "六", 7: "七", 8: "八", 9: "九", 10: "十",
            11: "十一", 12: "十二"}

# 账户档案：顺序即归档顺序
# 项目归属：顶层按项目分目录，项目内再按账号 + 收支类型分册
PROJECTS = [
    dict(code="01", name="茶马花街"),
    dict(code="02", name="融城园城"),
    dict(code="03", name="融城金阶"),
    dict(code="04", name="曲靖项目（云南区）"),
]
PROJ_NAME = {p["code"]: p["name"] for p in PROJECTS}
PROJ_ORDER = {p["code"]: i for i, p in enumerate(PROJECTS)}

ACCOUNTS = [
    dict(key="建行0354", proj="01", bank="中国建设银行", branch="昆明兴关支行",
         acct="",
         cap=3, family="建行",
         rec="云南0354建行{p}回单.pdf", rec_kw=["0354", "回单"],
         stmt="云南0354建行{p}银行对账单.ofd", stmt_kw=["0354", "对账单"]),
    dict(key="建行0956", proj="02", bank="中国建设银行", branch="昆明兴关支行",
         acct="",
         cap=3, family="建行",
         rec="云南0956建行{p}回单.pdf", rec_kw=["0956", "回单"],
         stmt="云南0956建行{p}银行对账单.ofd", stmt_kw=["0956", "对账单"]),
    # 平安回单不在月度 PDF 里，而是按日期的 15000*.zip 包，见 load_receipts()
    dict(key="平安5600", proj="01", bank="平安银行", branch="深圳分行营业部",
         acct="",
         cap=3, family="平安", rec="", rec_kw=[],
         stmt="云南5600平安{p}银行对账单.pdf", stmt_kw=["5600", "对账单"]),
    dict(key="平安8158", proj="04", bank="平安银行", branch="深圳分行营业部",
         acct="",
         cap=3, family="平安", rec="", rec_kw=[],
         stmt="云南8158平安{p}银行对账单.pdf", stmt_kw=["8158", "对账单"]),
    dict(key="中行5971", proj="03", bank="中国银行", branch="昆明市盘龙支行营业部",
         acct="",
         cap=2, family="中行",
         rec="云南中行{p}回单.pdf", rec_kw=["中行", "回单"],
         stmt="云南中行{p}银行对账单.pdf", stmt_kw=["中行", "对账单"]),
]

# 账号（敏感项，不写在本文件）：由项目根目录本机配置注入
#   本机配置.local.py 的 ACCOUNT_NUMBERS = {"建行0354": "...", "平安5600": "...", ...}
PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _load_account_numbers() -> dict:
    """读取项目根目录本机配置里的 ACCOUNT_NUMBERS（.local.py 同名变量覆盖 .py）。"""
    import importlib.util

    numbers: dict = {}
    for filename in ("本机配置.py", "本机配置.local.py"):
        cfg_path = PROJECT_ROOT / filename
        if not cfg_path.exists():
            continue
        spec = importlib.util.spec_from_file_location(f"pos_local_cfg_{cfg_path.stem}", cfg_path)
        if spec is None or spec.loader is None:
            continue
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        raw = getattr(mod, "ACCOUNT_NUMBERS", None)
        if isinstance(raw, dict):
            numbers.update({str(k): str(v) for k, v in raw.items()})
    return numbers


_ACCOUNT_NUMBERS = _load_account_numbers()
for _acct_cfg in ACCOUNTS:
    _acct_cfg["acct"] = _ACCOUNT_NUMBERS.get(_acct_cfg["key"], _acct_cfg.get("acct", ""))

# 项目内账号顺序（茶马花街：建行在前、平安在后）
ACCOUNTS.sort(key=lambda a: (PROJ_ORDER[a["proj"]], a["key"].startswith("平安"), a["key"]))
ACC = {a["key"]: a for a in ACCOUNTS}
BANK_SHORT = {"中国建设银行": "建行", "平安银行": "平安", "中国银行": "中行"}
CN_NO = "一二三四五六七八九十"

FEE_KINDS = {"收费回单", "客户付费回单"}


def is_internal(r) -> bool:
    """判定跨账户内部资金调拨（摘要含「资金划拨」，收付双方均为本公司）。"""
    return "资金划拨" in (r.purpose or "")
F_CN = pymupdf.Font(fontfile=FONT_FILE) if Path(FONT_FILE).exists() else pymupdf.Font("china-s")


# --------------------------------------------------------------------------
# 读取回单
# --------------------------------------------------------------------------
def period_tags(period: str) -> list[str]:
    """账期的可接受写法：2026.10 / 2026.010 / 2026年10月 / 202610。"""
    y, m = (int(x) for x in period.split("."))
    return [f"{y}.{m}", f"{y}.{m:02d}", f"{y}年{m}月", f"{y}{m:02d}", f"{y}-{m:02d}"]


def resolve_input(dirpath: Path, tpl: str, period: str,
                  kws: list[str] | None = None,
                  exts: tuple[str, ...] = (".pdf",)) -> Path | None:
    """按账期还原输入文件名；精确名不命中时按关键词模糊匹配。

    换月不用改脚本：模板里的 {p} 会替换成 "2026.11"。文件命名有偏差时退化为
    「账号尾号 + 回单/对账单」关键词匹配，但**优先取文件名带本月标识的那份**，
    避免把上个月的文件误当成当期（带月份的都没有时才退回最新修改的一份并告警）。
    """
    if not tpl:
        return None
    cand = dirpath / tpl.format(p=period)
    if cand.exists():
        return cand
    if not dirpath.exists():
        return None
    hits = [f for f in dirpath.iterdir()
            if f.is_file() and f.suffix.lower() in exts
            and all(k in f.name for k in (kws or []))]
    if not hits:
        return None
    tags = period_tags(period)
    dated = [f for f in hits if any(t in f.name for t in tags)]
    if not dated:
        print(f"[!] 未找到含账期 {period} 的「{'/'.join(kws or [])}」文件，"
              f"候选：{'、'.join(f.name for f in hits[:3])}，按缺失处理")
        return None
    dated.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    return dated[0]


def pingan_zips(receipt_dir: Path, start: date, end: date) -> list[Path]:
    """平安回单是 15000*.zip 按日期区间打包，取与账期有交集的那几个。"""
    out: list[Path] = []
    for z in sorted(receipt_dir.glob("15000*.zip")):
        m = re.search(r"_(\d{8})-(\d{8})_", z.name)
        if not m:
            continue
        s = datetime.strptime(m.group(1), "%Y%m%d").date()
        e = datetime.strptime(m.group(2), "%Y%m%d").date()
        if s <= end and e >= start:
            out.append(z)
    return out


def load_receipts(receipt_dir: Path, start: date, end: date, tmp_dir: Path,
                  period: str = "") -> list[Receipt]:
    period = period or f"{start.year}.{start.month:02d}"
    recs: list[Receipt] = []
    for a in ACCOUNTS:
        bank = a["key"]
        p = resolve_input(receipt_dir, a.get("rec", ""), period,
                          a.get("rec_kw"), (".pdf",))
        if p is None:
            continue
        parser = base.parse_ccb if a["family"] == "建行" else base.parse_boc
        got = parser(p, bank)
        # 中行页面一页两张，最后一张的下边界被 _content_bottom 收得过紧，
        # 会切掉「回单验证码/打印时间/打印次数」两行，这里补足 16pt。
        if ACC[bank]["family"] == "中行" and got:
            _d = pymupdf.open(p)
            ph = _d[0].rect.height
            _d.close()
            got.sort(key=lambda r: (r.page, r.clip[1]))
            from itertools import groupby
            for _pno, _grp in groupby(got, key=lambda r: r.page):
                g = list(_grp)
                for i, r in enumerate(g):
                    x0, y0, x1, y1 = r.clip
                    limit = (g[i + 1].clip[1] - 6) if i + 1 < len(g) else (ph - 2)
                    r.clip = (x0, y0, x1, min(limit, y1 + 16))
        recs.extend(got)

    for z in pingan_zips(receipt_dir, start, end):
        bank = base.bank_of(z.name)
        if bank not in ACC:
            continue
        with verified_zip(z) as zf:
            for n in zf.namelist():
                if not n.lower().endswith(".pdf"):
                    continue
                q = tmp_dir / Path(n).name
                q.write_bytes(zf.read(n))
                for r in base.parse_pingan(q, bank):
                    r.src_path = str(q)
                    recs.append(r)

    recs = [r for r in recs if r.rdate and start <= r.rdate <= end]
    seen, uniq = set(), []
    for r in recs:
        k = (r.bank, r.receipt_no, r.rdate, r.amount, r.kind)
        if k in seen:
            continue
        seen.add(k)
        uniq.append(r)
    return uniq


def classify(r: Receipt) -> str:
    """income / expense / fee / interest"""
    if "利息" in r.kind:
        return "interest"
    if r.kind in FEE_KINDS:
        return "fee"
    # POS 收单清算款是到账收入，与普通收款同册
    if r.category in (base.CAT_INCOME, base.CAT_CLEARING):
        return "income"
    return "expense"


# --------------------------------------------------------------------------
# 对账单解析（用于核对）
# --------------------------------------------------------------------------
def ccb_statement(ofd: Path) -> list[tuple[str, Decimal, Decimal]]:
    z = verified_zip(ofd)
    pages = sorted(n for n in z.namelist() if re.match(r"Doc_0/Pages/Page_\d+/Content\.xml$", n))
    txt = []
    for n in pages:
        txt += re.findall(r"<ofd:TextCode[^>]*>([^<]*)</ofd:TextCode>", z.read(n).decode("utf-8"))
    s = "".join(txt)
    idx = [m.start() for m in re.finditer(r"2026\d{4}", s)]
    rows = []
    for i, st in enumerate(idx):
        seg = s[st: idx[i + 1] if i + 1 < len(idx) else len(s)]
        m = re.search(r"(?<![\d.])([\d,]+\.\d{2})([\d,]+\.\d{2})([借贷])([\d,]+\.\d{2})", seg)
        if not m:
            continue
        dr = Decimal(m.group(1).replace(",", ""))
        cr = Decimal(m.group(2).replace(",", ""))
        # 收单清算行的借方列被「待清算商户款项+账号尾数」粘连（如 5309450390.00），
        # 金额数量级明显异常且贷方有额时按纯贷方行处理
        if cr > 0 and dr > Decimal("10000000"):
            dr = Decimal("0")
        rows.append((seg[:8], dr, cr))
    return rows


def pingan_statement(pdf: Path) -> list[tuple[str, Decimal, Decimal]]:
    d = pymupdf.open(pdf)
    t = "\n".join(p.get_text() for p in d)
    d.close()
    flat = t.replace("\n", "|")
    out = []
    for m in re.finditer(r"\|(\d{1,3})\|(2026\d{4})\|([+-][\d,]+\.\d{2})\|", flat):
        v = Decimal(m.group(3).replace(",", ""))
        out.append((m.group(2), -v if v < 0 else Decimal("0"), v if v > 0 else Decimal("0")))
    return out


def boc_statement(pdf: Path) -> list[tuple[str, Decimal, Decimal]]:
    d = pymupdf.open(pdf)
    out = []
    for page in d:
        for line in page.get_text().splitlines():
            m = re.match(r"\s*\|\s*(\d+)\s*\|\s*(\d{6})\|", line)
            if not m:
                continue
            cols = line.split("|")
            def cell(i):
                v = cols[i].strip() if i < len(cols) else ""
                v = v.replace(",", "")
                return Decimal(v) if re.fullmatch(r"-?\d+(\.\d+)?", v) else Decimal("0")
            out.append((m.group(2), cell(7), cell(8)))
    d.close()
    return out


def reconcile(recs: list[Receipt], stmt_rows: list[tuple[str, Decimal, Decimal]]) -> dict:
    inc = [r for r in recs if classify(r) in ("income", "interest")]
    exp = [r for r in recs if classify(r) in ("expense", "fee")]
    stmt_cr = [r for r in stmt_rows if r[2] > 0]
    stmt_dr = [r for r in stmt_rows if r[1] > 0]
    return {
        "回单收笔数": len(inc), "回单收金额": sum((r.amount for r in inc), Decimal("0")),
        "回单支笔数": len(exp), "回单支金额": sum((r.amount for r in exp), Decimal("0")),
        "对账贷笔数": len(stmt_cr), "对账贷金额": sum((r[2] for r in stmt_cr), Decimal("0")),
        "对账借笔数": len(stmt_dr), "对账借金额": sum((r[1] for r in stmt_dr), Decimal("0")),
    }


def diff_detail(recs: list[Receipt], stmt_rows: list[tuple[str, Decimal, Decimal]]) -> list[str]:
    """按金额配对，列出「对账单有、回单无」与「回单有、对账单无」的差额笔。"""
    out: list[str] = []
    for label, col, belongs in (("贷方（收入）", 2, lambda r: classify(r) in ("income", "interest")),
                                ("借方（支出）", 1, lambda r: classify(r) in ("expense", "fee"))):
        pool = [r for r in recs if belongs(r)]
        for row in [s for s in stmt_rows if s[col] > 0]:
            amt = row[col]
            hit = next((r for r in pool if r.amount == amt), None)
            if hit:
                pool.remove(hit)
            else:
                d = row[0]
                out.append(f"{label} 对账单有、回单缺：{d[:4]}-{d[4:6]}-{d[6:]} ￥{amt:,.2f}")
        for r in pool:
            out.append(f"{label} 回单有、对账单无：{r.rdate} ￥{r.amount:,.2f}")
    return out


# --------------------------------------------------------------------------
# 封面 / 目录（reportlab）
# --------------------------------------------------------------------------
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
RF = "STSong-Light"


def _cover_kwargs() -> dict:
    return dict(pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm,
                topMargin=16 * mm, bottomMargin=14 * mm)


def build_cover(title: str, info: list[tuple[str, str]], rows: list[list], subtitle: str = "") -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, title=title, **_cover_kwargs())
    h1 = ParagraphStyle("h1", fontName=RF, fontSize=16, leading=24, spaceAfter=4)
    h2 = ParagraphStyle("h2", fontName=RF, fontSize=9.5, leading=16, textColor=colors.HexColor("#555555"))
    cell = ParagraphStyle("c", fontName=RF, fontSize=8, leading=10.5)
    head = ParagraphStyle("h", fontName=RF, fontSize=8, leading=10.5, textColor=colors.white)
    h3 = ParagraphStyle("h3", fontName=RF, fontSize=10.5, leading=16, spaceBefore=6, spaceAfter=4)

    story = [Paragraph(title, h1)]
    if subtitle:
        story.append(Paragraph(subtitle, h2))
    story.append(Spacer(1, 8))

    t = Table([[Paragraph(k, cell), Paragraph(v, cell)] for k, v in info], colWidths=[38 * mm, 128 * mm])
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F2F5F9")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story += [t, Spacer(1, 8)]

    if rows:
        story.append(Paragraph("本册明细（页码为册内页序）", h3))
        data = [[Paragraph(x, head) for x in ["序号", "日期", "单据类型", "对方单位/摘要", "金额(元)", "页码"]]]
        for r in rows:
            data.append([Paragraph(str(c), cell) for c in r])
        tbl = Table(data, colWidths=[10 * mm, 16 * mm, 24 * mm, 78 * mm, 24 * mm, 14 * mm], repeatRows=1)
        tbl.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (4, 1), (4, -1), "RIGHT"),
            ("ALIGN", (5, 1), (5, -1), "CENTER"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(tbl)
    doc.build(story)
    return buf.getvalue()


# --------------------------------------------------------------------------
# 内容页（pymupdf）：固定槽位 + 页眉
# --------------------------------------------------------------------------
MX = 10.0
HEAD_TOP = 12.0
HEAD_SEP = 50.0
SHOW_HEADER = False          # 正文页不加页眉标注：页面只放原始回单本身
CONTENT_TOP = (HEAD_SEP + 8) if SHOW_HEADER else 9.0
CONTENT_BOTTOM = A4_H - 14
SLOT_GAP = 7.0


def _chunk(recs: list[Receipt], cap: int) -> list[list[Receipt]]:
    """严格按每页 cap 笔切块，不做均衡分页（末页不足也保留空槽位）。"""
    return [recs[i:i + cap] for i in range(0, len(recs), cap)]


def _slot_rects(cap: int) -> list[pymupdf.Rect]:
    h = (CONTENT_BOTTOM - CONTENT_TOP - (cap - 1) * SLOT_GAP) / cap
    out = []
    for i in range(cap):
        y0 = CONTENT_TOP + i * (h + SLOT_GAP)
        out.append(pymupdf.Rect(MX, y0, A4_W - MX, y0 + h))
    return out


def _draw_header(page: pymupdf.Page, book: dict, page_no: int, page_total: int,
                 chunk: list[Receipt], acc_keys: list[str], book_total: int, book_amt: Decimal) -> None:
    page.insert_font(fontname="CN", fontfile=FONT_FILE)
    page.insert_font(fontname="CNB", fontfile=FONT_BOLD)
    grey = (0.35, 0.35, 0.35)

    left = f"{COMPANY}　{book['period_cn']}　{book['proj']}　银行回单归档"
    page.insert_text((MX, HEAD_TOP + 10), left, fontname="CNB", fontsize=8.6, color=(0, 0, 0))
    right = f"{book['type']}　第 {page_no}/{page_total} 页"
    tw = F_CN.text_length(right, fontsize=8)
    page.insert_text((A4_W - MX - tw, HEAD_TOP + 10), right, fontname="CN", fontsize=8, color=(0.75, 0.15, 0.12))

    if len(acc_keys) == 1:
        a = ACC[acc_keys[0]]
        line2 = f"{a['bank']}{a['branch']}　账号 {a['acct']}"
        fs = 7.6
    else:
        parts = [f"{ACC[k]['bank'].replace('中国','')} {ACC[k]['acct']}" for k in acc_keys]
        line2 = "本页合并：" + "；".join(parts)
        fs = 7.0
    page.insert_text((MX, HEAD_TOP + 23), line2, fontname="CN", fontsize=fs, color=grey)

    kinds = defaultdict(int)
    for r in chunk:
        kinds[r.kind] += 1
    kind_txt = "、".join(f"{k}{v}笔" for k, v in kinds.items())
    amt = sum((r.amount for r in chunk), Decimal("0"))
    line3 = (f"收支类型：{book['type']}　本页 {len(chunk)} 笔（{kind_txt}）　"
             f"本页金额 ￥{amt:,.2f}　全册 {book_total} 笔 ￥{book_amt:,.2f}")
    page.insert_text((MX, HEAD_TOP + 35), line3, fontname="CN", fontsize=7.2, color=grey)

    page.draw_line(pymupdf.Point(MX, HEAD_SEP), pymupdf.Point(A4_W - MX, HEAD_SEP),
                   color=(0.18, 0.33, 0.59), width=0.9)


def _place(page: pymupdf.Page, rec: Receipt, slot: pymupdf.Rect,
           cache: dict[str, pymupdf.Document], src_dir: Path) -> None:
    src = cache.get(rec.source_pdf)
    if src is None:
        src = pymupdf.open(rec.src_path or (src_dir / rec.source_pdf))
        cache[rec.source_pdf] = src
    x0, y0, x1, y1 = rec.clip
    w, h = x1 - x0, y1 - y0
    scale = min(slot.width / w, slot.height / h)
    tw, th = w * scale, h * scale
    x = slot.x0 + (slot.width - tw) / 2
    y = slot.y0 + (slot.height - th) / 2
    page.show_pdf_page(pymupdf.Rect(x, y, x + tw, y + th), src, rec.page,
                       clip=pymupdf.Rect(x0, y0, x1, y1))
    # 槽位边框，便于看清「每页 3 笔/2 笔」的版式
    page.draw_rect(slot, color=(0.82, 0.82, 0.82), width=0.4, dashes="[1 2] 0")


def build_book(out_path: Path, book: dict, recs: list[Receipt], src_dir: Path) -> int:
    cap = book["cap"]
    chunks = _chunk(recs, cap)
    total_amt = sum((r.amount for r in recs), Decimal("0"))

    rows = []
    for i, r in enumerate(recs, 1):
        if r.category == base.CAT_CLEARING:
            party = "待清算间联商户消费款户"
        elif classify(r) in ("fee", "interest"):
            party = "银行（手续费/利息）"
        else:
            party = r.counterparty or ""
        memo = r.purpose if r.purpose and r.purpose != r.kind else r.kind
        if is_internal(r):
            memo = f"{memo}｜内部资金调拨"
        rows.append([i, r.rdate.strftime("%m-%d") if r.rdate else "", r.kind,
                     f"{party}｜{memo}", f"{r.amount:,.2f}", ""])

    info = [
        ("项目", book["proj"]),
        ("银行", f"{ACC[book['acct_key']]['bank']}{ACC[book['acct_key']]['branch']}" if len(book["acc_keys"]) == 1
         else "、".join(f"{ACC[k]['bank']}{ACC[k]['branch']}" for k in book["acc_keys"])),
        ("账号", "、".join(ACC[k]["acct"] for k in book["acc_keys"])),
        ("收支类型", book["type"]),
        ("单据笔数", f"{len(recs)} 笔"),
        ("金额合计", f"￥{total_amt:,.2f}"),
        ("版式", f"A4　每页 {cap} 笔固定槽位（不足 {cap} 笔保留空槽）"),
        ("账期", book["period_cn"]),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]

    cover = pymupdf.open("pdf", build_cover(book["title"], info, rows, book["subtitle"]))
    cover_pages = cover.page_count
    cover.close()

    # 回填页码：内容页从 cover_pages+1 开始
    pno = cover_pages + 1
    idx = 0
    for ci, ch in enumerate(chunks):
        for r in ch:
            rows[idx][5] = pno + ci
            idx += 1
    cover = pymupdf.open("pdf", build_cover(book["title"], info, rows, book["subtitle"]))
    if cover.page_count != cover_pages:  # 位数变化导致目录换页，校正一次
        cover_pages = cover.page_count
        cover.close()
        pno = cover_pages + 1
        idx = 0
        for ci, ch in enumerate(chunks):
            for r in ch:
                rows[idx][5] = pno + ci
                idx += 1
        cover = pymupdf.open("pdf", build_cover(book["title"], info, rows, book["subtitle"]))

    out = pymupdf.open()
    out.insert_pdf(cover)
    cover.close()

    cache: dict[str, pymupdf.Document] = {}
    page_total = cover_pages + len(chunks)
    for ci, ch in enumerate(chunks):
        page = out.new_page(width=A4_W, height=A4_H)
        keys = []
        for r in ch:
            if r.bank not in keys:
                keys.append(r.bank)
        if SHOW_HEADER:
            _draw_header(page, book, cover_pages + ci + 1, page_total, ch, keys, len(recs), total_amt)
        slots = _slot_rects(cap)
        for i, r in enumerate(ch):
            _place(page, r, slots[i], cache, src_dir)
        for i in range(len(ch), cap):
            page.draw_rect(slots[i], color=(0.9, 0.9, 0.9), width=0.3, dashes="[1 2] 0")

    try:
        out.subset_fonts()   # 页眉只嵌入用到的字形，否则每册都会被整份 19MB 字体拖大
    except Exception:
        pass
    out.save(out_path, garbage=3, deflate=True)
    out.close()
    for d in cache.values():
        d.close()
    return page_total


# --------------------------------------------------------------------------
# 总目录册
# --------------------------------------------------------------------------
def build_master(out_path: Path, books_meta: list[dict], recon: dict, period_cn: str,
                 notes: list[str], diffs: list[str] | None = None,
                 clearing: list[Receipt] | None = None) -> None:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, title=f"{period_cn} 回单归档总目录", **_cover_kwargs())
    h1 = ParagraphStyle("h1", fontName=RF, fontSize=18, leading=26, spaceAfter=4)
    h2 = ParagraphStyle("h2", fontName=RF, fontSize=9.5, leading=15, textColor=colors.HexColor("#555555"))
    h3 = ParagraphStyle("h3", fontName=RF, fontSize=11, leading=17, spaceBefore=10, spaceAfter=5)
    cell = ParagraphStyle("c", fontName=RF, fontSize=7.8, leading=10)
    head = ParagraphStyle("h", fontName=RF, fontSize=7.8, leading=10, textColor=colors.white)
    note = ParagraphStyle("n", fontName=RF, fontSize=8, leading=13, textColor=colors.HexColor("#444444"))

    story = [Paragraph("银行回单分类归档总目录", h1),
             Paragraph(f"{COMPANY}　账期 {period_cn}　生成 {datetime.now():%Y-%m-%d %H:%M}", h2),
             Spacer(1, 6)]

    story.append(Paragraph(f"{CN_NO[0]}、项目汇总", h3))
    proj_agg: dict[str, dict] = {}
    for b in books_meta:
        g = proj_agg.setdefault(b["proj"], dict(acct=[], books=0, count=0,
                                                amount=Decimal("0"), pages=0))
        g["books"] += 1
        g["count"] += b["count"]
        g["amount"] += b["amount"]
        g["pages"] += b["pages"]
        for a in b["acct"].split("/"):
            if a[-4:] not in g["acct"]:
                g["acct"].append(a[-4:])
    data = [[Paragraph(x, head) for x in
             ["项目", "账户（后四位）", "分册数", "笔数", "金额(元)", "分册页数"]]]
    for pj, g in proj_agg.items():
        data.append([Paragraph(str(v), cell) for v in [
            pj, "、".join(g["acct"]), g["books"], g["count"],
            f"{g['amount']:,.2f}", g["pages"]]])
    data.append([Paragraph(str(v), cell) for v in [
        "合计", f"{len(proj_agg)} 个项目 / {len(ACCOUNTS)} 个账户", len(books_meta),
        sum(g["count"] for g in proj_agg.values()),
        f"{sum((g['amount'] for g in proj_agg.values()), Decimal('0')):,.2f}",
        sum(g["pages"] for g in proj_agg.values())]])
    t = Table(data, colWidths=[44 * mm, 62 * mm, 20 * mm, 18 * mm, 30 * mm, 16 * mm], repeatRows=1)
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (2, 1), (-1, -1), "CENTER"),
        ("ALIGN", (4, 1), (4, -1), "RIGHT"),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E8EDF6")),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story += [t]

    story.append(Paragraph(f"{CN_NO[1]}、分册清单", h3))
    data = [[Paragraph(x, head) for x in
             ["项目", "册名", "银行", "账号", "收支类型", "笔数", "金额(元)", "页数"]]]
    for i, b in enumerate(books_meta, 1):
        data.append([Paragraph(str(v), cell) for v in [
            b["proj"], b["name"].split("·", 1)[-1], b["bank"], b["acct"], b["type"],
            b["count"], f"{b['amount']:,.2f}", b["pages"]]])
    t = Table(data, colWidths=[24 * mm, 38 * mm, 22 * mm, 31 * mm, 21 * mm, 11 * mm, 23 * mm, 11 * mm],
              repeatRows=1)
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (6, 1), (6, -1), "RIGHT"),
        ("ALIGN", (5, 1), (7, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story += [t]

    sec = 2
    if clearing:
        story.append(PageBreak())
        story.append(Paragraph(f"{CN_NO[sec]}、已剔除：收单清算款项（不纳入本册）", h3))
        story.append(Paragraph(
            "POS 收单清算款由你方单独处理，本期归档不予收录，仅在此列示以备核对。该部分笔数、"
            "金额已包含在下一节「回单与银行对账单核对」的回单栏内，故对账结论不受剔除影响。", note))
        cl_amt = sum((r.amount for r in clearing), Decimal("0"))
        data = [[Paragraph(x, head) for x in ["项目", "账户", "日期", "金额(元)", "摘要"]]]
        for r in clearing:
            data.append([Paragraph(str(v), cell) for v in [
                PROJ_NAME[ACC[r.bank]["proj"]], r.bank,
                r.rdate.strftime("%Y-%m-%d") if r.rdate else "",
                f"{r.amount:,.2f}", (r.purpose or r.kind)[:26]]])
        data.append([Paragraph(str(v), cell) for v in [
            "合计", f"{len(clearing)} 笔", "", f"{cl_amt:,.2f}", "以上均未入册"]])
        t = Table(data, colWidths=[40 * mm, 24 * mm, 24 * mm, 30 * mm, 62 * mm], repeatRows=1)
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#8C6D3F")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (1, 1), (3, -1), "CENTER"),
            ("ALIGN", (3, 1), (3, -1), "RIGHT"),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F5F0E8")),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story += [t]
        sec += 1

    story.append(Paragraph(f"{CN_NO[sec]}、回单与银行对账单核对", h3))
    data = [[Paragraph(x, head) for x in
             ["账户", "回单-收入笔数/金额", "回单-支出笔数/金额", "对账单-贷方笔数/金额", "对账单-借方笔数/金额", "结论"]]]
    for key, r in recon.items():
        ok = (r["回单收笔数"] == r["对账贷笔数"] and r["回单支笔数"] == r["对账借笔数"]
              and r["回单收金额"] == r["对账贷金额"] and r["回单支金额"] == r["对账借金额"])
        data.append([Paragraph(str(v), cell) for v in [
            key, f"{r['回单收笔数']} / {r['回单收金额']:,.2f}",
            f"{r['回单支笔数']} / {r['回单支金额']:,.2f}",
            f"{r['对账贷笔数']} / {r['对账贷金额']:,.2f}",
            f"{r['对账借笔数']} / {r['对账借金额']:,.2f}",
            "一致" if ok else "有差异"]])
    t = Table(data, colWidths=[22 * mm, 34 * mm, 34 * mm, 34 * mm, 34 * mm, 16 * mm], repeatRows=1)
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D0D0")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2F5597")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 1), (4, -1), "RIGHT"),
        ("ALIGN", (5, 1), (5, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story += [t]

    if clearing:
        by_bank: dict[str, list] = {}
        for r in clearing:
            g = by_bank.setdefault(r.bank, [0, Decimal("0")])
            g[0] += 1
            g[1] += r.amount
        txt = "、".join(f"{k} {v[0]} 笔 ￥{v[1]:,.2f}" for k, v in by_bank.items())
        story.append(Paragraph(
            f"注：本表「回单」栏为全口径，含已剔除的收单清算款（{txt}），故「分册清单」加总比本表"
            f"少 {len(clearing)} 笔 ￥{sum((r.amount for r in clearing), Decimal('0')):,.2f}，属正常口径差。", note))

    sec += 1
    if diffs:
        story.append(Paragraph(f"{CN_NO[sec]}、差异与待补", h3))
        for d in diffs:
            story.append(Paragraph("· " + d, note))
        story.append(Paragraph("　以上差额笔未在本期回单中出现，需向银行补打回单后再补装订。", note))
        sec += 1
    story.append(PageBreak())
    story.append(Paragraph(f"{CN_NO[sec]}、口径与版式说明", h3))
    for n in notes:
        story.append(Paragraph("· " + n, note))

    doc.build(story)
    d = pymupdf.open("pdf", buf.getvalue())
    d.save(out_path, garbage=3, deflate=True)
    d.close()


# --------------------------------------------------------------------------
# Excel 明细
# --------------------------------------------------------------------------
def write_xlsx(path: Path, recs: list[Receipt], books_meta: list[dict],
               loc: dict[int, tuple[str, int]], recon: dict, period_cn: str,
               clearing: list[Receipt] | None = None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "回单明细"
    headers = ["序号", "项目", "归档册", "银行", "账号", "收支分类", "单据类型", "日期", "金额(元)",
               "付款人", "收款人", "用途/摘要", "回单号", "清算标记", "册内页码"]
    fill = PatternFill("solid", fgColor="2F5597")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = fill, Font(bold=True, color="FFFFFF")
    tone = {"收入": "E2EFDA", "支出": "FCE4D6", "利息与手续费-手续费": "FFF2CC",
            "利息与手续费-利息": "FFF2CC"}
    for i, r in enumerate(recs, 2):
        cls = classify(r)
        cat = {"income": "收入", "expense": "支出"}.get(cls, "利息与手续费-" + ("利息" if cls == "interest" else "手续费"))
        name, page = loc[id(r)]
        vals = [i - 1, PROJ_NAME[ACC[r.bank]["proj"]], name, ACC[r.bank]["bank"],
                ACC[r.bank]["acct"], cat, r.kind,
                r.rdate.strftime("%Y-%m-%d") if r.rdate else "", float(r.amount),
                r.payer, r.payee, r.purpose, r.receipt_no,
                "POS待清算" if r.category == base.CAT_CLEARING else "", page]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=i, column=c, value=v)
            cell.fill = PatternFill("solid", fgColor=tone.get(cat, "FFFFFF"))
            cell.alignment = Alignment(vertical="center", wrap_text=(c in (10, 11, 12)))
    for i, w in enumerate([6, 20, 32, 14, 20, 14, 15, 11, 13, 26, 26, 26, 10, 11, 8], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("分册汇总")
    ws2.append(["序号", "项目", "册名", "银行", "账号", "收支类型", "笔数", "金额(元)", "页数"])
    for c in range(1, 10):
        ws2.cell(row=1, column=c).fill = fill
        ws2.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
    for i, b in enumerate(books_meta, 2):
        ws2.append([i - 1, b["proj"], b["name"].split("·", 1)[-1], b["bank"], b["acct"],
                    b["type"], b["count"], float(b["amount"]), b["pages"]])
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, min_col=8, max_col=8):
        for cell in row:
            cell.number_format = "#,##0.00"
    for i, w in enumerate([6, 20, 32, 14, 20, 16, 8, 14, 8], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws4 = wb.create_sheet("项目汇总", 1)
    ws4.append(["项目", "账户（后四位）", "分册数", "笔数", "金额(元)", "分册页数"])
    for c in range(1, 7):
        ws4.cell(row=1, column=c).fill = fill
        ws4.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
    agg: dict[str, dict] = {}
    for b in books_meta:
        g = agg.setdefault(b["proj"], dict(acct=[], books=0, count=0, amount=0.0, pages=0))
        g["books"] += 1
        g["count"] += b["count"]
        g["amount"] += float(b["amount"])
        g["pages"] += b["pages"]
        for a in b["acct"].split("/"):
            if a[-4:] not in g["acct"]:
                g["acct"].append(a[-4:])
    for pj, g in agg.items():
        ws4.append([pj, "、".join(g["acct"]), g["books"], g["count"], g["amount"], g["pages"]])
    ws4.append(["合计", f"{len(agg)} 个项目 / {len(ACCOUNTS)} 个账户", len(books_meta),
                sum(g["count"] for g in agg.values()),
                sum(g["amount"] for g in agg.values()),
                sum(g["pages"] for g in agg.values())])
    for row in ws4.iter_rows(min_row=2, max_row=ws4.max_row, min_col=5, max_col=5):
        for cell in row:
            cell.number_format = "#,##0.00"
    for c in range(1, 7):
        ws4.cell(row=ws4.max_row, column=c).font = Font(bold=True)
    for i, w in enumerate([22, 26, 10, 10, 16, 8], 1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet("对账核对")
    ws3.append(["项目", "账户", "回单收-笔数", "回单收-金额", "回单支-笔数", "回单支-金额",
                "对账贷-笔数", "对账贷-金额", "对账借-笔数", "对账借-金额", "结论"])
    for c in range(1, 12):
        ws3.cell(row=1, column=c).fill = fill
        ws3.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
    for key, r in recon.items():
        ok = (r["回单收笔数"] == r["对账贷笔数"] and r["回单支笔数"] == r["对账借笔数"]
              and r["回单收金额"] == r["对账贷金额"] and r["回单支金额"] == r["对账借金额"])
        ws3.append([PROJ_NAME[ACC[key]["proj"]], key,
                    r["回单收笔数"], float(r["回单收金额"]), r["回单支笔数"], float(r["回单支金额"]),
                    r["对账贷笔数"], float(r["对账贷金额"]), r["对账借笔数"], float(r["对账借金额"]),
                    "一致" if ok else "有差异"])
    for row in ws3.iter_rows(min_row=2, max_row=ws3.max_row, min_col=4, max_col=10):
        for cell in row:
            cell.number_format = "#,##0.00"
    for i, w in enumerate([22, 14, 13, 15, 13, 15, 13, 15, 13, 15, 10], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    if clearing:
        ws5 = wb.create_sheet("已剔除-收单清算")
        hdr5 = ["序号", "项目", "账户", "账号", "日期", "金额(元)", "摘要", "回单号", "处理"]
        ws5.append(hdr5)
        for c in range(1, len(hdr5) + 1):
            ws5.cell(row=1, column=c).fill = fill
            ws5.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
        for i, r in enumerate(clearing, 2):
            ws5.append([i - 1, PROJ_NAME[ACC[r.bank]["proj"]], r.bank, ACC[r.bank]["acct"],
                        r.rdate.strftime("%Y-%m-%d") if r.rdate else "", float(r.amount),
                        r.purpose, r.receipt_no, "未入册（另流程处理）"])
        n = ws5.max_row + 1
        ws5.cell(row=n, column=1, value="合计")
        ws5.cell(row=n, column=2, value=f"{len(clearing)} 笔")
        ws5.cell(row=n, column=6, value=float(sum((r.amount for r in clearing), Decimal("0"))))
        for c in (1, 2, 6):
            ws5.cell(row=n, column=c).font = Font(bold=True)
        for row in ws5.iter_rows(min_row=2, max_row=n, min_col=6, max_col=6):
            for cell in row:
                cell.number_format = "#,##0.00"
        for i, w in enumerate([6, 22, 14, 20, 12, 14, 40, 18, 20], 1):
            ws5.column_dimensions[get_column_letter(i)].width = w
        ws5.freeze_panes = "A2"

    wb.save(path)


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--period", default="2026.10")
    ap.add_argument("--start", default="")
    ap.add_argument("--end", default="")
    ap.add_argument("--receipt-dir", default=str(RD_DEFAULT))
    ap.add_argument("--out", default="")
    ap.add_argument("--keep-clearing", action="store_true",
                    help="保留 POS 收单清算回单（默认剔除）")
    args = ap.parse_args()

    y, m = (int(x) for x in args.period.split("."))
    start = date.fromisoformat(args.start) if args.start else date(y, m, 1)
    if args.end:
        end = date.fromisoformat(args.end)
    else:
        end = date(y + (m == 12), (m % 12) + 1, 1)
        from datetime import timedelta
        end -= timedelta(days=1)
    period_cn = f"{start.year}年{MONTH_CN[start.month]}月"

    rd = Path(args.receipt_dir)
    out_dir = Path(args.out) if args.out else rd / f"{y}.{m}分类合并"

    # 先确认账期内有源文件，再动输出目录：否则会把已有成品清成空册
    srcs = [p for a in ACCOUNTS
            if (p := resolve_input(rd, a.get("rec", ""), args.period,
                                   a.get("rec_kw"), (".pdf",)))]
    srcs += [z for z in pingan_zips(rd, start, end)]
    if not srcs:
        print(f"[!] {rd} 下未找到 {start}~{end} 的回单，"
              f"请确认账期（--period {args.period}）或文件名是否带月份")
        return 1
    print(f"[+] 源文件 {len(srcs)} 个：" + "、".join(p.name for p in srcs))

    out_dir.mkdir(parents=True, exist_ok=True)
    tmp = out_dir / "_src"
    tmp.mkdir(exist_ok=True)
    for old in out_dir.glob("**/*.pdf"):
        old.unlink()

    try:
        recs_all = load_receipts(rd, start, end, tmp, args.period)
    except ZipIntegrityError as e:
        print(f"[!] {e}")
        shutil.rmtree(tmp, ignore_errors=True)
        return 1
    if not recs_all:
        print(f"[!] {start}~{end} 未解析出任何回单，已中止（未覆盖 {out_dir}）")
        return 1
    # 收单清算款（POS 待清算）按客户要求整体剔除，不纳入本期归档
    clearing = [r for r in recs_all if r.category == base.CAT_CLEARING] if not args.keep_clearing else []
    recs = [r for r in recs_all if id(r) not in {id(x) for x in clearing}]
    cl_amt = sum((r.amount for r in clearing), Decimal("0"))
    print(f"[+] 读取回单 {len(recs_all)} 笔　入册 {len(recs)} 笔　"
          f"剔除收单清算 {len(clearing)} 笔 ￥{cl_amt:,.2f}")

    order_acc = {a["key"]: i for i, a in enumerate(ACCOUNTS)}

    def sort_key(r: Receipt):
        return (order_acc.get(r.bank, 99), r.rdate or date.min, r.source_pdf, r.page,
                r.clip[1] if r.clip else 0)

    books: list[dict] = []
    files: list[Path] = []

    # 1) 按项目分组：项目内按账号分收入册 / 支出册
    for proj in PROJECTS:
        pj = proj["name"]
        keys = [a["key"] for a in ACCOUNTS if a["proj"] == proj["code"]]
        for a in [x for x in ACCOUNTS if x["proj"] == proj["code"]]:
            for cls, tname, code in (("income", "收入回单", "01"), ("expense", "支出回单", "02")):
                sub = sorted([r for r in recs if r.bank == a["key"] and classify(r) == cls],
                             key=sort_key)
                if not sub:
                    continue
                books.append(dict(
                    proj=pj, pdir=proj["code"],
                    dir=code, acct_key=a["key"], acc_keys=[a["key"]], cap=a["cap"], type=tname,
                    bank_label=a["bank"], acct_label=a["acct"],
                    title=f"{pj}｜{a['key']}　{tname}", subtitle=f"{period_cn}　{len(sub)} 笔",
                    recs=sub, name=f"{pj}·{a['key']} {tname}",
                    fname=f"{a['key']}{tname}", period_cn=period_cn))

        # 2) 利息与手续费册：项目内合并（中行 2 联/页，建行、平安 3 联/页）
        sub = sorted([r for r in recs if r.bank in keys and classify(r) in ("fee", "interest")],
                     key=sort_key)
        if not sub:
            continue
        keys_hit = [k for k in keys if any(r.bank == k for r in sub)]
        cap = 2 if all(ACC[k]["family"] == "中行" for k in keys_hit) else 3
        if len(keys_hit) == 1:
            bank_label = ACC[keys_hit[0]]["bank"]
        else:
            bank_label = "+".join(dict.fromkeys(BANK_SHORT.get(ACC[k]["bank"], ACC[k]["bank"])
                                                for k in keys_hit))
        books.append(dict(
            proj=pj, pdir=proj["code"],
            dir="03", acct_key=keys_hit[0], acc_keys=keys_hit,
            bank_label=bank_label,
            acct_label="/".join(ACC[k]["acct"][-4:] for k in keys_hit),
            cap=cap, type="利息与手续费", title=f"{pj}｜利息与手续费",
            subtitle=f"{period_cn}　{len(sub)} 笔", recs=sub,
            name=f"{pj}·利息与手续费", fname="利息与手续费",
            period_cn=period_cn))

    # 3) 逐册生成
    loc: dict[int, tuple[str, int]] = {}
    metas: list[dict] = []
    counter = defaultdict(int)
    dir_cn = {"01": "收入回单", "02": "支出回单", "03": "利息与手续费"}
    for b in books:
        ck = (b["pdir"], b["dir"])
        counter[ck] += 1
        fname = f"{b['dir']}-{counter[ck]}_{b['fname']}_{y}.{m:02d}.pdf"
        path = out_dir / f"{b['pdir']}_{b['proj']}" / f"{b['dir']}_{dir_cn[b['dir']]}" / fname
        path.parent.mkdir(parents=True, exist_ok=True)
        pages = build_book(path, b, b["recs"], rd)
        files.append(path)
        # 记录每笔所在册与页码
        cap = b["cap"]
        for i, r in enumerate(b["recs"]):
            loc[id(r)] = (b["name"], 1 + i // cap)
        metas.append(dict(proj=b["proj"], pdir=b["pdir"], name=b["name"],
                          bank=b["bank_label"], acct=b["acct_label"],
                          type=b["type"], count=len(b["recs"]),
                          amount=sum((r.amount for r in b["recs"]), Decimal("0")), pages=pages))
        print(f"[+] {path.relative_to(out_dir)}　{len(b['recs'])} 笔 / {pages} 页")

    # 4) 核对：回单 vs 对账单
    recon, diffs = {}, []
    for a in ACCOUNTS:
        p = resolve_input(rd, a.get("stmt", ""), args.period,
                          a.get("stmt_kw"), (".ofd", ".pdf"))
        if p is None:
            print(f"[!] {a['key']} 未找到对账单，跳过核对")
            continue
        try:
            if a["family"] == "建行":
                rows = ccb_statement(p)
            elif a["family"] == "平安":
                rows = pingan_statement(p)
            else:
                rows = boc_statement(p)
        except Exception as e:  # 对账单缺失/改版时不影响主交付
            print(f"[!] {a['key']} 对账单解析失败：{e}")
            continue
        sub = [r for r in recs_all if r.bank == a["key"]]
        recon[a["key"]] = reconcile(sub, rows)
        for d in diff_detail(sub, rows):
            diffs.append(f"{PROJ_NAME[a['proj']]}·{a['key']}：{d}")
    for k, v in recon.items():
        print(f"[=] {k} 回单 {v['回单收笔数']}/{v['回单支笔数']} 对账 {v['对账贷笔数']}/{v['对账借笔数']}")

    # 5) 总目录
    notes = [
        f"分类规则：先按项目分目录（" + "、".join(p["name"] for p in PROJECTS) + "），项目内按银行账号独立成册，账户内再分收入回单与支出回单。",
        (f"POS 收单清算款（收单清算回单）按客户要求整体剔除，本期不归档，共 {len(clearing)} 笔 "
         f"￥{cl_amt:,.2f}，已单列于「{CN_NO[2]}、已剔除」节及 Excel「已剔除-收单清算」页签，另行处理。"),
        "版式规则：建行、平安每页固定 3 个槽位，中行每页固定 2 个槽位；末页不足时保留空槽位，不拉伸、不跨页合并。",
        "银行手续费（建行收费回单、平安收费回单、中行客户付费回单）与银行结息（存款利息回单）已从收入/支出册中抽出，按项目单独合并为「利息与手续费」册（中行 2 联/页，建行、平安 3 联/页）。",
        "正文页不设任何页眉、页码或水印标注，页面只放原始回单本身；银行、账号、收支类型、笔数、金额与册内页码全部集中在每册封面（封面即目录）。",
        "对账单核对口径：建行取 OFD 活期存款明细账逐笔借贷发生额；平安取客户存款月结单「借/贷方发生额」；中行取对账单「借方发生额/贷方发生额」。回单笔数、金额与对账单完全一致记为「一致」。",
        "回单为原始矢量内容按等比缩放摆放，未栅格化、未重绘、未改色，银行印章、二维码、校验码、流水号全部保留；原始回单文件全程只读，未作任何改写。",
    ]
    # 跨账户内部资金调拨：同一笔钱在一个账户记支出、另一个账户记收入，需点名，避免项目收支两头虚增
    inner = [r for r in recs if is_internal(r)]
    for o in [r for r in inner if classify(r) != "income"]:
        for i in [r for r in inner if classify(r) == "income" and r.amount == o.amount]:
            notes.append(
                f"跨账户内部资金调拨：{o.rdate} {PROJ_NAME[ACC[o.bank]['proj']]} {o.bank} 支出 "
                f"￥{o.amount:,.2f} → {PROJ_NAME[ACC[i.bank]['proj']]} {i.bank} 收入同额"
                f"（摘要「{o.purpose}」）。该笔在两册各列示一次并已标注「内部资金调拨」，"
                f"按项目考核收支时应剔除，不可重复计入收入或支出。")
    build_master(out_dir / f"00_总目录与核对_{y}.{m:02d}.pdf", metas, recon, period_cn, notes, diffs,
                 clearing)
    print(f"[+] 00_总目录与核对_{y}.{m:02d}.pdf")

    # 6) Excel
    ordered = sorted(recs, key=lambda r: (order_acc.get(r.bank, 99), r.rdate or date.min))
    write_xlsx(out_dir / f"回单分类明细_{y}.{m:02d}.xlsx", ordered, metas, loc, recon, period_cn,
               clearing)
    print(f"[+] 回单分类明细_{y}.{m:02d}.xlsx")

    shutil.rmtree(tmp, ignore_errors=True)

    tot = sum((r.amount for r in recs), Decimal("0"))
    print(f"\n===== 汇总 =====\n入册回单 {len(recs)} 笔　合计 ￥{tot:,.2f}")
    print(f"剔除收单清算 {len(clearing)} 笔 ￥{cl_amt:,.2f}（未入册）")
    print(f"收入 {sum(1 for r in recs if classify(r)=='income')} 笔 / "
          f"支出 {sum(1 for r in recs if classify(r)=='expense')} 笔 / "
          f"手续费 {sum(1 for r in recs if classify(r)=='fee')} 笔 / "
          f"利息 {sum(1 for r in recs if classify(r)=='interest')} 笔")
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).parent))
    sys.exit(main())
