# 【已归档 2026-12-19】旧版 POS 对账单合并 PDF 生成器（ReportLab 路线，全仓无引用）；替代者：merge_pos_pdf_v4.py（Excel COM 路线），仅作无 COM 环境回退参考保留。
"""POS刷卡对账单合并PDF生成器（2026年7月）

技术路线：openpyxl读取样式 → ReportLab Platypus Table渲染 → pypdf合并
无COM依赖，保留Excel原始样式（字号、背景色、边框、对齐）。
"""
from __future__ import annotations

import argparse
import io
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm, mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
    Paragraph,
    PageBreak,
)

# ── 常量 ──────────────────────────────────────────────────────────────

PROJECT_BY_POS = {
    "0006": "茶马",
    "0005": "园城",
    "0002": "金阶",
}

PROJECT_ORDER = ["茶马", "园城", "金阶"]

POS_PATTERN = re.compile(r"#(\d{4})")
DATE_PATTERN_DOT = re.compile(r"(\d{4})\.(\d{2})\.(\d{2})")
DATE_PATTERN_COMPACT = re.compile(r"\.(\d{4})(\d{2})(\d{2})\.")

PAGE_MARGIN_CM = 0.5
FONT_SIZE_DEFAULT = 8
FONT_SIZE_TITLE = 16
FONT_SIZE_SUBTITLE = 10

# ── 中文字体注册 ──────────────────────────────────────────────────────

_REGISTERED_FONTS: dict[str, str] = {}


def register_chinese_fonts() -> None:
    """注册系统中文字体，优先微软雅黑。"""
    candidates = [
        ("MSYaHei", r"C:\Windows\Fonts\msyh.ttc"),
        ("MSYaHei", r"C:\Windows\Fonts\msyh.ttf"),
        ("SimHei", r"C:\Windows\Fonts\simhei.ttf"),
        ("SimSun", r"C:\Windows\Fonts\simsun.ttc"),
    ]
    for name, path in candidates:
        if name in _REGISTERED_FONTS:
            continue
        if Path(path).exists():
            try:
                pdfmetrics.registerFont(TTFont(name, path))
                _REGISTERED_FONTS[name] = path
            except Exception:
                continue


def primary_font() -> str:
    """返回已注册的首选中文字体名。"""
    for name in ("MSYaHei", "SimHei", "SimSun"):
        if name in _REGISTERED_FONTS:
            return name
    return "Helvetica"


# ── 数据结构 ──────────────────────────────────────────────────────────

@dataclass
class CellStyle:
    """从openpyxl提取的单元格样式摘要。"""
    font_name: str = ""
    font_size: float = FONT_SIZE_DEFAULT
    bold: bool = False
    bg_color: Optional[str] = None  # hex like "FFFFFF99"
    fg_color: Optional[str] = None
    h_align: str = "center"
    v_align: str = "middle"
    wrap_text: bool = True
    border_left: str = ""   # "thin", "medium", "thick", ""
    border_right: str = ""
    border_top: str = ""
    border_bottom: str = ""


@dataclass
class CellData:
    """单元格值+样式。"""
    value: str
    style: CellStyle = field(default_factory=CellStyle)
    col_span: int = 1


@dataclass
class PosGroup:
    """一个POS终端的对账单数据（一个xlsx中可能包含多个POS组）。"""
    pos_code: str
    project: str
    statement_date: Optional[date]
    xlsx_name: str
    header_rows: list[list[CellData]]   # 标题+商户信息行
    summary_rows: list[list[CellData]]  # 汇总区
    detail_header: list[CellData]       # 明细表头
    detail_rows: list[list[CellData]]   # 明细数据行
    subtotal_row: list[CellData]        # 终端小计行


# ── openpyxl 样式提取 ─────────────────────────────────────────────────

def _extract_border_style(side: Side) -> str:
    """将openpyxl边框样式转为简单字符串。"""
    if side is None or side.style is None:
        return ""
    return side.style  # "thin", "medium", "thick", "hair", etc.


def _color_hex(color_obj) -> Optional[str]:
    """从openpyxl Color对象提取hex颜色。"""
    if color_obj is None:
        return None
    if color_obj.type == "rgb" and color_obj.rgb:
        raw = str(color_obj.rgb)
        # openpyxl返回8位ARGB，去掉前两位alpha
        if len(raw) == 8:
            return raw[2:]  # 去掉FF前缀
        return raw
    if color_obj.type == "theme":
        return None  # 主题色暂不处理
    return None


def extract_cell_style(cell) -> CellStyle:
    """从openpyxl单元格提取样式。"""
    style = CellStyle()

    if cell.font:
        style.font_size = cell.font.size or FONT_SIZE_DEFAULT
        style.bold = cell.font.bold or False
        style.fg_color = _color_hex(cell.font.color)

    if cell.fill and cell.fill.fill_type == "solid":
        style.bg_color = _color_hex(cell.fill.fgColor)

    if cell.alignment:
        h = cell.alignment.horizontal
        v = cell.alignment.vertical
        style.h_align = h if h in ("left", "center", "right") else "center"
        style.v_align = v if v in ("top", "middle", "bottom") else "middle"
        style.wrap_text = cell.alignment.wrap_text or False

    if cell.border:
        style.border_left = _extract_border_style(cell.border.left)
        style.border_right = _extract_border_style(cell.border.right)
        style.border_top = _extract_border_style(cell.border.top)
        style.border_bottom = _extract_border_style(cell.border.bottom)

    return style


# ── xlsx 解析 ─────────────────────────────────────────────────────────

DETAIL_HEADER_LABEL = "终端号"
SUBTOTAL_LABEL = "终端小计"
DETAIL_SECTION_LABEL = "终端交易明细"
SUMMARY_LABEL = "人民币卡分类"
SUMMARY_TOTAL_LABEL = "人民币卡合计"


def _cell_value_str(cell) -> str:
    """将单元格值转为字符串。"""
    if cell.value is None:
        return ""
    v = cell.value
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _find_pos_code_in_row(row_vals: list[str]) -> Optional[str]:
    """在行文本中查找POS编号。"""
    for val in row_vals:
        m = POS_PATTERN.search(val)
        if m:
            return m.group(1)
    return None


def _has_label(row_vals: list[str], label: str) -> bool:
    """检查行中是否包含指定标签。"""
    return any(label in v for v in row_vals if v)


def _read_row_cells(ws, row_idx: int, max_col: int) -> list[CellData]:
    """读取一行所有单元格（值+样式），跳过全空列。"""
    cells: list[CellData] = []
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        val = _cell_value_str(cell)
        if val:
            style = extract_cell_style(cell)
            cells.append(CellData(value=val, style=style))
    return cells


def _read_row_values(ws, row_idx: int, max_col: int) -> list[str]:
    """读取一行所有值（纯文本）。"""
    return [
        _cell_value_str(ws.cell(row=row_idx, column=col_idx))
        for col_idx in range(1, max_col + 1)
    ]


def parse_statement(xlsx_path: Path) -> list[PosGroup]:
    """解析一个xlsx对账单文件，按POS终端拆分为多个组。"""
    wb = load_workbook(xlsx_path, data_only=False)
    ws = wb[wb.sheetnames[0]]
    max_col = ws.max_column
    max_row = ws.max_row

    # 提取报表日期（支持 .20260701. 和 .2026.07.01. 两种格式）
    statement_date: Optional[date] = None
    m = DATE_PATTERN_COMPACT.search(xlsx_path.name)
    if not m:
        m = DATE_PATTERN_DOT.search(xlsx_path.name)
    if m:
        try:
            statement_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass

    # 逐行扫描，按区域拆分
    header_rows: list[list[CellData]] = []
    summary_rows: list[list[CellData]] = []
    detail_header: list[CellData] = []
    detail_rows: list[list[CellData]] = []
    subtotal_cells: list[CellData] = []
    current_pos_code: Optional[str] = None
    groups: list[PosGroup] = []
    in_detail = False
    in_summary = False

    for row_idx in range(1, max_row + 1):
        row_vals = _read_row_values(ws, row_idx, max_col)

        # 检测POS编号行（含"终端小计"）
        pos_code = _find_pos_code_in_row(row_vals)
        has_subtotal = _has_label(row_vals, SUBTOTAL_LABEL)

        if pos_code and has_subtotal:
            # 保存前一个POS组
            if current_pos_code:
                project = PROJECT_BY_POS.get(current_pos_code, "")
                if project:
                    groups.append(PosGroup(
                        pos_code=current_pos_code,
                        project=project,
                        statement_date=statement_date,
                        xlsx_name=xlsx_path.name,
                        header_rows=list(header_rows),
                        summary_rows=list(summary_rows),
                        detail_header=list(detail_header),
                        detail_rows=list(detail_rows),
                        subtotal_row=_read_row_cells(ws, row_idx, max_col),
                    ))
            # 开始新组
            current_pos_code = pos_code
            detail_rows = []
            continue

        # 检测"终端交易明细"标记
        if _has_label(row_vals, DETAIL_SECTION_LABEL):
            in_detail = True
            in_summary = False
            continue

        # 检测汇总区
        if _has_label(row_vals, SUMMARY_LABEL) or _has_label(row_vals, SUMMARY_TOTAL_LABEL):
            in_summary = True
            in_detail = False
            summary_rows.append(_read_row_cells(ws, row_idx, max_col))
            continue

        # 检测明细表头行
        if in_detail and _has_label(row_vals, DETAIL_HEADER_LABEL):
            detail_header = _read_row_cells(ws, row_idx, max_col)
            continue

        # 明细数据行
        if in_detail and not has_subtotal:
            non_empty = [v for v in row_vals if v]
            if non_empty:
                detail_rows.append(_read_row_cells(ws, row_idx, max_col))
            continue

        # 汇总区数据行
        if in_summary:
            non_empty = [v for v in row_vals if v]
            if non_empty:
                summary_rows.append(_read_row_cells(ws, row_idx, max_col))
            continue

        # 标题/商户信息行（在汇总区之前）
        if not in_detail and not in_summary:
            non_empty = [v for v in row_vals if v]
            if non_empty:
                header_rows.append(_read_row_cells(ws, row_idx, max_col))

    # 保存最后一个POS组
    if current_pos_code:
        project = PROJECT_BY_POS.get(current_pos_code, "")
        if project:
            groups.append(PosGroup(
                pos_code=current_pos_code,
                project=project,
                statement_date=statement_date,
                xlsx_name=xlsx_path.name,
                header_rows=list(header_rows),
                summary_rows=list(summary_rows),
                detail_header=list(detail_header),
                detail_rows=list(detail_rows),
                subtotal_row=_read_row_cells(ws, max_row, max_col) if not groups else [],
            ))

    wb.close()
    return groups


# ── ReportLab Platypus 渲染 ───────────────────────────────────────────

def _hex_to_reportlab_color(hex_str: Optional[str]) -> Optional[colors.Color]:
    """将hex颜色字符串转为reportlab Color。"""
    if not hex_str:
        return None
    hex_str = hex_str.lstrip("#")
    if len(hex_str) == 6:
        try:
            r = int(hex_str[0:2], 16) / 255.0
            g = int(hex_str[2:4], 16) / 255.0
            b = int(hex_str[4:6], 16) / 255.0
            return colors.Color(r, g, b)
        except ValueError:
            return None
    if len(hex_str) == 8:
        # ARGB格式，忽略alpha
        try:
            r = int(hex_str[2:4], 16) / 255.0
            g = int(hex_str[4:6], 16) / 255.0
            b = int(hex_str[6:8], 16) / 255.0
            return colors.Color(r, g, b)
        except ValueError:
            return None
    return None


def _border_weight(style_str: str) -> float:
    """将openpyxl边框样式转为线宽。"""
    mapping = {
        "thin": 0.5,
        "medium": 1.0,
        "thick": 1.5,
        "hair": 0.25,
    }
    return mapping.get(style_str, 0)


def _make_paragraph_style(cell_style: CellStyle, max_size: float = 7) -> ParagraphStyle:
    """根据CellStyle创建ParagraphStyle。"""
    font = primary_font()
    size = min(cell_style.font_size, max_size)  # 限制最大字号
    if size < 5:
        size = 5  # 最小可读字号

    return ParagraphStyle(
        "cell",
        fontName=font,
        fontSize=size,
        leading=size + 1.5,
        alignment={
            "left": 0,   # TA_LEFT
            "center": 1, # TA_CENTER
            "right": 2,  # TA_RIGHT
        }.get(cell_style.h_align, 1),
    )


def _cell_to_paragraph(cell_data: CellData) -> Paragraph:
    """将CellData转为ReportLab Paragraph。"""
    style = _make_paragraph_style(cell_data.style)
    text = cell_data.value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    # 加粗处理
    if cell_data.style.bold:
        text = f"<b>{text}</b>"
    return Paragraph(text, style)


def _calc_col_widths(
    data: list[list[CellData]],
    usable_w: float,
    font_name: str = "MSYaHei",
    font_size: float = 7.0,
) -> list[float]:
    """根据单元格内容长度估算列宽，按比例分配可用宽度。

    每列宽度 = 该列最长文本的字符宽度估数。
    中文字符按2倍宽度计算。
    """
    if not data:
        return []

    col_count = max(len(row) for row in data)
    if col_count == 0:
        return []

    # 估算每列最大内容宽度（字符单位）
    max_widths = [0.0] * col_count
    for row in data:
        for c_idx, cell in enumerate(row):
            if c_idx >= col_count:
                break
            text = cell.value
            # 估算宽度：ASCII字符=1，CJK字符=2
            w = sum(2 if ord(ch) > 0x4E00 else 1 for ch in text)
            max_widths[c_idx] = max(max_widths[c_idx], w)

    total = sum(max_widths)
    if total <= 0:
        return [usable_w / col_count] * col_count

    # 按比例分配，最小宽度10pt（约1.5个汉字）
    min_w = 10.0
    result = [max(w / total * usable_w, min_w) for w in max_widths]

    # 修正总量偏差
    diff = sum(result) - usable_w
    if abs(diff) > 0.1:
        max_idx = result.index(max(result))
        result[max_idx] -= diff

    return result


def _build_table_style_from_cells(
    data: list[list[CellData]],
    start_row: int = 0,
) -> TableStyle:
    """根据CellData列表的样式信息构建TableStyle。"""
    cmds: list[tuple] = []

    font = primary_font()

    for r_idx, row in enumerate(data):
        for c_idx, cell in enumerate(row):
            abs_row = start_row + r_idx

            # 背景色
            bg = _hex_to_reportlab_color(cell.style.bg_color)
            if bg:
                cmds.append(("BACKGROUND", (c_idx, abs_row), (c_idx, abs_row), bg))

            # 字号（限制最大7pt，适配A4横向多列布局）
            size = min(cell.style.font_size, 7)
            if size < 5:
                size = 7
            cmds.append(("FONTSIZE", (c_idx, abs_row), (c_idx, abs_row), size))

            # 字体
            cmds.append(("FONTNAME", (c_idx, abs_row), (c_idx, abs_row), font))

            # 对齐
            h_map = {"left": "LEFT", "center": "CENTER", "right": "RIGHT"}
            v_map = {"top": "TOP", "middle": "MIDDLE", "bottom": "BOTTOM"}
            cmds.append(("ALIGN", (c_idx, abs_row), (c_idx, abs_row),
                         h_map.get(cell.style.h_align, "CENTER")))
            cmds.append(("VALIGN", (c_idx, abs_row), (c_idx, abs_row),
                         v_map.get(cell.style.v_align, "MIDDLE")))

            # 边框 - 简化处理：统一使用细线网格
            # (后续统一添加GRID更高效)

    return TableStyle(cmds)


def render_statement_pdf(group: PosGroup, pdf_path: Path) -> bool:
    """将一个POS组渲染为PDF文件。"""
    register_chinese_fonts()
    font = primary_font()
    page_w, page_h = landscape(A4)
    margin = PAGE_MARGIN_CM * cm

    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=margin,
        bottomMargin=margin,
    )

    elements: list = []

    # ── 标题区 ──
    title_style = ParagraphStyle(
        "title", fontName=font, fontSize=FONT_SIZE_TITLE,
        leading=FONT_SIZE_TITLE + 4, alignment=1, spaceAfter=6,
    )
    subtitle_style = ParagraphStyle(
        "subtitle", fontName=font, fontSize=FONT_SIZE_SUBTITLE,
        leading=FONT_SIZE_SUBTITLE + 2, alignment=1, spaceAfter=4,
    )
    info_style = ParagraphStyle(
        "info", fontName=font, fontSize=8,
        leading=10, alignment=0, spaceAfter=2,
    )

    # 项目名 + 对账单标题
    date_str = group.statement_date.strftime("%Y-%m-%d") if group.statement_date else ""
    elements.append(Paragraph(
        f"{group.project}项目 POS刷卡对账单", title_style
    ))
    if date_str:
        elements.append(Paragraph(f"报表日期：{date_str}", subtitle_style))
    elements.append(Spacer(1, 4))

    # ── 汇总表格 ──
    if group.summary_rows:
        summary_data = []
        for row in group.summary_rows:
            summary_data.append([_cell_to_paragraph(c) for c in row])

        if summary_data:
            usable_w = page_w - 2 * margin
            col_widths_pt = _calc_col_widths(group.summary_rows, usable_w)

            tbl = Table(summary_data, colWidths=col_widths_pt)
            style_cmds = [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("FONTNAME", (0, 0), (-1, -1), font),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                ("TOPPADDING", (0, 0), (-1, -1), 1),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
            ]
            # 从单元格样式提取背景色等
            style_cmds.extend(_build_table_style_from_cells(group.summary_rows).getCommands())
            tbl.setStyle(TableStyle(style_cmds))
            elements.append(tbl)
            elements.append(Spacer(1, 6))

    # ── 明细表格 ──
    detail_data: list[list[Paragraph]] = []
    if group.detail_header:
        detail_data.append([_cell_to_paragraph(c) for c in group.detail_header])
    for row in group.detail_rows:
        detail_data.append([_cell_to_paragraph(c) for c in row])
    if group.subtotal_row:
        detail_data.append([_cell_to_paragraph(c) for c in group.subtotal_row])

    if detail_data:
        usable_w = page_w - 2 * margin
        # 使用原始CellData来计算列宽（比Paragraph更准确）
        width_source: list[list[CellData]] = []
        if group.detail_header:
            width_source.append(group.detail_header)
        width_source.extend(group.detail_rows)
        if group.subtotal_row:
            width_source.append(group.subtotal_row)
        col_widths_pt = _calc_col_widths(width_source, usable_w)

        tbl = Table(detail_data, colWidths=col_widths_pt, repeatRows=1)
        style_cmds = [
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("FONTNAME", (0, 0), (-1, -1), font),
            ("FONTSIZE", (0, 0), (-1, -1), 7),
            ("LEFTPADDING", (0, 0), (-1, -1), 2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 2),
            ("TOPPADDING", (0, 0), (-1, -1), 1),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ]

        # 表头背景色
        if group.detail_header:
            style_cmds.append(("BACKGROUND", (0, 0), (-1, 0),
                               colors.Color(0.94, 0.97, 0.92)))

        # 小计行样式（最后一行）
        if group.subtotal_row:
            last_row = len(detail_data) - 1
            style_cmds.append(("BACKGROUND", (0, last_row), (-1, last_row),
                               colors.Color(1.0, 1.0, 0.6)))  # #FFFF99
            style_cmds.append(("FONTNAME", (0, last_row), (-1, last_row), font))

        # 从单元格样式提取额外样式
        all_detail_cells = []
        if group.detail_header:
            all_detail_cells.append(group.detail_header)
        all_detail_cells.extend(group.detail_rows)
        if group.subtotal_row:
            all_detail_cells.append(group.subtotal_row)
        style_cmds.extend(_build_table_style_from_cells(all_detail_cells).getCommands())

        tbl.setStyle(TableStyle(style_cmds))
        elements.append(tbl)

    try:
        doc.build(elements)
        return pdf_path.exists()
    except Exception as e:
        print(f"  渲染PDF失败: {e}")
        return False


# ── 分隔页 ────────────────────────────────────────────────────────────

def create_separator_page(
    project: str,
    statement_count: int,
    date_range: str,
    pdf_path: Path,
) -> bool:
    """生成项目分隔页。"""
    register_chinese_fonts()
    font = primary_font()

    page_w, page_h = landscape(A4)
    margin = PAGE_MARGIN_CM * cm

    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=margin,
        bottomMargin=margin,
    )

    title_style = ParagraphStyle(
        "sep_title", fontName=font, fontSize=48,
        leading=56, alignment=1, spaceAfter=20,
    )
    sub_style = ParagraphStyle(
        "sep_sub", fontName=font, fontSize=24,
        leading=30, alignment=1, spaceAfter=12,
    )
    info_style = ParagraphStyle(
        "sep_info", fontName=font, fontSize=16,
        leading=22, alignment=1, spaceAfter=8,
    )

    elements = [
        Spacer(1, page_h * 0.25),
        Paragraph(project, title_style),
        Paragraph("POS 刷卡对账单", sub_style),
        Spacer(1, 20),
        Paragraph(f"对账单数量：{statement_count} 份", info_style),
        Paragraph(f"日期范围：{date_range}", info_style),
        Spacer(1, 30),
        Paragraph(f"生成日期：{datetime.now().strftime('%Y年%m月%d日')}", info_style),
    ]

    try:
        doc.build(elements)
        return pdf_path.exists()
    except Exception as e:
        print(f"  分隔页生成失败: {e}")
        return False


# ── PDF合并 ───────────────────────────────────────────────────────────

def merge_pdfs(pdf_paths: list[Path], output_path: Path) -> bool:
    """合并多个PDF文件。"""
    try:
        writer = PdfWriter()
        for pdf_path in pdf_paths:
            if pdf_path.exists():
                reader = PdfReader(str(pdf_path))
                for page in reader.pages:
                    writer.add_page(page)
        with output_path.open("wb") as f:
            writer.write(f)
        return output_path.exists()
    except Exception as e:
        print(f"PDF合并失败: {e}")
        return False


def count_pdf_pages(pdf_path: Path) -> int:
    """统计PDF页数。"""
    if not pdf_path.exists():
        return 0
    try:
        return len(PdfReader(str(pdf_path)).pages)
    except Exception:
        return 0


# ── 文件扫描 ──────────────────────────────────────────────────────────

def scan_xlsx_files(root: Path) -> list[Path]:
    """扫描POS目录下的xlsx文件。"""
    # 优先扫描 POS/ 子目录
    pos_dir = root / "POS"
    if pos_dir.exists():
        files = sorted(
            p for p in pos_dir.glob("SHOP.*.xlsx")
            if not p.name.startswith("~$")
        )
        if files:
            return files

    # 其次扫描根目录
    files = sorted(
        p for p in root.glob("SHOP.*.xlsx")
        if not p.name.startswith("~$")
    )
    if files:
        return files

    # 最后扫描ZIP文件
    zips = sorted(root.glob("SHOP.*.zip"))
    if zips:
        return _extract_zips(zips)

    return []


def _extract_zips(zip_paths: list[Path]) -> list[Path]:
    """从ZIP文件中提取xlsx到临时目录。"""
    temp_base = Path(tempfile.mkdtemp(prefix="pos_merge_"))
    xlsx_files: list[Path] = []

    for zip_path in zip_paths:
        with zipfile.ZipFile(zip_path) as archive:
            for name in archive.namelist():
                if name.endswith(".xlsx") and not name.startswith("~$"):
                    xlsx_bytes = archive.read(name)
                    out_path = temp_base / f"{zip_path.stem}_{name}"
                    out_path.parent.mkdir(parents=True, exist_ok=True)
                    with out_path.open("wb") as f:
                        f.write(xlsx_bytes)
                    xlsx_files.append(out_path)

    return sorted(xlsx_files)


# ── 主流程 ────────────────────────────────────────────────────────────

def format_date_range(groups: list[PosGroup]) -> str:
    """格式化日期范围。"""
    dates = sorted({g.statement_date for g in groups if g.statement_date})
    if not dates:
        return "未知"
    if len(dates) == 1:
        return dates[0].strftime("%Y-%m-%d")
    return f"{dates[0].strftime('%Y-%m-%d')} ~ {dates[-1].strftime('%Y-%m-%d')}"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="POS刷卡对账单合并PDF生成器（无COM依赖，ReportLab Platypus渲染）"
    )
    parser.add_argument(
        "--root", type=Path, default=None,
        help="7月对账单目录，默认为脚本所在目录",
    )
    parser.add_argument(
        "--output", type=Path, default=None,
        help="输出PDF路径",
    )
    parser.add_argument(
        "--project", type=str, default=None,
        choices=["茶马", "园城", "金阶"],
        help="仅处理指定项目",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    root = (args.root or Path(__file__).resolve().parent).resolve()

    print(f"扫描目录: {root}")
    xlsx_files = scan_xlsx_files(root)
    if not xlsx_files:
        raise SystemExit(f"未找到对账单文件: {root}")

    print(f"找到 {len(xlsx_files)} 个对账单文件")

    # 解析所有文件
    all_groups: list[PosGroup] = []
    for xlsx_path in xlsx_files:
        groups = parse_statement(xlsx_path)
        all_groups.extend(groups)
        proj_names = [g.project for g in groups]
        print(f"  {xlsx_path.name}: {len(groups)} 个POS组 ({', '.join(proj_names)})")

    if not all_groups:
        raise SystemExit("未解析到任何POS对账单数据")

    # 按项目分组
    project_groups: dict[str, list[PosGroup]] = {p: [] for p in PROJECT_ORDER}
    for g in all_groups:
        if args.project and g.project != args.project:
            continue
        if g.project in project_groups:
            project_groups[g.project].append(g)

    # 组内按日期排序
    for project in project_groups:
        project_groups[project].sort(
            key=lambda g: (g.statement_date or date.min, g.xlsx_name)
        )

    print("\n项目分布:")
    for project in PROJECT_ORDER:
        count = len(project_groups[project])
        print(f"  {project}: {count} 份")

    # 生成PDF
    temp_base = Path(tempfile.mkdtemp(prefix="pos_pdf_"))
    pdf_files: list[Path] = []
    project_page_stats: dict[str, int] = {}

    for project in PROJECT_ORDER:
        groups = project_groups[project]
        if not groups:
            continue

        print(f"\n处理项目: {project}（{len(groups)} 份）")
        pages_before = sum(count_pdf_pages(p) for p in pdf_files)

        # 分隔页
        separator_path = temp_base / f"separator_{project}.pdf"
        date_range = format_date_range(groups)
        if create_separator_page(project, len(groups), date_range, separator_path):
            pdf_files.append(separator_path)
            print(f"  已生成分隔页")

        # 逐份渲染对账单
        for i, group in enumerate(groups):
            pdf_path = temp_base / f"{project}_{i:03d}_{group.pos_code}.pdf"
            if render_statement_pdf(group, pdf_path):
                pdf_files.append(pdf_path)
                pages = count_pdf_pages(pdf_path)
                print(f"  已渲染: {group.xlsx_name} ({pages} 页)")
            else:
                print(f"  渲染失败: {group.xlsx_name}")

        pages_after = sum(count_pdf_pages(p) for p in pdf_files)
        project_page_stats[project] = pages_after - pages_before

    if not pdf_files:
        raise SystemExit("没有成功生成的PDF文件")

    # 合并
    if args.output:
        output_path = args.output
    else:
        timestamp = datetime.now().strftime("%Y%m%d")
        output_path = root / f"POS刷卡对账单合并_{timestamp}.pdf"

    if merge_pdfs(pdf_files, output_path):
        total_pages = count_pdf_pages(output_path)
        size_mb = output_path.stat().st_size / 1024 / 1024
        print(f"\n✅ 合并完成: {output_path}")
        print(f"   总页数: {total_pages}")
        print(f"   文件大小: {size_mb:.1f} MB")
        print("   各项目页数:")
        for project, pages in project_page_stats.items():
            print(f"     {project}: {pages} 页")
    else:
        raise SystemExit("PDF合并失败")

    # 清理临时文件
    shutil.rmtree(temp_base, ignore_errors=True)
    print("   临时文件已清理")


if __name__ == "__main__":
    main()
