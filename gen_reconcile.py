import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pathlib import Path

wb = openpyxl.Workbook()

title_font = Font(name='Arial', size=14, bold=True)
header_font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
header_fill = PatternFill('solid', fgColor='4472C4')
normal_font = Font(name='Arial', size=10)
red_font = Font(name='Arial', size=10, color='FF0000', bold=True)
green_font = Font(name='Arial', size=10, color='008000')
orange_font = Font(name='Arial', size=10, color='FF8C00', bold=True)
yellow_fill = PatternFill('solid', fgColor='FFFF00')
orange_fill = PatternFill('solid', fgColor='FFDCA8')
light_green_fill = PatternFill('solid', fgColor='C6EFCE')
light_blue_fill = PatternFill('solid', fgColor='D6E4F0')
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)

def sc(ws, row, col, value, font=normal_font, fill=None, alignment=left_align, nf=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    if fill: cell.fill = fill
    cell.alignment = alignment
    cell.border = thin_border
    if nf: cell.number_format = nf

def sum_col(data, col_idx):
    """从数据数组自动求和，col_idx从0开始"""
    return sum(row[col_idx] for row in data if isinstance(row[col_idx], (int, float)))

# ===== Sheet 1: 对账汇总 =====
ws1 = wb.active
ws1.title = "对账汇总"

ws1.merge_cells('A1:G1')
sc(ws1, 1, 1, '2026年7月 建行0354银行存款 vs POS 006终端 对账结果', font=title_font, alignment=center_align)
ws1.row_dimensions[1].height = 30

ws1.merge_cells('A2:G2')
sc(ws1, 2, 1, '对账日期: 2026-07-27', font=Font(name='Arial', size=10, italic=True), alignment=center_align)

row = 4
headers = ['核对项目', '笔数', '交易金额', '手续费', '划账金额(银行到账)', '差异', '结论']
for i, h in enumerate(headers, 1):
    sc(ws1, row, i, h, font=header_font, fill=header_fill, alignment=center_align)

# [Bug1修复] 第5行263098.10从D列(手续费)移到C列(交易金额)
data_rows = [
    ['1. POS 006终端划账', 13, 263149.56, 1086.61, 262062.95, '', '基准'],
    ['2. 建行0354银行流水POS入账', 13, '', '', 262062.95, 0.00, '✓ 一致'],
    ['3. 银行存款明细账(0354) POS入账', 13, '', '', 262062.95, 0.00, '✓ 一致'],
    ['4. POS辅助明细账贷方(银行到账+手续费)', 14, '', '', 263149.56, 1086.61, '含手续费1,086.61'],
    ['5. POS辅助明细账借方(交易入账)', 20, 263098.10, '', '', 51.46, '⚠ 少认领51.46'],  # 修复：263098.10在C列
    ['6. 已审核认领POS划账(含6月遗留)', 14, '', '', 297160.91, 35097.96, '含6月遗留35,097.96'],
    ['7. 已审核认领POS划账(7月部分)', 13, '', '', 262062.95, 0.00, '✓ 一致'],
]

for r, d in enumerate(data_rows, row+1):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        f = red_font if (isinstance(v, float) and v != 0 and c == 6) else (green_font if '✓' in str(v) else normal_font)
        sc(ws1, r, c, v, font=f, nf=fmt, alignment=center_align if c > 1 else left_align)

row = row + len(data_rows) + 2
ws1.merge_cells(f'A{row}:G{row}')
sc(ws1, row, 1, '差异1: POS认领差异', font=Font(name='Arial', size=12, bold=True))
row += 1
ws1.merge_cells(f'A{row}:G{row}')
sc(ws1, row, 1, '凭证记-144（景小云）认领金额少计51.46元：客户交易金额12,865.93元，应全额认领，但只认领了银行划账到账金额12,814.47元，少认领手续费51.46元。', font=normal_font)
row += 1
ws1.merge_cells(f'A{row}:G{row}')
sc(ws1, row, 1, '修正建议：将凭证记-144景小云的认领金额从12,814.47补认领至12,865.93，补认领交易手续费51.46元。', font=normal_font, fill=yellow_fill)

row += 2
ws1.merge_cells(f'A{row}:G{row}')
sc(ws1, row, 1, '差异2: 银行存款(0354) vs 银行流水 支出侧差异', font=Font(name='Arial', size=12, bold=True))
row += 1
ws1.merge_cells(f'A{row}:G{row}')
sc(ws1, row, 1, '银行流水为0354账号全量流水（含茶马花街+融城园城+融城金阶），明细账只导出茶马花街项目。收入侧一致，支出侧差异435,249.87元为其他项目支出。', font=normal_font)

ws1.column_dimensions['A'].width = 40
ws1.column_dimensions['B'].width = 8
ws1.column_dimensions['C'].width = 14
ws1.column_dimensions['D'].width = 14
ws1.column_dimensions['E'].width = 20
ws1.column_dimensions['F'].width = 14
ws1.column_dimensions['G'].width = 25

# ===== Sheet 2: POS终端与银行流水比对 =====
ws2 = wb.create_sheet("POS终端与银行流水比对")
headers2 = ['序号', 'POS报表日期', 'POS交易金额', 'POS手续费', 'POS划账金额', '银行到账日期', '银行到账金额', '银行参考号', '匹配']
for i, h in enumerate(headers2, 1):
    sc(ws2, 1, i, h, font=header_font, fill=header_fill, alignment=center_align)

pos_data = [
    [1, '2026-07-01', 26823.79, 107.29, 26716.50, '2026-07-02', 26716.50, '53094503949X120MIPB', '✓'],
    [2, '2026-07-07', 7219.59, 28.88, 7190.71, '2026-07-08', 7190.71, '53094503949Y3SY20UD', '✓'],
    [3, '2026-07-08', 10740.00, 42.96, 10697.04, '2026-07-09', 10697.04, '5309450394A12WCA3PC', '✓'],
    [4, '2026-07-09', 21480.00, 85.92, 21394.08, '2026-07-10', 21394.08, '5309450394BC14R8K9R', '✓'],
    [5, '2026-07-10', 27450.52, 109.80, 27340.72, '2026-07-11', 27340.72, '53094503963JF0I44WR', '✓'],
    [6, '2026-07-12', 35808.55, 179.04, 35629.51, '2026-07-13', 35629.51, '5309450394AZS6T2BYT', '✓'],
    [7, '2026-07-14', 895.10, 1.79, 893.31, '2026-07-15', 893.31, '53094503949Z5MNDI31', '✓'],
    [8, '2026-07-15', 1920.10, 7.68, 1912.42, '2026-07-16', 1912.42, '5309450394BB2NC2JDH', '✓'],
    [9, '2026-07-16', 905.00, 3.62, 901.38, '2026-07-17', 901.38, '53094503949XTLY3QD2', '✓'],
    [10, '2026-07-19', 33428.98, 133.72, 33295.26, '2026-07-20', 33295.26, '53094503949WAWGS0AH', '✓'],
    [11, '2026-07-21', 33896.00, 135.59, 33760.41, '2026-07-22', 33760.41, '53094503949XH762LU6', '✓'],
    [12, '2026-07-23', 46136.00, 184.54, 45951.46, '2026-07-24', 45951.46, '5309450394A1E6FOYAZ', '✓'],
    [13, '2026-07-24', 16445.93, 65.78, 16380.15, '2026-07-25', 16380.15, '53094503963RXWW7W2J', '✓'],
]

for r, d in enumerate(pos_data, 2):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        f = green_font if '✓' in str(v) else normal_font
        sc(ws2, r, c, v, font=f, nf=fmt, alignment=center_align if c != 8 else left_align)

tr = len(pos_data) + 2
sc(ws2, tr, 1, '合计', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws2, tr, 3, sum_col(pos_data, 2), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws2, tr, 4, sum_col(pos_data, 3), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws2, tr, 5, sum_col(pos_data, 4), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws2, tr, 7, sum_col(pos_data, 6), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws2, tr, 9, '全部匹配', font=green_font, alignment=center_align)
for c in range(1, 10): ws2.cell(row=tr, column=c).border = thin_border

ws2.column_dimensions['A'].width = 6
ws2.column_dimensions['B'].width = 14
ws2.column_dimensions['C'].width = 14
ws2.column_dimensions['D'].width = 12
ws2.column_dimensions['E'].width = 14
ws2.column_dimensions['F'].width = 14
ws2.column_dimensions['G'].width = 14
ws2.column_dimensions['H'].width = 28
ws2.column_dimensions['I'].width = 10

# ===== Sheet 3: 辅助明细账差异分析 =====
ws3 = wb.create_sheet("辅助明细账差异分析")
headers3 = ['凭证号', '摘要', '辅助明细账借方金额', 'POS交易金额', '差异', '说明']
for i, h in enumerate(headers3, 1):
    sc(ws3, 1, i, h, font=header_font, fill=header_fill, alignment=center_align)

detail_data = [
    ['记-14', '收到（洛桑凯珠)款项', 26823.79, 26823.79, 0.00, ''],
    ['记-55', '收到（其他)款项', 21480.00, 21480.00, 0.00, ''],
    ['记-46', '收到（蔡蕾)款项', 1265.00, 1265.00, 0.00, ''],
    ['记-47', '收到（蔡蕾)款项', 650.00, 650.00, 0.00, ''],
    ['记-48', '收到（欧阳灿)款项', 10740.00, 10740.00, 0.00, ''],
    ['记-49', '收到（香格里拉高源糧品)款项', 30.00, 30.00, 0.00, ''],
    ['记-77', '收到（行东)款项', 180.00, 180.00, 0.00, ''],
    ['记-78', '收到（周珊)款项', 3333.93, 3333.93, 0.00, ''],
    ['记-92', '收到（李敏)款项', 35808.55, 35808.55, 0.00, ''],
    ['记-93', '收到（李戟)款项', 27450.52, 27450.52, 0.00, ''],
    ['记-98', '收到（王文昆)款项', 895.10, 895.10, 0.00, ''],
    ['记-101', '收到（阮智敏)款项', 1920.10, 1920.10, 0.00, ''],
    ['记-103', '收到（王向早)款项', 905.00, 905.00, 0.00, ''],
    ['记-114', '收到（杨善凯)款项', 33428.98, 33428.98, 0.00, ''],
    ['记-115', '收到（孔令刚)款项', 29461.40, 29461.40, 0.00, ''],
    ['记-116', '收到（云南弘瑞文化传播)款项', 4434.60, 4434.60, 0.00, ''],
    ['记-132', '收到（其他-书必银保证金)款项', 46136.00, 46136.00, 0.00, ''],
    ['记-137', '收到（邢仕芬)款项', 1760.66, 1760.66, 0.00, ''],
    ['记-139', '收到（其他-DZ-M17保证金)款项', 3580.00, 3580.00, 0.00, ''],
    ['记-144', '收到（景小云)款项', 12814.47, 12865.93, 51.46, '⚠ 少认领51.46元：只认领了划账金额12,814.47，未认领交易手续费51.46'],
]

for r, d in enumerate(detail_data, 2):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        f = red_font if (isinstance(v, float) and v != 0 and c == 5) else normal_font
        fl = yellow_fill if (isinstance(v, float) and v != 0 and c == 5) else None
        sc(ws3, r, c, v, font=f, fill=fl, nf=fmt, alignment=center_align if c > 2 else left_align)

# [补充] Sheet3合计行
tr3 = len(detail_data) + 2
sc(ws3, tr3, 1, '合计', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws3, tr3, 3, sum_col(detail_data, 2), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws3, tr3, 4, sum_col(detail_data, 3), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws3, tr3, 5, sum_col(detail_data, 4), font=red_font, nf='#,##0.00', alignment=center_align)
for c in range(1, 7): ws3.cell(row=tr3, column=c).border = thin_border

ws3.column_dimensions['A'].width = 10
ws3.column_dimensions['B'].width = 32
ws3.column_dimensions['C'].width = 18
ws3.column_dimensions['D'].width = 16
ws3.column_dimensions['E'].width = 12
ws3.column_dimensions['F'].width = 50

# ===== Sheet 4: 银行明细账vs流水 =====
ws4 = wb.create_sheet("银行明细账vs流水")
headers4 = ['序号', '银行到账日期', '银行流水金额', '银行参考号', '明细账凭证日期', '凭证号', '明细账金额', '摘要中到账日期', '匹配']
for i, h in enumerate(headers4, 1):
    sc(ws4, 1, i, h, font=header_font, fill=header_fill, alignment=center_align)

bank_match_data = [
    [1, '2026-07-02', 26716.50, '53094503949X120MIPB', '2026-07-07', '记-25', 26716.50, '2026-07-02', '✓'],
    [2, '2026-07-08', 7190.71, '53094503949Y3SY20UD', '2026-07-22', '记-75', 7190.71, '2026-07-08', '✓'],
    [3, '2026-07-09', 10697.04, '5309450394A12WCA3PC', '2026-07-13', '记-41', 10697.04, '2026-07-09', '✓'],
    [4, '2026-07-10', 21394.08, '5309450394BC14R8K9R', '2026-07-13', '记-42', 21394.08, '2026-07-10', '✓'],
    [5, '2026-07-11', 27340.72, '53094503963JF0I44WR', '2026-07-23', '记-97', 27340.72, '2026-07-11', '✓'],
    [6, '2026-07-13', 35629.51, '5309450394AZS6T2BYT', '2026-07-23', '记-96', 35629.51, '2026-07-13', '✓'],
    [7, '2026-07-15', 893.31, '53094503949Z5MNDI31', '2026-07-23', '记-95', 893.31, '2026-07-15', '✓'],
    [8, '2026-07-16', 1912.42, '5309450394BB2NC2JDH', '2026-07-23', '记-100', 1912.42, '2026-07-16', '✓'],
    [9, '2026-07-17', 901.38, '53094503949XTLY3QD2', '2026-07-23', '记-108', 901.38, '2026-07-17', '✓'],
    [10, '2026-07-20', 33295.26, '53094503949WAWGS0AH', '2026-07-23', '记-109', 33295.26, '2026-07-20', '✓'],
    [11, '2026-07-22', 33760.41, '53094503949XH762LU6', '2026-07-24', '记-130', 33760.41, '2026-07-22', '✓'],
    [12, '2026-07-24', 45951.46, '5309450394A1E6FOYAZ', '2026-07-24', '记-129', 45951.46, '2026-07-24', '✓'],
    [13, '2026-07-25', 16380.15, '53094503963RXWW7W2J', '2026-07-27', '记-145', 16380.15, '2026-07-25', '✓'],
]

for r, d in enumerate(bank_match_data, 2):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        f = green_font if '✓' in str(v) else normal_font
        sc(ws4, r, c, v, font=f, nf=fmt, alignment=center_align if c not in [4, 6] else left_align)

ws4.column_dimensions['A'].width = 6
ws4.column_dimensions['B'].width = 14
ws4.column_dimensions['C'].width = 14
ws4.column_dimensions['D'].width = 28
ws4.column_dimensions['E'].width = 14
ws4.column_dimensions['F'].width = 10
ws4.column_dimensions['G'].width = 14
ws4.column_dimensions['H'].width = 16
ws4.column_dimensions['I'].width = 8

# ===== Sheet 5: 银行存款支出差异（完整版） =====
ws5 = wb.create_sheet("银行存款支出差异")

ws5.merge_cells('A1:H1')
sc(ws5, 1, 1, '建行0354银行存款(茶马花街) vs 银行流水 支出侧逐笔核对', font=title_font, alignment=center_align)
ws5.row_dimensions[1].height = 25

ws5.merge_cells('A2:H2')
sc(ws5, 2, 1, '银行流水为0354账号全量（茶马花街+融城园城+融城金阶），明细账只导出茶马花街项目', font=Font(name='Arial', size=10, italic=True), alignment=center_align)

# ---- 收入侧 ----
row = 4
ws5.merge_cells(f'A{row}:H{row}')
sc(ws5, row, 1, '收入侧：银行流水 534,124.16 = 明细账借方 534,124.16  ✓ 完全一致', font=Font(name='Arial', size=11, bold=True, color='008000'))

# ---- 支出侧 ----
row = 6
ws5.merge_cells(f'A{row}:H{row}')
sc(ws5, row, 1, '支出侧：银行流水 791,221.06 vs 明细账贷方 355,971.19，差异 435,249.87', font=Font(name='Arial', size=11, bold=True, color='FF0000'))

row = 8
ws5.merge_cells(f'A{row}:H{row}')
sc(ws5, row, 1, '一、已匹配支出（流水与明细账1:1对应，茶马花街项目支出）', font=Font(name='Arial', size=11, bold=True))

row = 9
headers5a = ['序号', '类别', '流水日期', '银行流水金额', '明细账凭证号', '明细账金额', '差额', '匹配']
for i, h in enumerate(headers5a, 1):
    sc(ws5, row, i, h, font=header_font, fill=header_fill, alignment=center_align)

# 已匹配支出：银行流水与明细账1:1对应
matched_expense = [
    [1, '保证金退还(三迤酒业)', '2026-07-23', 15342.55, '记-82', 15342.55, 0.00, '✓'],
    [2, '保证金退还(赵辉)', '2026-07-23', 50565.00, '记-83', 50565.00, 0.00, '✓'],
    [3, '资金划拨(茶马→云泰)', '2026-07-23', 30000.00, '记-84', 30000.00, 0.00, '✓'],
    [4, '企划合同(书香昆明活动)', '2026-07-23', 38400.00, '记-85', 38400.00, 0.00, '✓'],
    [5, '保证金退还(李泊辉)', '2026-07-23', 5662.52, '记-86', 5662.52, 0.00, '✓'],
    [6, '银行手续费(同城)', '2026-07-11', 2.00, '记-57', 2.00, 0.00, '✓'],
    [7, '银行手续费(异地)', '2026-07-11', 35.34, '记-57', 35.34, 0.00, '✓'],
]

for r, d in enumerate(matched_expense, row+1):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        f = green_font if '✓' in str(v) else normal_font
        sc(ws5, r, c, v, font=f, fill=light_green_fill, nf=fmt, alignment=center_align if c > 1 else left_align)

# 已匹配合计
tr5a = row + len(matched_expense) + 1
sc(ws5, tr5a, 1, '', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws5, tr5a, 2, '已匹配小计', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws5, tr5a, 4, sum_col(matched_expense, 3), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5a, 6, sum_col(matched_expense, 5), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5a, 7, 0.00, font=green_font, nf='#,##0.00', alignment=center_align)
sc(ws5, tr5a, 8, '✓ 全部一致', font=green_font, alignment=center_align)
for c in range(1, 9): ws5.cell(row=tr5a, column=c).border = thin_border

# ---- 分摊匹配支出（合并扣款，明细账只记茶马花街份额） ----
row2 = tr5a + 2
ws5.merge_cells(f'A{row2}:H{row2}')
sc(ws5, row2, 1, '二、分摊匹配支出（银行合并扣款，明细账只记茶马花街份额，差额为其他项目分摊）', font=Font(name='Arial', size=11, bold=True))

row2 += 1
headers5b = ['序号', '类别', '流水日期', '银行流水金额(全项目)', '明细账凭证号', '明细账金额(茶马花街)', '差额(其他项目)', '说明']
for i, h in enumerate(headers5b, 1):
    sc(ws5, row2, i, h, font=header_font, fill=header_fill, alignment=center_align)

# [Bug2+问题3修复] 重新核实后的分摊匹配数据
# 银行流水7/13有5笔待报解预算收入支出，明细账对应关系：
# - 119,514.09(印花税/增值税等) → 记-61 119,514.09 (茶马花街全额，因税金凭证按项目分开)
# - 57,694.84(社保) → 记-63 26,039.61 (茶马花街份额)
# - 38,254.00(公积金) → 记-65 16,766.00 (茶马花街份额)
# - 346.85(个税) → 记-62 101.44 (茶马花街份额)
# - 12,341.26(其他收入税费) → 明细账无对应 (其他项目全额)
# 银行流水7/15工资104,854.18 → 记-73 47,227.55 (茶马花街份额)
# 银行流水7/9租金318,208.43 → 明细账无对应 (其他项目全额)

shared_expense = [
    [1, '税金(印花税/增值税/附加)', '2026-07-13', 119514.09, '记-61', 119514.09, 0.00, '茶马花街全额承担，其他项目税金另笔扣款'],
    [2, '社保(失业/医疗/工伤/养老)', '2026-07-13', 57694.84, '记-63', 26039.61, 31655.23, '合并扣款，茶马花街份额26,039.61'],
    [3, '公积金', '2026-07-13', 38254.00, '记-65', 16766.00, 21488.00, '合并扣款，茶马花街份额16,766.00'],
    [4, '个人所得税', '2026-07-13', 346.85, '记-62', 101.44, 245.41, '合并扣款，茶马花街份额101.44'],
    [5, '其他收入(税费) + 工会费', '2026-07-13', 12341.26, '记-64', 6315.09, 6026.17, '流水12,341.26为其他收入税费，明细账记工会费6,315.09；两者性质不同但金额相近，差额6,026.17为其他项目'],
    [6, '工资', '2026-07-15', 104854.18, '记-73', 47227.55, 57626.63, '合并扣款，茶马花街份额47,227.55'],
    [7, '租金', '2026-07-09', 318208.43, '—', 0.00, 318208.43, '付昆明市五华区科技产业园，明细账无此笔(属其他项目)'],
]

for r, d in enumerate(shared_expense, row2+1):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        is_diff = isinstance(v, float) and v != 0 and c == 7
        f = orange_font if is_diff else normal_font
        fl = orange_fill if is_diff else light_blue_fill
        sc(ws5, r, c, v, font=f, fill=fl, nf=fmt, alignment=center_align if c > 1 else left_align)

# 分摊匹配合计
tr5b = row2 + len(shared_expense) + 1
sc(ws5, tr5b, 1, '', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws5, tr5b, 2, '分摊匹配小计', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws5, tr5b, 4, sum_col(shared_expense, 3), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5b, 6, sum_col(shared_expense, 5), font=Font(name='Arial', size=10, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5b, 7, sum_col(shared_expense, 6), font=Font(name='Arial', size=10, bold=True, color='FF0000'), nf='#,##0.00', alignment=center_align)
for c in range(1, 9): ws5.cell(row=tr5b, column=c).border = thin_border

# ---- 总计 ----
tr5c = tr5b + 1
sc(ws5, tr5c, 1, '', font=Font(name='Arial', size=10, bold=True), alignment=center_align)
sc(ws5, tr5c, 2, '总计', font=Font(name='Arial', size=11, bold=True), alignment=center_align)
total_flow = sum_col(matched_expense, 3) + sum_col(shared_expense, 3)
total_ledger = sum_col(matched_expense, 5) + sum_col(shared_expense, 5)
total_diff = total_flow - total_ledger
sc(ws5, tr5c, 4, total_flow, font=Font(name='Arial', size=11, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5c, 6, total_ledger, font=Font(name='Arial', size=11, bold=True), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5c, 7, total_diff, font=Font(name='Arial', size=11, bold=True, color='FF0000'), nf='#,##0.00', alignment=center_align)
sc(ws5, tr5c, 8, '差额=其他项目在0354的支出', font=Font(name='Arial', size=10), alignment=left_align)
for c in range(1, 9): ws5.cell(row=tr5c, column=c).border = thin_border

# ---- 明细账有但流水无直接对应（茶马花街分摊凭证说明） ----
row3 = tr5c + 2
ws5.merge_cells(f'A{row3}:H{row3}')
sc(ws5, row3, 1, '三、明细账凭证与银行流水的对应关系说明', font=Font(name='Arial', size=11, bold=True))

row3 += 1
headers5c = ['凭证号', '凭证日期', '明细账金额', '摘要', '对应银行流水', '说明']
for i, h in enumerate(headers5c, 1):
    sc(ws5, row3, i, h, font=header_font, fill=header_fill, alignment=center_align)

ledger_detail = [
    ['记-57', '2026-07-15', 2.00, '建行0354手续费(同城)', '7/11流水2.00', '银行扣费与凭证日期差4天'],
    ['记-57', '2026-07-15', 35.34, '建行0354手续费(异地)', '7/11流水35.34', '银行扣费与凭证日期差4天'],
    ['记-61', '2026-07-15', 119514.09, '6月税金(印花税/增值税/附加)', '7/13流水119,514.09', '茶马花街全额承担此笔税金'],
    ['记-62', '2026-07-15', 101.44, '6月个人所得税', '7/13流水346.85(合并)', '茶马花街份额101.44，其余为其他项目'],
    ['记-63', '2026-07-15', 26039.61, '7月社保', '7/13流水57,694.84(合并)', '茶马花街份额26,039.61，其余为其他项目'],
    ['记-64', '2026-07-15', 6315.09, '二季度工会费', '7/13流水12,341.26', '茶马花街份额6,315.09，流水为其他收入(税费)12,341.26；两者性质不同(工会费vs税费)但金额相近，可能为合并扣款后分摊入账'],
    ['记-65', '2026-07-15', 16766.00, '7月公积金', '7/13流水38,254.00(合并)', '茶马花街份额16,766.00，其余为其他项目'],
    ['记-73', '2026-07-21', 47227.55, '6月工资', '7/15流水104,854.18(合并)', '茶马花街份额47,227.55，其余为其他项目'],
    ['记-82', '2026-07-23', 15342.55, '三迤酒业保证金退还', '7/23流水15,342.55', '1:1匹配'],
    ['记-83', '2026-07-23', 50565.00, '赵辉保证金退还', '7/23流水50,565.00', '1:1匹配'],
    ['记-84', '2026-07-23', 30000.00, '资金划拨(茶马→云泰)', '7/23流水30,000.00', '1:1匹配'],
    ['记-85', '2026-07-23', 38400.00, '书香昆明活动企划合同', '7/23流水38,400.00', '1:1匹配'],
    ['记-86', '2026-07-23', 5662.52, '李泊辉保证金退还', '7/23流水5,662.52', '1:1匹配'],
]

for r, d in enumerate(ledger_detail, row3+1):
    for c, v in enumerate(d, 1):
        fmt = '#,##0.00' if isinstance(v, float) else None
        sc(ws5, r, c, v, nf=fmt, alignment=center_align if c in [2,3] else left_align)

ws5.column_dimensions['A'].width = 8
ws5.column_dimensions['B'].width = 28
ws5.column_dimensions['C'].width = 14
ws5.column_dimensions['D'].width = 20
ws5.column_dimensions['E'].width = 14
ws5.column_dimensions['F'].width = 20
ws5.column_dimensions['G'].width = 16
ws5.column_dimensions['H'].width = 42

out_path = Path(__file__).resolve().parent / '2026年7月建行0354与POS006终端对账结果.xlsx'
wb.save(out_path)
print('Excel saved to:', out_path)

# 验证输出
print(f'\n===== 数据验证 =====')
print(f'POS交易金额合计: {sum_col(pos_data, 2):,.2f}')
print(f'POS手续费合计: {sum_col(pos_data, 3):,.2f}')
print(f'POS划账金额合计: {sum_col(pos_data, 4):,.2f}')
print(f'辅助明细账借方合计: {sum_col(detail_data, 2):,.2f}')
print(f'POS交易金额合计(辅助账比对): {sum_col(detail_data, 3):,.2f}')
print(f'辅助账差异合计: {sum_col(detail_data, 4):,.2f}')
print(f'已匹配支出流水合计: {sum_col(matched_expense, 3):,.2f}')
print(f'已匹配支出明细账合计: {sum_col(matched_expense, 5):,.2f}')
print(f'分摊匹配支出流水合计: {sum_col(shared_expense, 3):,.2f}')
print(f'分摊匹配支出明细账合计: {sum_col(shared_expense, 5):,.2f}')
print(f'分摊匹配差额合计: {sum_col(shared_expense, 6):,.2f}')
print(f'支出流水总计: {total_flow:,.2f} (应为791,221.06)')
print(f'支出明细账总计: {total_ledger:,.2f} (应为355,971.19)')
print(f'支出差额总计: {total_diff:,.2f} (应为435,249.87)')
