# 银行回单裁切与POS刷卡对账单合并PDF — 设计文档

- 日期: 2026-07-16
- 作者: 财务自动化项目
- 状态: 待评审

## 1. 背景与目标

### 1.1 业务背景

云南云泰商业管理有限公司有三个商业项目（融城金阶、融城园城、茶马花街），通过建行POS商户编号 `105731065130066` 统一收款，按POS终端后4位区分项目：

| POS编号后4位 | 项目名 |
|---|---|
| 0002 | 融城金阶（金阶） |
| 0005 | 融城园城（园城） |
| 0006 | 茶马花街（茶马） |

每日POS交易通过建行商户服务平台导出xlsx对账单（`SHOP.105731065130066.YYYYMMDD.zip`），清算款通过银行回单到账。当前已有工具能解析xlsx对账单生成项目台账、合并POS对账单PDF、做三方对账差异分析。

### 1.2 待解决问题

当前流程缺少**银行回单与POS交易的物理关联**——回单PDF是多张回单混合在一页的，无法按笔对应到具体POS交易组。需要：

1. 从银行回单PDF中**按笔裁切**出每张POS清算回单
2. 将裁切后的回单与POS交易**关联匹配**
3. 按项目分组，将POS对账单与对应回单**合并PDF**

### 1.3 项目目标

- **核心交付**：3个合并PDF（茶马/园城/金阶各1份），每笔POS对账单页后紧跟匹配的银行回单页
- **可行性验证**：自动匹配率≥95%
- **测试算法**：多键组合匹配算法的准确率评估

## 2. 数据资产现状

### 2.1 银行回单PDF（输入A）

根目录下共10份多页PDF，覆盖2026年1-6月：

| 文件 | 账户 | 时间段 |
|---|---|---|
| 云南0354建行2026.1-3回单.pdf | 建行 0354 | 1-3月 |
| 云南0354建行2026.4回单.pdf | 建行 0354 | 4月 |
| 云南0354建行2026.5.1-6.15回单.pdf | 建行 0354 | 5.1-6.15 |
| 云南0354建行6.15-6.30回单(1).pdf | 建行 0354 | 6.15-6.30 |
| 云南0956建行2026.1-3回单.pdf 等3份 | 建行 0956 | 1-6月 |
| 云南中行2026.1-4回单.pdf / 5-6回单 | 中行 | 1-6月 |
| 平安5600平安银行2026.1-6回单.pdf | 平安 5600 | 1-6月 |
| 平安8158平安银行2026.1-6回单.pdf | 平安 8158 | 1-6月 |

**关键结构特征**（以0354建行为例，已验证）：
- 前1-2页：A4竖版电子缴税付款凭证（页高595pt），**非POS交易，跳过**
- 第3页起：A3横版银行单位客户专用回单（页高842pt），每页3张回单
- POS清算回单特征：付款方"待清算间联商户消费款户"，用途字段含 `收单清算款105731065130066XXXX`（XXXX=项目代码）
- 非POS回单（电汇/转账等）用途字段不含"收单清算款"，跳过

### 2.2 POS刷卡对账单（输入B）

`POS刷卡清单/01_刷卡对账单_按年份/` 下按年度组织：
- 2022年~2026年共5个年度目录
- 两种格式：SHOP.*.zip（内含xlsx）和 15000096775600_*.zip（内含PDF，早期格式）
- 每份xlsx含：人民币卡汇总单 + 终端交易明细（按POS编号分组，含终端小计行）

### 2.3 现有代码资产（复用）

| 脚本 | 路径 | 功能 | 复用方式 |
|---|---|---|---|
| generate_pos_ledger.py | 2026年/06/ | 解析POS zip→项目台账xlsx | 阶段1直接调用，不改动 |
| batch_print_pos_pdf.py | 2026年/06/ | xlsx对账单批量打印合并PDF | 阶段3复用其PDF合并逻辑 |
| analyze_pos_reconciliation.py | 2026年/06/ | POS↔明细账↔认领三方对账 | 参考匹配评分算法 |

## 3. 设计决策（用户确认）

| 决策点 | 选择 | 理由 |
|---|---|---|
| 裁切粒度 | 按交易笔裁切（每张回单=1笔） | 对账最理想粒度，回单有清晰的文本分隔标记 |
| 整体方案 | 分阶段混合（3阶段） | 先验证可行性再投入物理裁切，风险最低 |
| 回单范围 | 仅处理POS清算回单 | 用途含"收单清算款"的才是POS交易，其他跳过 |
| 匹配键 | 项目代码+交易净额+交易笔数+交易日期 | 多键组合降低歧义 |
| 合并PDF编排 | 按项目分组（茶马/园城/金阶各1份） | 项目维度对账清晰 |
| 成功标准 | 匹配率≥95% | 高标准验证算法可靠性 |

## 4. 技术可行性验证（已通过）

### 4.1 回单裁切可行性

已用pdfplumber验证`云南0354建行2026.5.1-6.15回单.pdf`：
- 每张回单以"中国建设银行单位客户专用回单 No："文本开头
- 同页3张回单的Y坐标分隔清晰：top=23.4 / 304.1 / 584.7（页高841.875）
- 可通过关键词定位+Y坐标切割实现按笔裁切

### 4.2 字段提取可行性

已验证可从POS清算回单文本中正则提取全部4个匹配键：

```
日期: 2026年05月01日          → re.search(r'(\d{4}年\d{2}月\d{2}日)')
交易金额: ￥17,292.50         → re.search(r'交易金额[：:]\s*￥([\d,.]+)')
手续费: ￥69.17               → re.search(r'手续费[：:]\s*￥([\d,.]+)')
交易净额: ￥17,223.33          → re.search(r'交易净计金额[：:]\s*￥([\d,.]+)')
交易笔数: 1笔                 → re.search(r'交易笔数[：:]\s*(\d+)\s*笔')
项目代码: 0002                → re.search(r'收单清算款(\d+)', 用途文本)[-4:]
```

### 4.3 POS侧数据对应

已验证POS对账单xlsx的结构：
- 每份xlsx对应一个报表日期
- 终端交易明细按POS编号分组（如`POS编号：105731065130066#0002`）
- 每组"终端小计"行的金额合计 = 银行回单对应字段
- 结算账号 `530501****000354` 对应建行0354账户

## 5. 详细设计

### 5.1 阶段1：可行性验证

#### 5.1.1 bank_receipt_parser.py — 回单文本提取与字段解析

**职责**：从银行回单PDF中提取所有POS清算回单的结构化字段。

**输入**：银行回单PDF路径列表
**输出**：`List[ReceiptRecord]`

```python
@dataclass
class ReceiptRecord:
    receipt_id: str           # 回单编号 No：XXXX
    bank: str                 # 银行标识（建行0354/0956/中行/平安5600/8158）
    date: date                # 交易日期
    gross_amount: Decimal     # 交易金额
    fee_amount: Decimal       # 手续费
    net_amount: Decimal       # 交易净计金额（划账金额）
    txn_count: int            # 交易笔数
    project_code: str         # 项目代码（0002/0005/0006）
    project_name: str         # 项目名（金阶/园城/茶马）
    purpose: str              # 用途全文
    page_index: int           # 来源页码
    y_top: float              # 回单上边界Y坐标（供阶段2裁切用）
    y_bottom: float           # 回单下边界Y坐标
    raw_text: str             # 原始文本（调试用）
```

**处理流程**：
1. 用pdfplumber逐页提取文本和word坐标
2. 按"中国建设银行单位客户专用回单 No："关键词分割文本块
3. 过滤：仅保留用途含"收单清算款105731065130066"的回单
4. 正则提取各字段（见4.2）
5. 记录每张回单的Y坐标范围（top/bottom）

**阶段1实际范围**：仅处理建行0354账户的4份PDF（含POS清算回单的主要账户）。config.py中其他银行配置为预留接口，本期不实现，后续迭代时适配版式。

#### 5.1.2 receipt_pos_matcher.py — 回单与POS台账匹配

**职责**：将回单记录与POS聚合台账做匹配，输出匹配报告。

**POS侧数据**（复用现有工具）：
```
generate_pos_ledger.py → aggregate_records()
  → {project, statement_year, statement_month, transaction_date, amount, fee, settle_amount}
  → 按(project, transaction_date)聚合，补算txn_count
```

**匹配算法**：

```python
def match(receipts, pos_aggregated):
    for receipt in receipts:
        # 主键精确匹配
        key = (receipt.project_code, receipt.date, receipt.net_amount)
        candidates = pos_lookup.get(key, [])
        
        if len(candidates) == 1:
            result = MatchResult.EXACT
        elif len(candidates) > 1:
            # 歧义：同日同项目同额多笔 → 用txn_count消歧
            filtered = [c for c in candidates if c.txn_count == receipt.txn_count]
            if len(filtered) == 1:
                result = MatchResult.EXACT_AFTER_DISAMBIG
            else:
                result = MatchResult.AMBIGUOUS
        else:
            # 模糊匹配：日期±2天容差，金额±0.01容差
            fuzzy = find_fuzzy(receipt, pos_aggregated, date_tolerance=2, amount_tolerance=0.01)
            if fuzzy:
                result = MatchResult.FUZZY
            else:
                result = MatchResult.NOT_FOUND
```

**输出**：对账报告xlsx
- Sheet1 "匹配汇总"：匹配率统计、各项目匹配明细
- Sheet2 "匹配明细"：每条回单→POS记录的匹配状态、匹配键值
- Sheet3 "未匹配回单"：未找到POS对应的回单
- Sheet4 "未匹配POS"：未找到回单对应的POS交易

**验收标准**：匹配率≥95%（(EXACT+EXACT_AFTER_DISAMBIG+FUZZY) / 总回单数 ≥ 0.95）

### 5.2 阶段2：物理裁切

#### 5.2.1 bank_receipt_cropper.py — 按笔裁切PDF

**职责**：将银行回单PDF按笔裁切，每张POS清算回单生成独立单页PDF。

**输入**：银行回单PDF路径 + 阶段1的ReceiptRecord列表（含Y坐标）
**输出**：`output/receipts/receipt_{bank}_{date}_{project}_{net_amount}.pdf`

**技术方案**：
```python
from pypdf import PdfReader, PdfWriter, Transformation
from pdfplumber import open as pdfplumber_open

def crop_receipt(pdf_path, page_index, y_top, y_bottom, page_height, output_path):
    reader = PdfReader(pdf_path)
    writer = PdfWriter()
    page = reader.pages[page_index]
    
    # 计算裁切区域（pdfplumber的Y轴从上向下，pypdf的Y轴从下向上）
    crop_top = page_height - y_bottom
    crop_bottom = page_height - y_top
    
    # 创建新页面，只保留裁切区域
    new_page = writer.blank_page(width=page.width, height=y_bottom-y_top)
    # 使用 Transformation 平移内容
    ...
    writer.add_page(new_page)
    writer.write(output_path)
```

**需处理的边界情况**：
1. **混合页面**：前1-2页是A4竖版缴税凭证（页高595），第3页起是A3横版银行回单（页高842） → 按页高+内容类型（是否有"专用回单"关键词）区分
2. **跨页回单**：当前样本未出现（每页恰好3张），但留防御性逻辑：若一张回单内容在页底被截断，标记为`incomplete`，人工复核
3. **非POS回单**：用途不含"收单清算款"的回单不裁切，跳过
4. **文件名冲突**：同日同项目同额多笔 → 加序号后缀

**验收标准**：每张裁切PDF只含1张完整POS清算回单，视觉清晰无截断。

### 5.3 阶段3：关联合并

#### 5.3.1 merge_pdf_builder.py — 合并PDF编排

**职责**：按项目分组，将POS对账单PDF与裁切回单PDF合并为最终PDF。

**输入**：
- POS对账单PDF（复用`batch_print_pos_pdf.py`输出）
- 阶段2裁切的单笔回单PDF
- 阶段1的匹配结果（关联映射）

**编排逻辑**：
```python
for project in ["茶马", "园城", "金阶"]:
    writer = PdfWriter()
    pos_records = sorted(pos_by_project[project], key=lambda r: r.date)
    
    for pos_record in pos_records:
        # 1. 添加POS对账单页
        pos_pdf_page = get_pos_statement_page(pos_record)
        writer.add_page(pos_pdf_page)
        
        # 2. 添加匹配的银行回单页
        receipt = matched_receipts.get(pos_record.id)
        if receipt:
            receipt_pdf = PdfReader(receipt.cropped_pdf_path)
            writer.add_page(receipt_pdf.pages[0])
        # else: 标记页（无匹配回单）
    
    writer.write(f"output/{project}_POS对账回单合并_{date_range}.pdf")
```

**输出**：
- `茶马_POS对账回单合并_2026XXXX.pdf`
- `园城_POS对账回单合并_2026XXXX.pdf`
- `金阶_POS对账回单合并_2026XXXX.pdf`

### 5.4 配置

#### config.py

```python
# 项目映射
PROJECT_BY_POS_CODE = {
    "0002": "金阶",
    "0005": "园城",
    "0006": "茶马",
}
MERCHANT_ID = "105731065130066"

# 银行账户配置
BANK_ACCOUNTS = {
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
    # 其他银行待适配
}

# 路径
ROOT_DIR = Path(__file__).parent.parent  # 2026年/
POS_LEDGER_SCRIPT = ROOT_DIR / "06" / "generate_pos_ledger.py"
POS_PDF_SCRIPT = ROOT_DIR / "06" / "batch_print_pos_pdf.py"
OUTPUT_DIR = Path(__file__).parent / "output"
```

## 6. 项目结构

```
0x09收款认领/
  POS刷卡清单/01_刷卡对账单_按年份/2026年/
    06/                          # 现有脚本（不改动）
      generate_pos_ledger.py
      batch_print_pos_pdf.py
      analyze_pos_reconciliation.py
    回单对账合并/                  # 新增
      docs/
        2026-07-16-receipt-merge-design.md  # 本文档
      config.py                  # 项目映射、路径配置
      bank_receipt_parser.py     # 阶段1: 回单文本提取+字段解析
      receipt_pos_matcher.py    # 阶段1: 回单↔POS匹配+报告
      bank_receipt_cropper.py    # 阶段2: PDF物理裁切
      merge_pdf_builder.py      # 阶段3: 合并PDF编排
      run_phase1.py              # 阶段1入口脚本
      run_phase2.py              # 阶段2入口脚本
      run_phase3.py              # 阶段3入口脚本
      output/                    # 产出目录
        receipts/                # 阶段2裁切的单笔回单PDF
        reports/                 # 阶段1对账报告
        merged/                  # 阶段3最终合并PDF
```

## 7. 依赖

```
pdfplumber    # PDF文本提取+坐标定位（已在.venv中）
pypdf         # PDF裁切+合并（需确认是否已安装）
openpyxl      # Excel读写（已安装）
```

## 8. 风险与缓解

| 风险 | 影响 | 缓解措施 |
|---|---|---|
| 多笔同日同项目同额导致歧义 | 匹配率下降 | 用txn_count消歧；仍歧义时标记人工复核 |
| 清算到账日期与POS交易日期有偏差 | 模糊匹配范围扩大 | 日期±2天容差，记录偏差天数 |
| 中行/平安银行回单版式不同 | 阶段1仅建行0354可用 | 设计预留银行适配接口，阶段1先验证建行 |
| 跨页回单导致裁切不完整 | 部分回单丢失 | 防御性逻辑检测不完整回单，标记跳过 |
| PDF裁切后视觉模糊 | 回单可读性差 | 裁切时保持原始分辨率，不缩放 |

## 9. 验收标准汇总

| 阶段 | 验收项 | 标准 |
|---|---|---|
| 阶段1 | 匹配率 | ≥95% |
| 阶段1 | 字段提取准确率 | 100%（正则提取，验证无遗漏） |
| 阶段2 | 裁切完整性 | 每张PDF只含1张完整回单 |
| 阶段2 | 裁切准确率 | ≥98%（允许少量边界case人工复核） |
| 阶段3 | 合并PDF可读性 | 每笔POS对账单后紧跟对应回单 |
| 阶段3 | 产出完整性 | 3个PDF分别覆盖茶马/园城/金阶 |

## 10. 不在本期范围

- 中行、平安银行回单的版式适配（预留接口，后续迭代）
- 普通转账回单（非POS）的关联（本期明确跳过）
- 自动认领台账更新（已有analyze_pos_reconciliation.py处理，不重复）
- 2022-2024年历史数据回溯处理（先做2026年验证）
