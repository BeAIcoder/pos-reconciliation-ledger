# 银行回单裁切与POS对账单合并PDF

## 用途

将银行回单PDF中的POS清算回单按笔裁切，与POS刷卡对账单交易匹配后，按项目（茶马/园城/金阶）分组生成合并PDF。每笔POS对账单页后紧跟匹配的银行回单页。

## 快速开始

```bash
cd 回单对账合并

# 阶段1：验证匹配率（应≥95%）
python run_phase1.py

# 阶段2：裁切回单
python run_phase2.py

# 阶段3：生成合并PDF（含按日POS对账单PDF生成）
python run_phase3.py
```

> **阶段3依赖**：需要本机安装Excel（win32com用于xlsx→PDF转换）。如无Excel，POS页将为占位页。

## 输出

| 产物 | 路径 | 说明 |
|------|------|------|
| 对账报告 | `output/reports/阶段1_对账报告.xlsx` | 匹配结果与未匹配明细 |
| 单笔回单PDF | `output/receipts/receipt_*.pdf` | 裁切的单张POS清算回单 |
| 按日POS PDF | `output/merged/pos_pages/*.pdf` | 每日POS对账单单页PDF |
| 项目合并PDF | `output/merged/{项目}_POS对账回单合并.pdf` | 最终合并PDF |

## 运行测试

```bash
cd 回单对账合并
python -m pytest tests/ -v
```

## 项目结构

| 文件 | 职责 |
|------|------|
| config.py | 配置：项目映射、银行账户默认项、正则、路径（商户号/账户标识由本机配置注入） |
| receipt_discovery.py | 回单 PDF 自动发现：约定目录扫描、文件名日期识别、内容校验兜底 |
| bank_receipt_parser.py | 银行回单PDF→ReceiptRecord（支持多银行，跨PDF按receipt_id去重） |
| pos_data_loader.py | POS zip/xlsx→PosSubtotal（表头驱动+自动去重） |
| receipt_pos_matcher.py | 回单↔POS匹配+对账报告 |
| bank_receipt_cropper.py | PDF按Y坐标物理裁切 |
| pos_pdf_generator.py | xlsx→按日POS PDF（复用win32com） |
| merge_pdf_builder.py | 合并PDF编排（POS页+回单页） |
| run_phase1.py | 阶段1入口：解析+匹配+报告 |
| run_phase2.py | 阶段2入口：批量裁切回单 |
| run_phase3.py | 阶段3入口：POS PDF生成+合并PDF |

## 依赖

- Python 3.11+
- pdfplumber 0.11.9（PDF文本提取+坐标定位）
- pypdf 6.12.1（PDF裁切+合并）
- openpyxl 3.1.5（Excel读写）
- reportlab（占位页生成）
- pywin32 + Excel（POS xlsx→PDF转换，阶段3需要）

## 数据流

```
银行回单PDF → bank_receipt_parser → ReceiptRecord
  (建行A户+B户)                        ↓
                          pos_data_loader → PosSubtotal → receipt_pos_matcher → MatchResult
POS zip/xlsx                              ↑                              ↓
  └→ pos_pdf_generator → 按日POS PDF    │             bank_receipt_cropper
                                        │                  ↓
                                        └→ merge_pdf_builder → 项目合并PDF
                                            (POS页+回单页交替)
```

## 匹配算法

回单与POS交易使用4键组合匹配：

1. **项目代码**（POS编号后4位：0002金阶/0005园城/0006茶马）
2. **交易净额**（回单"交易净计金额" ↔ POS"划账金额"）
3. **交易笔数**（用于同日同额多笔消歧）
4. **交易日期**（清算到账日期比POS交易日期晚1天，±2天容差）

匹配策略：精确匹配 → 笔数消歧 → 模糊匹配（日期±2天）→ 未匹配

## 银行账户配置

| 银行 | 账户 | 用途 | PDF格式 |
|------|------|------|---------|
| 建行A户 | <建行A户账号> | 金阶(0002)+茶马(0006)POS清算 | 建行专用回单 |
| 建行B户 | <建行B户账号> | 园城(0005)POS清算 | 建行专用回单（同格式） |

中行和平安银行账户不含POS清算回单，无需处理。

> **敏感信息外置（2026-12-19）**：真实商户号与银行账户标识（即上表的 A 户 / B 户）不再写进源码。
> `config.py` 只保留脱敏占位与默认属性；真实值由项目根目录 `本机配置.local.py`（不入库，`.gitignore` 已忽略）
> 注入，其次读 `本机配置.py` 同名变量。格式见 `本机配置.py` 头部注释与 `../换电脑迁移指南.md`。
> 未配置时 `MERCHANT_ID` 为空、`BANK_ACCOUNTS` 为空字典，管线入口 `parse_all_banks` 会抛出明确报错。

### 回单文件自动发现（2026-12-19）

账户配置的 `pdf_files` 留空/缺省时，`receipt_discovery.py` 自动扫描约定目录并按文件名规则识别回单 PDF；
显式 `pdf_files` 清单存在时照旧使用清单（显式覆盖自动发现）。**新增月份零配置**：把回单 PDF 放进
`0x09收款认领/回单/`（可再建年份子目录，如 `2026.11/`）或年度数据目录下的月份文件夹（如 `07/`）即可。

- **约定目录**（`config.RECEIPT_AUTO_SEARCH_DIRS`，按序）：
  1. `WORKSPACE_ROOT` 根目录本级（旧平铺布局，不递归）；
  2. `WORKSPACE_ROOT/回单/`（递归，含 `2026.11/` 等子目录）；
  3. `YEAR_DIR`（递归，含 `07/`、`09/` 等月份工作目录）。
- **文件名约定**（`config.RECEIPT_FILE_NAME_PATTERN`）：`云南<账号尾号>建行<期间>回单....pdf`
  （如 `云南<尾号>建行2026.10回单.pdf`、`云南<尾号>建行2026.1-3回单.pdf`、`云南<尾号>建行6.15-6.30回单(1).pdf`）。
  账号尾号取账户配置的 `account_tail`（缺省取账户标签末 4 位数字）。分类合并产物（`01-1_建行...回单`）、
  付款回单（`...付...回单.pdf`）、`银行对账单.pdf` 等不匹配约定命名，不会被纳入。
- **文件名日期识别**（`RECEIPT_FILE_DATE_PATTERN` / `RECEIPT_FILE_MONTH_PATTERN`）：
  `2026.10` → (2026, 10)，`2026.1-3` → (2026, 1)，无年份的 `6.15-6.30` → (None, 6)。
  作用：按目标年份（取 `YEAR_DIR` 目录名，如 `2026年` → 2026）过滤其它年份文件；按期间排序保证处理顺序稳定。
- **内容校验兜底**（`validate_receipt_pdf`）：逐文件抽取文本，正文须含 `receipt_header`
  （及 `pos_purpose_keyword`，默认"收单清算款"），避免误纳非回单 PDF；不通过时打印提示并跳过。
- **去重**：同一回单 PDF 在 `回单/` 与月份目录各存一份时按文件内容 SHA-256 去重（保留先扫到的归档目录版本）；
  跨 PDF 同一回单编号（如 5.1-6.15 与 6.15-6.30 交界的 1 张）由 `bank_receipt_parser._dedupe_receipts` 按
  `receipt_id` 去重。
- `ReceiptRecord.pdf_path` 记为相对 `WORKSPACE_ROOT` 的路径（如 `回单/云南....pdf`），裁切/报告按此定位子目录 PDF。

## 已验证结果

- 建行A户+B户共7份PDF（2026年1-6月）
- 119张POS清算回单，100%匹配率
- 裁切单笔回单PDF + 按日POS对账单PDF
- 生成3个项目合并PDF：茶马、园城、金阶
- POS页为真实对账单内容（非占位页）
- 2026-12-19 自动发现模式复跑（真实数据）：自动发现 15 份回单 PDF（1-6、7、9、10、11 月，
  覆盖 `回单/` 与 `2026年/07`；9/10 月重复副本按内容哈希去重），解析 184 条回单记录、按 receipt_id
  去重后 183 张（5.1-6.15 与 6.15-6.30 交界的 1 张重复；原有 1-6 月清单 119 张去重后为 118 张），
  与 212 条 POS 小计匹配 **100%**（0 未匹配 / 0 歧义）。

## 跨PDF去重

同一回单可能出现在多个PDF中（如月末跨期），按receipt_id去重保留一份，避免重复裁切和合并。
2026-12-19 起在 `bank_receipt_parser._dedupe_receipts` 实际实现（`parse_all_pdfs` / `parse_all_banks` 均调用）；
自动发现阶段另有文件内容哈希去重，避免同一 PDF 在 `回单/` 与月份目录各存一份时重复解析。

---

## 07月测试样例（2026-08-10）

针对 `2026年/07` 目录做了一个测试样例，验证把银行回单合并进已有的POS对账单PDF（按终端002/005/006对应）。

### 新增：07/merge_receipts_into_pos.py

复用本项目的 `bank_receipt_parser`（回单解析）和 `bank_receipt_cropper`（回单裁切），
处理07目录的银行回单PDF，按终端和日期匹配进已有的POS对账单PDF（merge_pos_pdf_v4.py产出）。

**数据（07月）**：
- 云南A户建行2026.7回单.pdf → 14笔茶马(0006)
- 云南B户建行2026.7回单.pdf → 3笔园城(0005)
- 07月无金阶(0002)POS清算

**结果**：
- 茶马0006：14页POS + 13回单 = 27页合并PDF
- 园城0005：4页POS + 3回单 = 7页合并PDF
- 茶马1笔7/28回单未匹配（跨期，POS对账单到7/25）

### 关键修复：回单裁切（bank_receipt_cropper.py）

**发现Bug**：旧版用 `merge_transformed_page` 做整页平移，导致裁切PDF的内容流包含整页所有回单
（只是位置偏移），合并时出现"同一回单被重复插入"和"回单错位"。

**修复**：改用 **cropbox裁剪**（设置mediabox/cropbox为裁切区域），每张裁切PDF只含目标回单。

**验证方式变更**：pdfplumber的 `extract_text()` 会忽略cropbox导致误判，
改用 **pymupdf(fitz)渲染** 获取可见文本验证裁切正确性。

**测试**：`test_bank_receipt_cropper.py` 更新为pymupdf验证，31/31通过。
