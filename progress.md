# 进度记录

> 项目: 收款认领POS台账 | 更新: 2026-08-21

## 本次操作（2026-08-21）— 换电脑迁移改造

为支持换电脑/换环境继续使用，做了以下改造：

### 新增文件
- `本机配置.py` — 换机只改这一处（数据根目录 DATA_ROOT + 年度子目录 YEAR_SUBDIR），支持环境变量 POS_DATA_ROOT 覆盖
- `requirements.txt` — 依赖清单（openpyxl/pdfplumber/pypdf/reportlab/pywin32/pymupdf 固定版本）
- `check_env.py` + `环境自检.bat` — 换机后一键体检（Python版本/依赖库/数据目录/Excel COM）
- `换电脑迁移指南.md` — 5 步迁移步骤 + 常见问题 + 资产库其他项目迁移现状
- `回单对账合并/batch_print_pos_pdf.py` — 从网盘 06/ 目录补齐入库（原为外部隐藏依赖）

### 改造点
- `回单对账合并/config.py` — 路径双源解析：优先读上层 本机配置.py；找不到则按目录结构相对推算（网盘部署形态行为不变）
- `merge_receipts_into_pos.py` — 模块导入路径改为本地 `回单对账合并/` 子目录（原硬编码网盘绝对路径）
- `gen_reconcile.py` — 输出路径改为当前目录（原硬编码网盘绝对路径），补 import Path
- `分析POS差异.bat`、`生成POS对账单合并PDF.bat` — 删除旧机器特定 Python 兜底路径（C:\Python314、C:\Users\liuzq\...），保留 py→python 回退
- `回单对账合并/pos_pdf_generator.py` — batch_print_pos_pdf 查找改为：本地归档副本优先 → 回退 年度目录/06/

### 回归验证（2026-08-21）
- pytest：21 passed, 10 skipped（单元测试全过，skip 为依赖真实数据的集成用例）
- 三阶段管线 run_phase1：119 张回单、100% 匹配率，config 双源解析正确指向网盘数据
- analyze_pos_reconciliation.py 用 06 月数据跑通，正确生成差异分析
- generate_pos_ledger.py 用 06 月数据跑通（25 份账单）
- merge_pos_pdf_v4.py 用 06 月数据跑通（生成3项目合并PDF）
- 当前机器补装 pdfplumber 0.11.9 / pypdf 6.12.1 / pymupdf 1.28.2

### 遗留事项
- `merge_receipts_into_pos.py` 依赖本地样例 PDF（云南0354建行2026.7回单.pdf 等），为 07 月测试样例，新机如需复现需自带样例数据
- 回单 PDF 文件名在 `回单对账合并/config.py` 的 BANK_ACCOUNTS 硬编码，新增月份需更新配置
- 网盘工作目录里的代码副本（2026年/06/ 等）与资产库副本并存，日常使用以网盘数据目录为准

## 历史

- 2026-08-15：重新分析与文档体系补全
- 2026-07-24 ~ 07-31：三向对账（analyze_pos_reconciliation）、台账生成、回单对账合并三阶段管线开发
- 2026-08-10：回单合并进 POS 对账单（merge_receipts_into_pos.py）
