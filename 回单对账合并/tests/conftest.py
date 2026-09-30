"""pytest公共fixtures。"""
from __future__ import annotations

import sys
from pathlib import Path

# 将项目根目录与tests目录加入sys.path
TESTS_DIR = Path(__file__).parent
PROJECT_ROOT = TESTS_DIR.parent
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(TESTS_DIR))

# 样本数据路径
WORKSPACE_ROOT = PROJECT_ROOT.parent.parent.parent.parent
BANK_PDF_DIR = WORKSPACE_ROOT
POS_05_DIR = PROJECT_ROOT.parent / "05" / "POS"
POS_06_DIR = PROJECT_ROOT.parent / "06"
