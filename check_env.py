"""换电脑环境自检脚本 —— 新电脑双击「环境自检.bat」运行本脚本。

逐项检查并给出中文提示：
  1. Python 版本是否 ≥3.11
  2. 6 个第三方依赖库是否齐全
  3. 本机配置.py 的数据目录是否存在、月份子目录是否可见
  4. Excel COM 是否可用（阶段3 合并PDF需要）
任一检查失败时打印对应的补救命令。
"""
from __future__ import annotations

import importlib
import subprocess
import sys
from pathlib import Path

# 必要依赖：模块名 → pip 包名
REQUIRED = {
    "openpyxl": "openpyxl",
    "pdfplumber": "pdfplumber",
    "pypdf": "pypdf",
    "reportlab": "reportlab",
    "win32com": "pywin32",
    "fitz": "pymupdf",
}


def check_python_version() -> bool:
    ok = sys.version_info >= (3, 11)
    print(f"[1/4] Python 版本: {sys.version.split()[0]}  "
          f"{'✔ 合格（≥3.11）' if ok else '✘ 过低（需 3.11 及以上）'}")
    if not ok:
        print("     补救: 到 https://www.python.org/downloads/ 安装 3.11+，安装时勾选“Add python.exe to PATH”")
    return ok


def check_dependencies() -> bool:
    missing = []
    for mod, pkg in REQUIRED.items():
        try:
            importlib.import_module(mod)
            print(f"  ✔ {pkg}")
        except ImportError:
            missing.append(pkg)
            print(f"  ✘ {pkg} —— 未安装")
    if missing:
        print(f"     补救: 运行  pip install -r requirements.txt")
        return False
    return True


def check_data_dirs() -> bool:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    try:
        import 本机配置 as local_cfg
    except Exception as e:  # 中文文件名导入失败时兜底
        print(f"[3/4] 本机配置.py 读取失败: {e}")
        return False

    data_root = Path(local_cfg.DATA_ROOT)
    year_dir = Path(local_cfg.YEAR_DIR)
    ok = True
    print(f"[3/4] 数据目录: {data_root}")
    if not data_root.exists():
        print(f"  ✘ 数据根目录不存在: {data_root}")
        print(f"     补救: ① 安装并登录百度网盘，让 {data_root} 完成同步；")
        print(f"            ② 或手动把数据文件夹拷贝到该位置；")
        print(f"            ③ 若新电脑路径不同，改 本机配置.py 里的 DATA_ROOT 一行")
        ok = False
    else:
        print(f"  ✔ 数据根目录存在")
    if not year_dir.exists():
        print(f"  ✘ 年度数据目录不存在: {year_dir}")
        print(f"     补救: 检查 本机配置.py 的 YEAR_SUBDIR 年份是否正确")
        ok = False
    else:
        months = sorted(p.name for p in year_dir.iterdir() if p.is_dir() and p.name.isdigit())
        print(f"  ✔ 年度数据目录存在，当前可见月份子目录: {', '.join(months) if months else '（无）'}")
    return ok


def check_excel_com() -> bool:
    print(f"[4/4] Excel COM（阶段3 合并PDF需要）: ", end="")
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Quit()
        pythoncom.CoUninitialize()
        print("✔ 可用（本机已安装 Excel）")
        return True
    except Exception:
        print("✘ 不可用")
        print("     影响: 回单对账合并 阶段3 无法把 POS 对账单 xlsx 转 PDF（会用占位页替代）")
        print("     补救: 在电脑上安装 Microsoft Excel（WPS 可能不兼容本工具的 COM 接口）")
        return False


def main() -> int:
    print("=" * 56)
    print("  收款认领POS台账 —— 换电脑环境自检")
    print("=" * 56)

    results = []
    results.append(check_python_version())
    print("\n[2/4] 第三方依赖库:")
    results.append(check_dependencies())
    print()
    results.append(check_data_dirs())
    print()
    results.append(check_excel_com())

    print("\n" + "=" * 56)
    if all(results):
        print("  全部通过 ✔  换机后可直接双击各 .bat 使用")
    else:
        print("  存在未通过项 ✘  请按上方提示修复后重跑本自检")
    print("=" * 56)
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
