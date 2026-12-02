# -*- coding: utf-8 -*-
"""环境自检：确认 Python 版本和依赖是否齐全。双击 环境自检.bat 运行。"""
import io
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PKGS = [
    ("openpyxl", "读写 xlsx（微信账单、合并结果）"),
    ("xlrd", "读取老式 .xls（建行导出）"),
    ("fitz", "PyMuPDF，解析 PDF 银行账单"),
    ("tkinter", "图形界面"),
]
OK = "[OK]  "
BAD = "[缺失]"


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print("=" * 60)
    print("  账单合并工具 · 环境自检")
    print("  作者 Elio_317、大肥鱼flash · https://github.com/Elio_317")
    print("=" * 60)
    print(f"  Python  {sys.version.split()[0]}")
    print(f"  解释器  {sys.executable}")
    print(f"  工具目录 {HERE}")
    print("-" * 60)

    bad = 0
    for name, desc in PKGS:
        try:
            mod = __import__(name)
            ver = getattr(mod, "__version__", "")
            if name == "tkinter":
                ver = "Tk " + str(mod.TkVersion)
            print(f"  {OK} {name:<10} {ver:<10} {desc}")
        except Exception as exc:
            bad += 1
            print(f"  {BAD} {name:<10} {'':<10} {desc}  ({exc})")

    print("-" * 60)
    core_ok = True
    for f in ("billmerge.py", "gui.py"):
        exists = os.path.isfile(os.path.join(HERE, f))
        core_ok = core_ok and exists
        print(f"  {OK if exists else BAD} {f}")

    print("-" * 60)
    if bad or not core_ok:
        print("  结果：环境不完整。")
        if bad:
            print("  请在本目录打开命令行执行：")
            print(f'      "{sys.executable}" -m pip install -r requirements.txt')
        print("  若缺少 tkinter，请重新安装 Python 并勾选 tcl/tk 组件。")
        return 1
    print("  结果：一切就绪。双击 启动.bat 即可使用。")
    return 0


if __name__ == "__main__":
    try:
        code = main()
    except Exception:
        import traceback
        traceback.print_exc()
        code = 1
    if os.environ.get("BILLMERGE_NO_PAUSE") != "1":
        try:
            input("\n按回车键退出...")
        except EOFError:
            pass
    sys.exit(code)
