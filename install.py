#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPT 报告生成器 —— 安装脚本。Windows 双击 install.bat 会调它。"""

import os
import shutil
import subprocess
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

ROOT = Path(__file__).resolve().parent
DSH_HOME = Path(os.environ.get("DSH_HOME", "") or (Path.home() / ".dsh"))
SKILL_DIR = DSH_HOME / "skills" / "ppt-report"


def step(n, msg):
    print(f"\n[{n}/4] {msg}")


def main():
    print("=" * 52)
    print(" PPT 报告生成器 安装")
    print("=" * 52)
    print(f"目标目录：{SKILL_DIR}")

    step(1, "检查 Python")
    print(f"  {sys.version.split()[0]}  {sys.executable}")
    if sys.version_info < (3, 9):
        print("  需要 Python 3.9 或更高版本。")
        return 1

    step(2, "安装依赖 python-pptx / pillow（需要联网）")
    r = subprocess.call([sys.executable, "-m", "pip", "install", "--quiet",
                         "--disable-pip-version-check", "python-pptx", "pillow"])
    if r != 0:
        print("  装失败。手动执行下面这行，再重新运行本脚本：")
        print(f'  "{sys.executable}" -m pip install python-pptx pillow')
        return 1

    step(3, f"安装 skill 到 {SKILL_DIR}")
    SKILL_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(ROOT / "pptgen" / "SKILL.md", SKILL_DIR / "SKILL.md")
    dst = SKILL_DIR / "pptgen"
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(ROOT / "pptgen", dst, ignore=shutil.ignore_patterns("__pycache__"))
    # 语法和提示词也得跟着走，SKILL.md 第一步要读它们
    for doc in ("源文稿语法.md", "PPT源文稿生成提示词.md"):
        src = ROOT / doc
        if src.exists():
            shutil.copy2(src, SKILL_DIR / doc)
    print("  SKILL.md、pptgen/、语法与提示词已放好")

    step(4, "自检")
    ok = True
    try:
        import PIL
        import pptx
        print(f"  python-pptx {pptx.__version__} / pillow {PIL.__version__}")
    except Exception as e:
        print(f"  依赖导入失败：{e}")
        ok = False
    script = dst / "pptgen.py"
    demo = dst / "test" / "demo.txt"
    if demo.exists():
        r = subprocess.call([sys.executable, str(script), str(demo), "--check-only"],
                            stdout=subprocess.DEVNULL)
        print("  示例文稿校验：" + ("通过" if r == 0 else "失败"))
        ok = ok and r == 0

    if not ok:
        print("\n安装没完全成功，看上面的报错再试一次。")
        return 1

    print("\n安装完成。")
    print("在 DSH 里说「把这篇论文做成 PPT」就会自动用上这套。")
    print("想直接在命令行用：")
    print(f'  python "{script}" 文稿.txt --check-only')
    return 0


if __name__ == "__main__":
    sys.exit(main())
