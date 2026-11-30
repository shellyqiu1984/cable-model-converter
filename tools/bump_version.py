# -*- coding: utf-8 -*-
"""每次改完代码后自动 +1 版本号（0.2 → 0.3 …），并同步 exe 与说明。

用法：python bump_version.py            # 版本 +0.1
      python bump_version.py 1.0        # 指定版本
"""
import io
import os
import re
import subprocess
import sys

TOOL = r"D:\Documents\Documents\Documents\deepseek-harness\default-workspace\电缆型号转换工具"
PYW = os.path.join(TOOL, "电缆型号转换助手.pyw")
DOC = os.path.join(TOOL, "使用说明.md")


def bump(cur: str) -> str:
    parts = cur.split(".")
    try:
        major, minor = int(parts[0]), int(parts[1]) if len(parts) > 1 else 0
    except ValueError:
        major, minor = 0, 1
    return f"{major}.{minor + 1}"


def main() -> int:
    s = io.open(PYW, encoding="utf-8").read()
    m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', s)
    cur = m.group(1) if m else "0.1"
    new = sys.argv[1] if len(sys.argv) > 1 else bump(cur)

    s = re.sub(r'APP_VERSION\s*=\s*"[^"]+"', f'APP_VERSION = "{new}"', s, count=1)
    io.open(PYW, "w", encoding="utf-8", newline="").write(s)

    if os.path.exists(DOC):
        d = io.open(DOC, encoding="utf-8").read()
        d = re.sub(r"版本 v[0-9.]+", f"版本 v{new}", d)
        io.open(DOC, "w", encoding="utf-8", newline="").write(d)

    print(f"版本号：{cur} → {new}，重新编译 exe…")
    r = subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), "build_exe.py")],
                       capture_output=True, text=True, encoding='utf-8', errors='ignore')
    print((r.stdout or "").strip() or (r.stderr or "").strip())
    return 0


if __name__ == "__main__":
    sys.exit(main())
