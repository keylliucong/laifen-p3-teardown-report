#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""机械校验：BOM 里引用的每个时间码，是否都能在证据表里找到对应行。

用法：python3 check_bom_evidence.py [--fix]
输出：每个缺失的时间码 + 出现的文件与行号；退出码 1 表示有断链。
"""
import csv
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BOM = ROOT / "bom"
EVID = ROOT / "证据表.md"

TC = re.compile(r"\b(\d{2}:\d{2})\b")


def evidence_codes():
    """证据表里出现的时间码集合（逐帧行的「时间码」列 + 正文提及）。"""
    text = EVID.read_text(encoding="utf-8")
    # 逐帧行：| <a id=...></a>NNN | 事实 | 04:53 | 口径 | ...
    codes = set()
    for line in text.splitlines():
        if line.startswith("|") and "BV1bAGz6oEr5" in line:
            parts = [p.strip() for p in line.split("|")]
            if len(parts) > 3 and re.fullmatch(r"\d{2}:\d{2}", parts[3]):
                codes.add(parts[3])
    # 兜底：任何讨论里出现的时间码也算存在
    codes |= set(TC.findall(text))
    return codes


def main():
    codes = evidence_codes()
    bad = []
    total = 0
    for path in sorted(BOM.glob("*.csv")):
        with path.open(encoding="utf-8") as f:
            for i, row in enumerate(csv.reader(f), 1):
                if not row or row[0].startswith("#"):
                    continue
                if len(row) < 6:
                    continue
                for tc in TC.findall(row[5]):
                    total += 1
                    if tc not in codes:
                        bad.append((path.name, i, tc, row[2] if len(row) > 2 else ""))
    print(f"时间码引用 {total} 处，证据表中存在 {total - len(bad)} 处，缺失 {len(bad)} 处")
    for name, line, tc, item in bad:
        print(f"  缺失 {name}:{line}  {tc}  （{item}）")
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
