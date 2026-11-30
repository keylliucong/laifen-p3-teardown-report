#!/usr/bin/env python3
"""校验一份 deck 里嵌入的每张位图，是否都能在本机来源目录里找到同内容文件。

用法：
    python3 verify_deck_media.py <deck.pptx> <来源目录> [<来源目录2> ...] [--allow 白名单.txt]

判定：
- 对来源目录里所有图片算 sha256；
- 对 deck 里每个 PICTURE 形状取 blob 算 sha256；
- 白名单文件里每行一个 sha256（用于结构示意图这类由脚本生成的图）；
- 命中率必须 100%，否则退出码 1，并列出越界图与所在页。
"""
import argparse
import hashlib
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

IMG_EXT = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp"}


def sha(b):
    return hashlib.sha256(b).hexdigest()


def dir_hashes(dirs):
    h = {}
    for d in dirs:
        for f in Path(d).rglob("*"):
            if f.suffix.lower() in IMG_EXT and f.is_file():
                h.setdefault(sha(f.read_bytes()), []).append(str(f))
    return h


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("sources", nargs="+")
    ap.add_argument("--allow", default=None)
    a = ap.parse_args()

    allow = set()
    if a.allow and Path(a.allow).exists():
        allow = {l.strip() for l in Path(a.allow).read_text().splitlines() if l.strip() and not l.startswith("#")}

    src = dir_hashes(a.sources)
    prs = Presentation(a.deck)
    total = hit = 0
    miss = []
    for pno, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            total += 1
            h = sha(sh.image.blob)
            if h in src or h in allow:
                hit += 1
            else:
                miss.append((pno, h[:12], round(sh.width / 914400, 2), round(sh.height / 914400, 2)))

    print(f"{Path(a.deck).name}: 图片 {total} 张，命中 {hit}，未命中 {len(miss)}")
    for p, h, w, hh in miss[:20]:
        print(f"  未命中 页{p} 哈希{h} 显示{w}×{hh} in")
    rate = 100.0 * hit / total if total else 100.0
    print(f"命中率 {rate:.1f}%")
    return 0 if miss == [] else 1


if __name__ == "__main__":
    sys.exit(main())
