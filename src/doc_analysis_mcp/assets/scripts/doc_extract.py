#!/usr/bin/env python3
"""doc_extract.py - 按段号或关键词取原文，用于建证据表。

用法:
    python doc_extract.py <file> --from 12 --to 24
    python doc_extract.py <file> --find "关键词" --context 2
    python doc_extract.py <file> --tables
    python doc_extract.py <file> --search "关键词"      # 只给命中段号

docx 段号与 doc_map.py 的地图一致。支持 docx/md/txt/pptx(按页)。
"""
import argparse
import os
import re
import sys


def load_docx(path):
    import docx

    doc = docx.Document(path)
    blocks = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        sizes = [r.font.size.pt for r in p.runs if r.text.strip() and r.font.size]
        blocks.append({"i": i, "text": t, "size": max(sizes) if sizes else None, "kind": "p"})
    return blocks, doc


def load_pptx(path):
    from pptx import Presentation

    prs = Presentation(path)
    blocks = []
    for i, slide in enumerate(prs.slides, 1):
        parts = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                parts.append(shape.text_frame.text.strip())
        blocks.append({"i": i, "text": "\n".join(parts), "size": None, "kind": "slide"})
    return blocks, None


def load_text(path):
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        raw = f.read()
    blocks = []
    for i, b in enumerate([x.strip() for x in re.split(r"\n\s*\n", raw) if x.strip()]):
        blocks.append({"i": i, "text": b, "size": None, "kind": "block"})
    return blocks, None


def show(blocks, idxs, limit=2400):
    for i in idxs:
        if i < 0 or i >= len(blocks):
            continue
        b = blocks[i]
        t = b["text"]
        if not t:
            print("[%d] (空段)" % b["i"])
            continue
        meta = "%s" % b["kind"] if not b["size"] else "%s %.0fpt" % (b["kind"], b["size"])
        if len(t) > limit:
            t = t[:limit] + " …(截断,共%d字)" % len(b["text"])
        print("[%d] (%s) %s" % (b["i"], meta, t))


def dump_tables(doc):
    if doc is None:
        print("该格式无表格。")
        return
    if not doc.tables:
        print("无表格。")
        return
    for n, table in enumerate(doc.tables, 1):
        print("\n### 表 %d (%d 行 x %d 列)" % (n, len(table.rows), len(table.columns)))
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " / ").replace("|", "\\|") for c in row.cells]
            print("| " + " | ".join(cells) + " |")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--from", dest="start", type=int)
    ap.add_argument("--to", dest="end", type=int)
    ap.add_argument("--find")
    ap.add_argument("--search")
    ap.add_argument("--context", type=int, default=1)
    ap.add_argument("--tables", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    path = args.file
    if not os.path.exists(path):
        print("找不到文件: " + path)
        return 2
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        blocks, doc = load_docx(path)
    elif ext == ".pptx":
        blocks, doc = load_pptx(path)
    elif ext in (".md", ".txt", ".markdown"):
        blocks, doc = load_text(path)
    else:
        print("不支持: %s（支持 docx/pptx/md/txt）" % ext)
        return 3

    if args.tables:
        dump_tables(doc)
        return 0
    if args.search or args.find:
        term = (args.search or args.find).lower()
        hits = [b["i"] for b in blocks if term in b["text"].lower()]
        if not hits:
            print("未命中: %s" % term)
            return 1
        if args.search and not args.find:
            print("命中段号: " + ", ".join(map(str, hits)))
            return 0
        print("命中 %d 处: %s" % (len(hits), ", ".join(map(str, hits))))
        idxs = set()
        for h in hits:
            for k in range(h - args.context, h + args.context + 1):
                idxs.add(k)
        show(blocks, sorted(idxs))
        return 0
    if args.start is None:
        print("需要 --from/--to、--find 或 --tables 之一。共 %d 段(0..%d)。" % (len(blocks), len(blocks) - 1))
        return 1
    end = args.end if args.end is not None else args.start
    print("段 %d..%d / 共 %d 段" % (args.start, end, len(blocks)))
    show(blocks, range(args.start, end + 1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
