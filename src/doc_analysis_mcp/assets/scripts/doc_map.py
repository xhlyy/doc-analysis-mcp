#!/usr/bin/env python3
"""doc_map.py - 给文档建结构地图，供分析前定位用。

用法:
    python doc_map.py <file> [--json] [--max-headings 80]

支持 .docx / .pptx / .xlsx / .md / .txt。.pdf 请先用 office 技能的 office_render 转图。
输出: 标题层级表(层级/标题/段号范围/字数/识别依据) + 可疑项。
"""
import argparse
import json
import os
import re
import sys
from collections import Counter

NUM_PATTERNS = [
    (1, re.compile(r"^第[一二三四五六七八九十百]+[章节篇部]")),
    (1, re.compile(r"^[一二三四五六七八九十]+、")),
    (2, re.compile(r"^[（(][一二三四五六七八九十]+[）)]")),
    (2, re.compile(r"^\d+[、.．]\s*")),
    (3, re.compile(r"^\d+\.\d+")),
]


def emit(s=""):
    print(s)


def detect_numbering_level(text):
    for level, pat in NUM_PATTERNS:
        if pat.match(text):
            return level
    return None


def outline_level(p):
    try:
        pPr = p._p.pPr
        if pPr is None:
            return None
        el = pPr.find(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl"
        )
        if el is None:
            return None
        return int(el.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val")) + 1
    except Exception:
        return None


def run_size(p):
    sizes = [r.font.size.pt for r in p.runs if r.text.strip() and r.font.size]
    if sizes:
        return max(sizes)
    try:
        if p.style is not None and p.style.font is not None and p.style.font.size:
            return p.style.font.size.pt
    except Exception:
        pass
    return None


def docx_map(path):
    import docx

    doc = docx.Document(path)
    paras = list(doc.paragraphs)
    texts = [p.text.strip() for p in paras]

    weighted = Counter()
    for p, t in zip(paras, texts):
        if len(t) < 40:
            continue
        sz = run_size(p)
        if sz:
            weighted[round(sz, 1)] += len(t)
    body_size = weighted.most_common(1)[0][0] if weighted else None

    headings = []  # [idx, level|None, basis, title, size]
    for i, (p, t) in enumerate(zip(paras, texts)):
        if not t or len(t) > 80:
            continue
        style = (p.style.name if p.style is not None else "") or ""
        sz = run_size(p)
        level, basis = None, None
        if style.startswith("Heading") or style in ("Title", "Subtitle"):
            m = re.search(r"(\d+)$", style)
            level = int(m.group(1)) if m else 1
            basis = "样式:" + style
        elif outline_level(p):
            level = outline_level(p)
            basis = "大纲级别"
        elif len(t) <= 50 and detect_numbering_level(t):
            level = detect_numbering_level(t)
            basis = "编号"
        elif body_size and sz and sz >= body_size + 1.0 and len(t) <= 40:
            delta = sz - body_size
            basis = "字号:%.0fpt%s" % (sz, "" if delta >= 2 else "?")
        elif len(t) <= 30 and any(r.text.strip() for r in p.runs) and all(
            r.bold for r in p.runs if r.text.strip()
        ):
            basis = "加粗"
        if basis:
            title = re.sub(r"\s*\n\s*", " ", t).strip()
            headings.append([i, level, basis, title, sz])

    # 字号/加粗型标题：按字号从大到小编层次，同字号同层
    font_sizes = [h[4] for h in headings if h[2].startswith("字号") and h[4]]
    distinct = sorted(set(font_sizes), reverse=True)
    for h in headings:
        if h[1] is None:
            if h[2].startswith("字号") and h[4] in distinct:
                h[1] = distinct.index(h[4]) + 1
            else:
                h[1] = 3

    # 与显式一级标题同字号的无编号标题（如“结语”“参考文献”）归为一级
    explicit_sizes = {
        round(h[4], 1)
        for h in headings
        if h[1] == 1 and h[4] and (h[2] == "编号" or h[2] == "大纲级别" or h[2].startswith("样式"))
    }
    if explicit_sizes:
        for h in headings:
            if h[2].startswith("字号") and h[4] and round(h[4], 1) in explicit_sizes:
                h[1] = 1

    # 层级归一到 1 起：只用 Heading 2/3 的文档，第一章也应是一级
    if headings:
        min_level = min(h[1] for h in headings)
        if min_level > 1:
            for h in headings:
                h[1] -= min_level - 1

    sections = []
    for n, h in enumerate(headings):
        start = h[0]
        end = headings[n + 1][0] - 1 if n + 1 < len(headings) else len(paras) - 1
        body = sum(len(texts[k]) for k in range(start + 1, end + 1))
        sections.append(
            {"para": start, "end": end, "level": h[1], "title": h[3], "basis": h[2], "chars": body}
        )

    total_chars = sum(len(t) for t in texts)
    warnings = []
    if not headings:
        warnings.append(
            "未检测到任何标题结构：正文是单一层级。先按主题切 3-6 块并在产出中说明切法，或直接用 doc_extract 逐段读。"
        )
    elif all(not h[2].startswith(("样式", "大纲")) for h in headings):
        warnings.append("标题全部不依赖 Word 样式（靠字号/编号/加粗识别）：引用时用段号，不要写“第 X 节”这类原文没有的编号。")
    head = " ".join(texts[:6])
    if re.search(r"[＿_]{2,}", head):
        warnings.append("封面/首页含未填写下划线（姓名、学号等）：这是模板未完成，不是文档内容。")
    toc = next((s for s in sections if s["title"].strip() in ("目录", "目 录", "Contents", "CONTENTS")), None)
    if toc:
        warnings.append(
            "目录占段 %d–%d（Word 域生成，段落里没有文字）：跳过它，正文从段 %d 开始。"
            % (toc["para"], toc["end"], toc["end"] + 1)
        )
    low = [s for s in sections if s["basis"].endswith("?")]
    if low:
        warnings.append(
            "低置信标题 %d 个（字号只比正文大 1–1.5pt，可能是强调而非标题）：段 %s。判层级前先看内容。"
            % (len(low), ", ".join(str(s["para"]) for s in low[:8]))
        )
    long_paras = [i for i, t in enumerate(texts) if len(t) > 600]
    if long_paras:
        warnings.append("存在超长段落(>600字) 段号: %s：观点可能混在一段里，摘引时按句切。" % ", ".join(map(str, long_paras[:8])))
    shapes = len(getattr(doc, "inline_shapes", []))
    if shapes:
        warnings.append("内嵌图片 %d 张：图注与正文可能分离，引用图时用“第 N 段附近插图”。" % shapes)

    return {
        "kind": "docx",
        "file": path,
        "paragraphs": len(paras),
        "chars": total_chars,
        "body_size": body_size,
        "tables": len(doc.tables),
        "images": shapes,
        "sections": sections,
        "warnings": warnings,
    }


def pptx_map(path):
    from pptx import Presentation

    prs = Presentation(path)
    sections = []
    for i, slide in enumerate(prs.slides, 1):
        title = ""
        texts = []
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            t = shape.text_frame.text.strip()
            if not t:
                continue
            if shape == getattr(slide.shapes, "title", None) or (
                shape.is_placeholder and shape.placeholder_format.type is not None and "TITLE" in str(shape.placeholder_format.type)
            ):
                title = t.splitlines()[0]
            texts.append(t)
        if not title and texts:
            title = texts[0].splitlines()[0]
        sections.append(
            {
                "para": i,
                "end": i,
                "level": 1,
                "title": title or "(无标题)",
                "basis": "slide",
                "chars": sum(len(t) for t in texts),
            }
        )
    return {
        "kind": "pptx",
        "file": path,
        "paragraphs": len(prs.slides),
        "chars": sum(s["chars"] for s in sections),
        "body_size": None,
        "tables": 0,
        "images": 0,
        "sections": sections,
        "warnings": ["PPT 按页分节；备注页(notes)不在正文里，需要时单独取。"],
    }


def xlsx_map(path):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=False)
    sections = []
    for name in wb.sheetnames:
        ws = wb[name]
        rows = list(ws.iter_rows(values_only=True))
        header = next((r for r in rows if any(v is not None for v in r)), ())
        sections.append(
            {
                "para": len(sections) + 1,
                "end": len(sections) + 1,
                "level": 1,
                "title": "工作表: %s" % name,
                "basis": "sheet",
                "chars": "%d 行 x %d 列" % (ws.max_row, ws.max_column),
                "header": [str(v) for v in header if v is not None][:12],
            }
        )
    return {
        "kind": "xlsx",
        "file": path,
        "paragraphs": len(wb.sheetnames),
        "chars": 0,
        "body_size": None,
        "tables": len(wb.sheetnames),
        "images": 0,
        "sections": sections,
        "warnings": ["公式取到的是公式串；要计算结果，用 office_recalculate 或 openpyxl 的 data_only=True 读缓存值。"],
    }


def text_map(path):
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        raw = f.read()
    blocks = [b.strip() for b in re.split(r"\n\s*\n", raw) if b.strip()]
    headings = []
    for i, b in enumerate(blocks):
        first = b.splitlines()[0]
        if first.startswith("#") or (len(first) <= 50 and detect_numbering_level(first)):
            headings.append((i, 1, "markdown" if first.startswith("#") else "编号", first))
    sections = []
    for n, (i, lvl, basis, title) in enumerate(headings):
        end = headings[n + 1][0] - 1 if n + 1 < len(headings) else len(blocks) - 1
        sections.append(
            {
                "para": i,
                "end": end,
                "level": lvl,
                "title": re.sub(r"^#+\s*", "", title),
                "basis": basis,
                "chars": sum(len(blocks[k]) for k in range(i + 1, end + 1)),
            }
        )
    return {
        "kind": "text",
        "file": path,
        "paragraphs": len(blocks),
        "chars": sum(len(b) for b in blocks),
        "body_size": None,
        "tables": 0,
        "images": 0,
        "sections": sections,
        "warnings": [] if headings else ["未检测到 Markdown 标题或中文编号：按块号引用，块号=空行分隔的块序号。"],
    }


def render_md(m, max_headings=80):
    lines = []
    lines.append("# 文档地图：%s" % os.path.basename(m["file"]))
    lines.append("")
    lines.append(
        "格式 %s ｜ 段落/块 %s ｜ 字数 %s ｜ 表格 %s ｜ 图片 %s ｜ 正文字号 %s"
        % (m["kind"], m["paragraphs"], m["chars"], m["tables"], m["images"], m.get("body_size") or "-")
    )
    lines.append("")
    lines.append("## 结构")
    lines.append("")
    if m["sections"]:
        lines.append("| 段号 | 层级 | 标题 | 覆盖段 | 正文字数 | 识别依据 |")
        lines.append("|---|---|---|---|---|---|")
        shown = m["sections"][:max_headings]
        for s in shown:
            title = s["title"].replace("|", "\\|")
            lines.append(
                "| %s | L%s | %s | %s–%s | %s | %s |"
                % (s["para"], s["level"], title, s["para"], s["end"], s["chars"], s["basis"])
            )
        hidden = len(m["sections"]) - len(shown)
        if hidden > 0:
            lines.append("")
            lines.append(
                "… 还有 %d 个标题未显示：调大 --max-headings，或用 --json 取全量。" % hidden
            )
    else:
        lines.append("(无标题结构)")
    if m["warnings"]:
        lines.append("")
        lines.append("## 可疑项")
        lines.append("")
        for w in m["warnings"]:
            lines.append("- " + w)
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--max-headings", type=int, default=80, help="结构表最多显示多少个标题（默认 80）")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    path = args.file
    if not os.path.exists(path):
        emit("找不到文件: " + path)
        return 2
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        m = docx_map(path)
    elif ext == ".pptx":
        m = pptx_map(path)
    elif ext == ".xlsx":
        m = xlsx_map(path)
    elif ext in (".md", ".txt", ".markdown"):
        m = text_map(path)
    elif ext == ".pdf":
        emit("PDF: 没有文本层读取能力。先加载 office 技能，用 office_render 把目标页转成图片再识读；引用时注明页码口径。")
        return 3
    else:
        emit("不支持的格式: %s（支持 docx/pptx/xlsx/md/txt）" % ext)
        return 3
    print(json.dumps(m, ensure_ascii=False, indent=2) if args.json else render_md(m, args.max_headings))
    return 0


if __name__ == "__main__":
    sys.exit(main())
