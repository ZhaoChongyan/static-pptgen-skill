#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pptx 报告生成器：把「源文稿」（语法 v0.1）渲染成 16:9 PPT。

用法：
    python3 pptgen.py 文稿.txt                  # 生成同名 .pptx
    python3 pptgen.py 文稿.txt -o 输出.pptx
    python3 pptgen.py 文稿.txt --check-only     # 只校验，不出文件
    python3 pptgen.py 文稿.txt --font 思源黑体
"""

import argparse
import math
import re
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

# Windows 控制台默认 GBK，中文 print 会炸，这里统一成 utf-8
try:
    if sys.stdout and sys.stdout.encoding and sys.stdout.encoding.lower() not in ("utf-8", "utf8"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

IN = 914400                      # 1 英寸 = 914400 EMU
W = int(13.3333 * IN)            # 16:9
H = int(7.5 * IN)

TYPES = ("封面", "封底", "目录", "章节", "正文")
LABEL_RE = re.compile(r"^(类型|标题|副标题|文本|条目|表格|表注|图片|备注)[:：]\s*(.*)$")
TABLE_MAX_COLS = 8               # 列上限
TABLE_MAX_ROWS = 10              # 行上限（含表头）
PAGE_RE = re.compile(r"^(?:#{1,6}\s*)?第\s*(\d+)\s*页\s*[:：]?\s*$")
HEAD_RE = re.compile(r"^(模板|配色|输出|背景|前景|主题色1|主题色2|主题色3)[:：]\s*(.*)$")

PRESETS = {
    "深蓝": dict(bg="FFFFFF", fg="1A2233", a1="2D5BE3", a2="5B8DEF", a3="A8C4F2"),
    "墨绿": dict(bg="F7F8F4", fg="1C2A22", a1="2E6B4F", a2="4F9176", a3="A9CBB8"),
    "暖橙": dict(bg="FFFDF8", fg="2B2118", a1="D2691E", a2="E89B4A", a3="F5D2AE"),
}
COLOR_KEYS = {"背景": "bg", "前景": "fg", "主题色1": "a1", "主题色2": "a2", "主题色3": "a3"}


# ---------------------------------------------------------------- 解析

def decode_text(data):
    """兼容 UTF-8（含 BOM）和 GBK/GB18030，Windows 记事本存出来的文稿不再是乱码。"""
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode("utf-8", errors="replace")


SEP_CELL_RE = re.compile(r"^:?-{3,}:?$")


def md_row(line):
    """拆一行 Markdown 表格，认 \\| 转义和全角竖线，行尾竖线可省。"""
    s = line.strip().replace("｜", "|")
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.replace("\\|", "|").strip() for c in cells]


def is_sep_row(cells):
    """`|---|---:|:---:` 这种分隔行，不是数据。"""
    return bool(cells) and all(SEP_CELL_RE.match(c) for c in cells)


def sep_align(cells):
    """从分隔行读出对齐：`:--` 左、`--:` 右、`:--:` 居中。"""
    out = []
    for c in cells:
        left, right = c.startswith(":"), c.endswith(":")
        out.append("center" if (left and right) else "right" if right else "left")
    return out


def parse(text):
    header, pages, cur = {}, [], None
    for raw in text.splitlines():
        line = raw.rstrip()
        m = PAGE_RE.match(line)
        if m:
            cur = dict(no=int(m.group(1)), type="正文", title=[], subtitle=[],
                       texts=[], items=[], images=[], table=[], tcap=[], align=[],
                       notes=[], lineno=0)
            pages.append(cur)
            continue
        if cur is None:
            hm = HEAD_RE.match(line)
            if hm:
                header[hm.group(1)] = hm.group(2).strip()
            continue
        lm = LABEL_RE.match(line)
        if lm:
            label, val = lm.group(1), lm.group(2).strip()
            if label == "类型":
                cur["type"] = val or "正文"
            elif label == "标题":
                cur["title"].append(val)
            elif label == "副标题":
                cur["subtitle"].append(val)
            elif label == "文本":
                cur["texts"].append([val])
            elif label == "条目":
                cur["items"].append(val)
            elif label == "备注":
                cur["notes"].append(val)
            elif label == "表格":
                # 一行 = 表格的一行；竖线分格，全角竖线也认
                cells = [c.strip() for c in val.replace("｜", "|").split("|")]
                cur["table"].append(cells)
            elif label == "表注":
                cur["tcap"].append(val)
            elif label == "图片":
                path, cap = val, ""
                for sep in ("——", "|"):
                    if sep in path:
                        path, cap = path.split(sep, 1)
                        path, cap = path.strip(), cap.strip()
                        break
                cur["images"].append(dict(path=path, caption=cap))
        elif line.lstrip().startswith(("|", "｜")):
            # Markdown 表格：| 列 | 列 |，第二行 |---|---| 只管对齐
            cells = md_row(line)
            if is_sep_row(cells):
                cur["align"] = sep_align(cells)
            else:
                cur["table"].append(cells)
        else:
            if cur["texts"]:
                cur["texts"][-1].append(line)
    # 块尾的空白行（比如表格前后留的空行）不是段落，去掉，免得白占版面
    for p in pages:
        for b in p["texts"]:
            while len(b) > 1 and not b[-1].strip():
                b.pop()
    return header, pages


# ---------------------------------------------------------------- 校验

def resolve_palette(header):
    name = header.get("配色", "").strip()
    if not name:
        return dict(PRESETS["深蓝"]), None
    if name in PRESETS:
        pal = dict(PRESETS[name])
    elif name == "自定义":
        pal = dict(PRESETS["深蓝"])
    else:
        return None, f"配色「{name}」不存在，可选：{ '/'.join(PRESETS) }/自定义"
    for k, field in COLOR_KEYS.items():
        v = header.get(k, "").strip().lstrip("#")
        if v:
            if not re.fullmatch(r"[0-9A-Fa-f]{6}", v):
                return None, f"{k}「{header[k]}」不是 6 位十六进制"
            pal[field] = v.upper()
    return pal, None


def fill_toc(pages):
    """目录页没写条目时，从章节页标题自动生成。"""
    secs = [p["title"][0] for p in pages if p["type"] == "章节" and p["title"]]
    for p in pages:
        if p["type"] == "目录" and not p["items"]:
            p["items"] = list(secs)


def validate(pages, base, header):
    errors, warnings = [], []
    sec_no = 0
    for i, p in enumerate(pages, 1):
        tag = f"第{i}页"
        if p["type"] not in TYPES:
            errors.append(f"{tag} 类型「{p['type']}」不合法，只能是 {'/'.join(TYPES)}")
        if p["type"] == "章节":
            sec_no += 1
            if not p["title"]:
                errors.append(f"{tag} 章节页必须有标题")
        if p["type"] == "封面" and not p["title"]:
            errors.append(f"{tag} 封面必须有大标题")
        if p["type"] == "正文" and len(p["images"]) > 6:
            errors.append(f"{tag} 图片 {len(p['images'])} 张，正文上限 6 张")
        if p["type"] == "目录" and not p["items"]:
            warnings.append(f"{tag} 目录没有条目，将尝试从章节页自动生成")
        for img in p["images"]:
            if not img["path"]:
                errors.append(f"{tag} 有一行图片没有路径")
                continue
            fp = Path(img["path"])
            if not fp.is_absolute():
                fp = base / fp
            if not fp.exists():
                errors.append(f"{tag} 图片不存在：{img['path']}")
        if p["table"]:
            if p["type"] != "正文":
                errors.append(f"{tag} 表格只能用在正文页，{p['type']}页放不下")
            if p["images"]:
                errors.append(f"{tag} 表格和图片挤在同一页放不下，请拆成两页")
            nrow = len(p["table"])
            head = len(p["table"][0])          # 表头定列数
            if head < 2:
                errors.append(f"{tag} 表格至少要 2 列，现在 {head} 列")
            if head > TABLE_MAX_COLS:
                errors.append(f"{tag} 表格 {head} 列，上限 {TABLE_MAX_COLS} 列")
            if p["align"] and len(p["align"]) != head:
                errors.append(f"{tag} 表格分隔行 {len(p['align'])} 列，"
                              f"和表头的 {head} 列不一致")
            if nrow > TABLE_MAX_ROWS:
                errors.append(f"{tag} 表格 {nrow} 行，上限 {TABLE_MAX_ROWS} 行")
            if nrow == 1:
                warnings.append(f"{tag} 表格只有表头，没有数据行")
            for k, row in enumerate(p["table"], 1):
                if len(row) != head:
                    errors.append(f"{tag} 表格第{k}行 {len(row)} 格，"
                                  f"和表头的 {head} 列不一致")
                for cell in row:
                    if len(cell) > 30:
                        warnings.append(f"{tag} 表格第{k}行有 {len(cell)} 字的单元格，会挤")
            if head >= 7 or nrow >= 9:
                warnings.append(f"{tag} 表格 {nrow} 行 {head} 列，接近上限，字号会很小")
        if p["align"] and not p["table"]:
            warnings.append(f"{tag} 只有表格分隔行，没有表格内容")
        if p["tcap"] and not p["table"]:
            warnings.append(f"{tag} 写了表注但没有表格")
        nchar = sum(len("".join(b)) for b in p["texts"])
        if nchar > 400:
            warnings.append(f"{tag} 正文 {nchar} 字，超过 400，字号会自动降，可能很挤")
        for b in p["texts"]:
            if not "".join(b).strip():
                warnings.append(f"{tag} 有一个空的文本块")
    if not pages:
        errors.append("没有解析到任何页面，检查是不是漏了 `## 第1页`")
    tpl = header.get("模板", "")
    if tpl:
        warnings.append(f"模板模式未实现，已忽略「模板：{tpl}」，本次使用内置版式")
    pal, perr = resolve_palette(header)
    if perr:
        errors.append(perr)
    return errors, warnings, pal


# ---------------------------------------------------------------- 渲染

def emu(v):
    return Emu(int(v * IN))


def rgb(h):
    return RGBColor.from_string(h)


def new_slide(prs, pal):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(pal["bg"])
    return s


def rect(slide, x, y, w, h, color, alpha=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(x), emu(y), emu(w), emu(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(color)
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def textbox(slide, x, y, w, h, blocks, size, color, bold=False,
            align=PP_ALIGN.LEFT, spacing=1.25, font="Microsoft YaHei"):
    tb = slide.shapes.add_textbox(emu(x), emu(y), emu(w), emu(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    first = True
    for block in blocks:
        lines = [block] if isinstance(block, str) else block
        for ln in lines:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.alignment = align
            p.line_spacing = spacing
            r = p.add_run()
            r.text = ln
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.name = font
            r.font.color.rgb = rgb(color)
    return tb


def measure(blocks, w, size):
    """按字数估一段文本在给定字号下的高度（英寸）。"""
    cw = size / 72.0
    per_line = max(1, int(w / cw * 0.92))
    lines = 0
    for b in blocks:
        t = "".join(b) if isinstance(b, list) else str(b)
        lines += max(1, math.ceil(len(t) / per_line))
        lines += max(0, (len(b) if isinstance(b, list) else 1) - 1)
    return lines * cw * 1.32


def fit_size(blocks, w, h, top=22, floor=10):
    """粗略按字数估算能放下的最大字号。"""
    for size in range(top, floor - 1, -1):
        if measure(blocks, w, size) <= h:
            return size
    return floor


def grid(area, n):
    x, y, w, h = area
    if n == 1:
        cols, rows = 1, 1
    elif n == 2:
        cols, rows = (1, 2) if h > w else (2, 1)
    elif n == 3:
        cols, rows = (1, 3) if h > w else (3, 1)
    elif n == 4:
        cols, rows = 2, 2
    else:
        cols, rows = (2, 3) if h >= w else (3, 2)
    gap = 0.18
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rows - 1)) / rows
    out = []
    for i in range(n):
        r, c = divmod(i, cols)
        out.append((x + c * (cw + gap), y + r * (ch + gap), cw, ch))
    return out


def add_pic(slide, path, box, pal, font):
    x, y, w, h = box
    with Image.open(path) as im:
        iw, ih = im.size
    pad = 0.02
    aw, ah = w - pad * 2, h - pad * 2
    k = min(aw / iw, ah / ih)
    nw, nh = iw * k, ih * k
    lx, ly = x + (w - nw) / 2, y + (h - nh) / 2
    pic = slide.shapes.add_picture(str(path), emu(lx), emu(ly), emu(nw), emu(nh))
    pic.line.color.rgb = rgb(pal["a3"])
    pic.line.width = Pt(0.75)


def table_size(rows, w, h):
    """按单元格字数估列宽、行高和最大可用字号，返回 (字号, 列宽列表, 行高列表)。"""
    ncol = len(rows[0])
    size = 14.0
    while True:
        cw = size / 72.0                     # 一个汉字大约一个字号宽
        col_chars = [max(1, max(len(r[c]) for r in rows)) for c in range(ncol)]
        total = sum(col_chars)
        widths = [max(0.55, w * c / total) for c in col_chars]
        k = w / sum(widths)
        widths = [v * k for v in widths]
        heights = []
        for r in rows:
            lines = 1
            for c in range(ncol):
                per = max(1, int(widths[c] / cw * 0.90))
                lines = max(lines, math.ceil(max(1, len(r[c])) / per))
            heights.append(lines * cw * 1.45 + 0.12)
        if sum(heights) <= h or size <= 8:
            break
        size -= 0.5
    total = sum(heights)
    if total > h:                            # 实在放不下就等比压，交给用户自己发现
        k = h / total
        heights = [v * k for v in heights]
    return max(8.0, size), widths, heights


def render_table(slide, page, box, pal, font):
    """第一行当表头；表注写在表格下方。"""
    raw = page["table"]
    nrow, ncol = len(raw), max(len(r) for r in raw)
    rows = [r + [""] * (ncol - len(r)) for r in raw]
    x, y, w, h = box
    if page["tcap"]:
        h -= 0.32
    size, widths, heights = table_size(rows, w, h)
    amap = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    aligns = page["align"]
    if not aligns or len(aligns) != ncol:      # 没写分隔行就用默认：首列左、其余居中
        aligns = ["left"] + ["center"] * (ncol - 1)
    aligns = [amap[a] for a in aligns]
    gf = slide.shapes.add_table(nrow, ncol, emu(x), emu(y), emu(w), emu(sum(heights)))
    tbl = gf.table
    for i, cw in enumerate(widths):
        tbl.columns[i].width = emu(cw)
    for i, rh in enumerate(heights):
        tbl.rows[i].height = emu(rh)
    for i in range(nrow):
        for j in range(ncol):
            cell = tbl.cell(i, j)
            cell.margin_left = cell.margin_right = emu(0.07)
            cell.margin_top = cell.margin_bottom = emu(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if i == 0:
                cell.fill.fore_color.rgb = rgb(pal["a1"])
            else:
                cell.fill.fore_color.rgb = rgb(pal["bg"] if i % 2 else pal["a3"])
            p = cell.text_frame.paragraphs[0]
            p.alignment = aligns[j]
            r = p.add_run()
            r.text = rows[i][j]
            r.font.size = Pt(size)
            r.font.bold = (i == 0)
            r.font.name = font
            r.font.color.rgb = rgb("FFFFFF" if i == 0 else pal["fg"])
    if page["tcap"]:
        textbox(slide, x, y + sum(heights) + 0.05, w, 0.26, page["tcap"][:1], 9,
                pal["fg"], align=PP_ALIGN.CENTER, font=font)


def header_rule(slide, pal):
    rect(slide, 0.8, 1.52, 11.7, 0.025, pal["a2"])


def render_cover(slide, page, pal, font):
    title = page["title"][0] if page["title"] else ""
    rect(slide, 0.9, 2.05, 0.09, 1.55, pal["a1"])
    textbox(slide, 1.25, 2.0, 10.6, 1.3, [title], 40, pal["a1"], bold=True,
            spacing=1.15, font=font)
    y = 3.35
    if page["subtitle"]:
        textbox(slide, 1.25, y, 10.6, 0.8, [page["subtitle"][0]], 22, pal["fg"], font=font)
        y += 0.85
    if page["texts"]:
        textbox(slide, 1.25, y + 0.5, 10.6, 1.4, page["texts"], 15, pal["fg"], font=font)
    rect(slide, 1.25, 6.55, 3.0, 0.03, pal["a3"])


def render_section(slide, page, idx, pal, font):
    num = f"{idx:02d}"
    textbox(slide, 0.9, 1.25, 3.0, 1.7, [num], 92, pal["a2"], bold=True,
            spacing=1.0, font=font)
    textbox(slide, 0.95, 3.15, 11.4, 1.5, page["title"][:1], 38, pal["fg"], bold=True,
            spacing=1.2, font=font)
    rect(slide, 0.95, 3.02, 5.5, 0.035, pal["a1"])
    if page["texts"]:
        textbox(slide, 0.95, 4.75, 11.2, 1.6, page["texts"], 16, pal["fg"], font=font)


def render_toc(slide, page, pal, font):
    items = page["items"] or page["texts"]
    flat = []
    for it in items:
        flat.append(" ".join(it) if isinstance(it, list) else it)
    n = len(flat)
    top = 1.5
    area_h = 5.2
    step = min(0.95, area_h / max(n, 1))
    size = 22 if n <= 5 else 18
    for i, t in enumerate(flat[:7], 1):
        y = top + (i - 1) * step
        textbox(slide, 0.9, y, 0.75, 0.6, [f"{i:02d}"], 20, pal["a1"], bold=True,
                spacing=1.0, font=font)
        textbox(slide, 1.8, y, 10.4, 0.6, [t], size, pal["fg"], spacing=1.15, font=font)
        rect(slide, 0.9, y + step - 0.16, 11.3, 0.012, pal["a3"])


def body_layout(n, has_table=False):
    if has_table:
        return dict(text=(0.8, 1.95, 11.7, 1.9), imgs=None)
    if n == 0:
        return dict(text=(0.8, 1.95, 11.7, 4.9), imgs=None)
    if n <= 2:
        return dict(text=(0.8, 1.95, 5.9, 4.9), imgs=(7.05, 1.95, 5.35, 4.9))
    if n <= 4:
        return dict(text=(0.8, 1.78, 11.7, 1.85), imgs=(0.8, 3.95, 11.7, 2.85))
    return dict(text=(0.8, 1.95, 4.15, 4.9), imgs=(5.25, 1.95, 7.25, 4.9))


def render_body(slide, page, pal, font):
    has_table = bool(page["table"])
    n = len(page["images"])
    lay = body_layout(n, has_table)
    if page["title"]:
        textbox(slide, 0.8, 0.55, 11.7, 0.85, page["title"][:1], 28, pal["a1"],
                bold=True, spacing=1.15, font=font)
    header_rule(slide, pal)
    if has_table:
        tx, ty, tw, th = lay["text"]
        bottom = ty
        if page["texts"]:
            size = fit_size(page["texts"], tw, th, top=20, floor=10)
            textbox(slide, tx, ty, tw, th, page["texts"], size, pal["fg"],
                    spacing=1.35, font=font)
            bottom = ty + min(measure(page["texts"], tw, size), th)
        raw = page["table"]
        ncol = max(len(r) for r in raw)
        rows = [r + [""] * (ncol - len(r)) for r in raw]
        cap_h = 0.32 if page["tcap"] else 0.0
        _, _, heights = table_size(rows, tw, 6.95 - ty - cap_h)
        need = sum(heights) + cap_h
        if page["texts"]:
            start = bottom + 0.40              # 紧跟正文，别飘太远
            top = start + max(0.0, 6.95 - start - need) * 0.35
        else:
            top = ty + max(0.0, 6.95 - ty - need) * 0.50   # 整页只有表格就居中
        render_table(slide, page, (tx, top, tw, 6.95 - top), pal, font)
    elif page["texts"]:
        tx, ty, tw, th = lay["text"]
        size = fit_size(page["texts"], tw, th, top=20, floor=10)
        textbox(slide, tx, ty, tw, th, page["texts"], size, pal["fg"], spacing=1.35, font=font)
    if n and lay["imgs"]:
        for box, img in zip(grid(lay["imgs"], n), page["images"]):
            bx, by, bw, bh = box
            picbox = (bx, by, bw, bh - 0.32) if img["caption"] else box
            add_pic(slide, img["path"], picbox, pal, font)
            if img["caption"]:
                textbox(slide, bx, by + bh - 0.3, bw, 0.28, [img["caption"]], 9,
                        pal["fg"], align=PP_ALIGN.CENTER, font=font)


def render_closing(slide, page, pal, font):
    if page["texts"]:
        textbox(slide, 1.0, 2.8, 11.3, 1.6, page["texts"], 34, pal["a1"], bold=True,
                align=PP_ALIGN.CENTER, spacing=1.3, font=font)
    if page["title"]:
        textbox(slide, 1.0, 2.1, 11.3, 0.8, page["title"][:1], 18, pal["fg"],
                align=PP_ALIGN.CENTER, font=font)


# ---------------------------------------------------------------- 主流程

def build(pages, pal, out, base, font):
    prs = Presentation()
    prs.slide_width = Emu(W)
    prs.slide_height = Emu(H)
    sec_idx = 0
    for page in pages:
        slide = new_slide(prs, pal)
        t = page["type"]
        if t == "封面":
            render_cover(slide, page, pal, font)
        elif t == "章节":
            sec_idx += 1
            render_section(slide, page, sec_idx, pal, font)
        elif t == "目录":
            render_toc(slide, page, pal, font)
        elif t == "封底":
            render_closing(slide, page, pal, font)
        else:
            for img in page["images"]:
                p = Path(img["path"])
                img["path"] = str(p if p.is_absolute() else (base / p))
            render_body(slide, page, pal, font)
        if page["notes"]:
            slide.notes_slide.notes_text_frame.text = "\n".join(page["notes"])
    prs.save(out)
    return len(prs.slides)


def main():
    ap = argparse.ArgumentParser(description="源文稿 → PPT")
    ap.add_argument("source")
    ap.add_argument("-o", "--out")
    ap.add_argument("--check-only", action="store_true")
    ap.add_argument("--font", default="Microsoft YaHei")
    args = ap.parse_args()

    src = Path(args.source)
    if not src.exists():
        sys.exit(f"找不到文稿：{src}")
    header, pages = parse(decode_text(src.read_bytes()))
    base = src.parent
    fill_toc(pages)
    errors, warnings, pal = validate(pages, base, header)

    print(f"解析到 {len(pages)} 页")
    for w in warnings:
        print(f"  警告  {w}")
    for e in errors:
        print(f"  错误  {e}")
    if errors:
        sys.exit(1)
    if args.check_only:
        print("校验通过")
        return

    if args.out:
        out = Path(args.out).expanduser()
    elif header.get("输出"):
        out = Path(header["输出"]).expanduser()
        if not out.is_absolute():
            out = base / out
    else:
        out = base / (src.stem + ".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    n = build(pages, pal, out, base, args.font)
    print(f"已生成 {n} 页：{out}")
    print(f"配色：{header.get('配色') or '深蓝（默认）'}")


if __name__ == "__main__":
    main()
