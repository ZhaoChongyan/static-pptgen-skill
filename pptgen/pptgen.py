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
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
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
TEMPLATE_DIR = Path(__file__).resolve().parent / "templates"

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
    # 深底模板（红头、中国风这类）用的浅字配色
    "红金": dict(bg="8C1010", fg="F5E6C8", a1="FFD966", a2="F2B233", a3="6B0F0F"),
    "暗夜": dict(bg="141A24", fg="E8EEF6", a1="D6B36A", a2="A8C4F2", a3="26303F"),
    # 浅底模板用的彩色配色
    "中国红": dict(bg="FFF9F0", fg="2B1B17", a1="C00000", a2="D94A00", a3="F6DCC4"),
    "青绿": dict(bg="FFFFFF", fg="1B3A42", a1="1F8F8A", a2="46B5AE", a3="D7EEF0"),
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
        pal = dict(PRESETS["深蓝"])
    elif name in PRESETS:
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


# ---------------------------------------------------------------- 模板

def resolve_template(name, base):
    """`模板：模板示例` 找内置模板，`模板：xxx.pptx` 当路径（相对文稿目录）。"""
    p = Path(name)
    if p.suffix.lower() == ".pptx":
        fp = p if p.is_absolute() else (base / p)
        if not fp.exists():
            return None, f"模板文件不存在：{name}"
        return fp, None
    fp = TEMPLATE_DIR / f"{name}.pptx"
    if not fp.exists():
        have = sorted(x.stem for x in TEMPLATE_DIR.glob("*.pptx")) if TEMPLATE_DIR.is_dir() else []
        return None, f"模板「{name}」不存在，内置模板：{'、'.join(have) if have else '无'}"
    return fp, None


def theme_font(prs):
    """从 theme1.xml 读主题字体，读不到返回 None。"""
    try:
        root = parse_xml(prs.slide_masters[0].part.part_related_by(RT.THEME).blob)
    except Exception:
        return None
    fs = root.find(".//" + qn("a:fontScheme"))
    major = fs.find(qn("a:majorFont")) if fs is not None else None
    if major is not None:
        for tag in ("a:ea", "a:latin"):      # 中文在 ea 里，latin 只兜底
            el = major.find(qn(tag))
            if el is not None and el.get("typeface"):
                return el.get("typeface")
    return None


def pick_layouts(prs):
    """按页面类型挑版式。

    `--promote` 转出来的模板会把两个版式改名成「封面版式」「正文版式」（同一个则叫
    「统一版式」），这里优先认它们；否则退回 PowerPoint 中文默认名。
    """
    by_name = {lay.name.strip(): lay for lay in prs.slide_layouts}

    only = by_name.get("统一版式")
    if only is not None:
        return {k: only for k in ("封面", "章节", "封底", "目录", "正文")}

    cover = by_name.get("封面版式")
    body = by_name.get("正文版式")
    if cover is not None and body is not None:
        return {"封面": cover, "章节": cover, "封底": cover, "目录": body, "正文": body}

    blank = by_name.get("空白") or by_name.get("Blank")
    cover = cover or by_name.get("标题幻灯片") or blank
    body = body or by_name.get("标题和内容") or blank
    if cover is None or body is None:
        blank = blank or min(prs.slide_layouts, key=lambda x: len(x.placeholders))
        cover = cover or blank
        body = body or blank
    return {"封面": cover, "章节": cover, "封底": cover, "目录": body, "正文": body}


def pick_blank_layout(prs):
    for lay in prs.slide_layouts:
        if lay.name.strip() in ("空白", "Blank"):
            return lay
    return min(prs.slide_layouts, key=lambda x: len(x.placeholders))


def promote_decor(src_slide, layout):
    """把一张示例页上的装饰（非文字形状）搬进版式，图片资源重新挂关系。

    第三方模板常把版式做成空的、装饰逐页画在幻灯片上；搬进版式后，用这个版式
    新建的每一页都会自动带上装饰。返回搬过去的形状个数。
    """
    from copy import deepcopy
    sp_tree = layout._element.cSld.spTree
    n = 0
    for shape in src_slide.shapes:
        if shape.is_placeholder:
            continue
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue                    # 带字的是内容，不是装饰
        el = deepcopy(shape._element)
        for blip in el.iter(qn("a:blip")):   # 图片要重新关联到版式
            rid = blip.get(qn("r:embed"))
            if rid:
                blip.set(qn("r:embed"), layout.part.relate_to(
                    src_slide.part.related_part(rid), RT.IMAGE))
        sp_tree.append(el)
        n += 1
    return n


JUNK_MARKS = ("1ppt.com", "http://", "https://", "www.", "单击此处编辑",
              "单击此处添加", "点击此处添加", "单击此处输入")


def _shape_text(shape):
    """取形状里的文字，组形状往里看一眼。"""
    parts = []
    if shape.has_text_frame:
        parts.append(shape.text_frame.text)
    if shape.shape_type == 6:                 # MSO_SHAPE_TYPE.GROUP
        try:
            for sub in shape.shapes:
                if sub.has_text_frame:
                    parts.append(sub.text_frame.text)
        except Exception:
            pass
    return " ".join(parts)


def clean_template_decor(prs):
    """删掉模板里写死的广告链接和「单击此处编辑…」提示字。返回删掉的个数。

    第三方模板常把占位符提示和下载站广告直接写成普通文本框，套用时会一起显形。
    """
    removed = 0
    for container in [prs.slide_masters[0]] + list(prs.slide_layouts):
        for shape in list(container.shapes):
            if shape.is_placeholder:
                continue
            text = _shape_text(shape)
            if text and any(k in text for k in JUNK_MARKS):
                shape._element.getparent().remove(shape._element)
                removed += 1
    return removed


def strip_placeholders(container):
    """删掉容器里的占位符。版式上的空占位符会被幻灯片继承，露出『单击此处…』。"""
    for ph in list(container.placeholders):
        ph._element.getparent().remove(ph._element)


def drop_slides(prs):
    """清掉模板自带的示例页，只留母版／版式／主题。返回清掉的页数。"""
    lst = prs.slides._sldIdLst
    n = len(lst)
    for sldId in list(lst):
        prs.part.drop_rel(sldId.get(qn("r:id")))
        lst.remove(sldId)
    return n


def open_template(path):
    """返回 (prs, 模板字体, 版式映射, 清理统计)；尺寸不对就抛 ValueError。"""
    prs = Presentation(str(path))
    w, h = prs.slide_width / IN, prs.slide_height / IN
    if abs(w / h - 16 / 9) > 0.01:
        raise ValueError(f"模板 {w:.2f}×{h:.2f} 英寸（{w / h:.2f}:1），本工具只支持 16:9")
    if abs(w - 13.3333) > 0.05 or abs(h - 7.5) > 0.05:
        raise ValueError(f"模板 {w:.2f}×{h:.2f} 英寸，不是标准 13.333×7.5，坐标对不上")
    font = theme_font(prs)
    stripped = drop_slides(prs)       # 模板自带的示例页不能留
    junk = clean_template_decor(prs)  # 写死的广告与提示字
    layouts = pick_layouts(prs)
    seen = {}
    for lay in layouts.values():
        if id(lay._element) not in seen:
            seen[id(lay._element)] = lay
            strip_placeholders(lay)   # 版式上的空占位符会漏出来
    strip_placeholders(prs.slide_masters[0])
    return prs, font, layouts, dict(slides=stripped, junk=junk)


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
    pal, perr = resolve_palette(header)
    if perr:
        errors.append(perr)
    return errors, warnings, pal


# ---------------------------------------------------------------- 渲染

def emu(v):
    return Emu(int(v * IN))


def rgb(h):
    return RGBColor.from_string(h)


def contrast_text(hexcolor):
    """在给定底色上看得清的文字色：浅底用深字，深底用白字。"""
    r, g, b = (int(hexcolor[i:i + 2], 16) / 255 for i in (0, 2, 4))
    lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
    return "1A2233" if lum > 0.6 else "FFFFFF"


def new_slide(prs, pal, layout=None, paint_bg=True):
    s = prs.slides.add_slide(layout or prs.slide_layouts[6])
    for ph in list(s.placeholders):          # 模板的空白版式可能残留占位符
        ph._element.getparent().remove(ph._element)
    if paint_bg:                             # 模板模式下不刷底色，否则盖掉母版背景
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
            r.font.color.rgb = rgb(contrast_text(pal["a1"]) if i == 0 else pal["fg"])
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

def build(prs, pages, pal, out, base, font, layouts=None, paint_bg=True):
    if prs is None:
        prs = Presentation()
        prs.slide_width = Emu(W)
        prs.slide_height = Emu(H)
    sec_idx = 0
    for page in pages:
        slide = new_slide(prs, pal, (layouts or {}).get(page["type"]), paint_bg)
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


def make_template(src, out, cover_no=1, body_no=0):
    """把模板修成真能用的底板。

    分两种情形：
    - 装饰本来就在版式里（很多模板用整版图片做版式背景）→ 直接用那个版式；
    - 装饰逐页画在幻灯片上、版式是空的 → 从样板页把装饰搬进版式。
    最后把两个版式改名成「封面版式」「正文版式」，运行时按名字取。
    """
    prs = Presentation(str(src))
    w, h = prs.slide_width / IN, prs.slide_height / IN
    if abs(w - 13.3333) > 0.05 or abs(h - 7.5) > 0.05:
        raise ValueError(f"模板 {w:.2f}×{h:.2f} 英寸，需要 13.333×7.5 的 16:9")
    junk = clean_template_decor(prs)

    slides = list(prs.slides)
    if not slides:
        raise ValueError("模板里没有页面，挑不出样板")
    cover_slide = slides[min(max(cover_no, 1), len(slides)) - 1]

    if not body_no:                          # 自动挑：版式与封面不同的第一页
        body_slide = cover_slide
        for s in slides:
            if s.slide_layout.name != cover_slide.slide_layout.name:
                body_slide = s
                break
    else:
        body_slide = slides[min(max(body_no, 1), len(slides)) - 1]

    cover_lay = cover_slide.slide_layout
    body_lay = body_slide.slide_layout

    def has_decor(lay):
        return sum(1 for s in lay.shapes if not s.is_placeholder) > 0

    n_cover = n_body = 0
    if not has_decor(cover_lay):
        n_cover = promote_decor(cover_slide, cover_lay)
    if body_lay is not cover_lay and not has_decor(body_lay):
        n_body = promote_decor(body_slide, body_lay)

    if cover_lay is body_lay:
        cover_lay._element.cSld.set("name", "统一版式")
    else:
        cover_lay._element.cSld.set("name", "封面版式")
        body_lay._element.cSld.set("name", "正文版式")

    stripped = drop_slides(prs)
    for lay in {id(cover_lay._element): cover_lay, id(body_lay._element): body_lay}.values():
        strip_placeholders(lay)
    strip_placeholders(prs.slide_masters[0])

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return dict(cover=n_cover, body=n_body, slides=stripped, junk=junk,
                cover_layout=cover_lay.name, body_layout=body_lay.name)


def main():
    ap = argparse.ArgumentParser(description="源文稿 → PPT")
    ap.add_argument("source")
    ap.add_argument("-o", "--out")
    ap.add_argument("--check-only", action="store_true")
    ap.add_argument("--font", default=None)
    ap.add_argument("--promote", action="store_true",
                    help="把源文件示例页的装饰搬进版式，输出一份可用模板")
    ap.add_argument("--cover", type=int, default=1, help="用第几页当封面样板（默认 1）")
    ap.add_argument("--body", type=int, default=0, help="用第几页当正文样板（默认自动找）")
    args = ap.parse_args()

    src = Path(args.source)
    if not src.exists():
        sys.exit(f"找不到文稿：{src}")

    if args.promote:
        if not args.out:
            sys.exit("--promote 需要 -o 指定输出的模板文件")
        try:
            info = make_template(src, args.out, args.cover, args.body)
        except Exception as e:
            sys.exit(f"转换失败：{e}")
        print(f"已生成模板：{args.out}")
        print(f"  封面版式「{info['cover_layout']}」、正文版式「{info['body_layout']}」")
        print(f"  新搬入装饰：封面 {info['cover']} 个、正文 {info['body']} 个（0 表示版式本来就有装饰）")
        print(f"  清掉示例页 {info['slides']} 张、广告／提示文本框 {info['junk']} 个")
        print("  用法：文件头写「模板：" + str(args.out) + "」")
        return
    header, pages = parse(decode_text(src.read_bytes()))
    base = src.parent
    fill_toc(pages)

    # 模板：只当底板，提供尺寸/背景/母版装饰/主题色/主题字体，排版还是我们自己的
    tpl_name = header.get("模板", "").strip()
    tpl_prs = tpl_layout = None
    tpl_pal, tpl_font, tpl_err = {}, None, None
    tpl_stripped = {}
    tpl_layout = None
    if tpl_name:
        fp, err = resolve_template(tpl_name, base)
        if err:
            tpl_err = err
        else:
            try:
                tpl_prs, tpl_font, tpl_layout, tpl_stripped = open_template(fp)
            except Exception as e:
                tpl_err = f"模板「{tpl_name}」用不了：{e}"

    errors, warnings, pal = validate(pages, base, header)
    if tpl_err:
        errors.insert(0, tpl_err)
    font = args.font or tpl_font or "Microsoft YaHei"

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
    n = build(tpl_prs, pages, pal, out, base, font, tpl_layout, paint_bg=tpl_prs is None)
    print(f"已生成 {n} 页：{out}")
    if tpl_prs is not None:
        bits = []
        if tpl_stripped.get("slides"):
            bits.append(f"清掉 {tpl_stripped['slides']} 张示例页")
        if tpl_stripped.get("junk"):
            bits.append(f"清掉 {tpl_stripped['junk']} 个广告／提示文本框")
        note = "，" + "，".join(bits) if bits else ""
        print(f"模板：{tpl_name}（版式装饰与尺寸已继承{note}）")
    print(f"配色：{header.get('配色') or '深蓝（默认）'}")
    print(f"字体：{font}")


if __name__ == "__main__":
    main()
