#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 Markdown 源文稿解析成「卷」（一次可以产出多份 PPT）。

约定（与 .txt 标签语法并存，互不影响）：
    # 标题            → 一份新 PPT 的名字（可选）；遇到它就另起一份
    ## xxx            → 一页；xxx 是 封面/目录/章节/正文/封底，写别的按正文
    ### xxx           → 页面大标题
    #### xxx          → 副标题
    ##### xxx         → 正文里的小标题
    普通段落          → 空行或行尾两个空格结束，一段一个文本框
    - / 1.            → 无序 / 有序列表
    >                 → 引用块
    | |               → 表格（第二行 --- 定对齐）
    ![]()             → 图片，方括号里是图注
    <!-- 备注：... --> → 演讲者备注
文件头用 --- 包起来，键和 .txt 一样：模板 / 配色 / 输出 / 字体 / 风格。
"""

import re
from pathlib import Path

DECK_RE = re.compile(r"^#(?!#)\s*(.*)$")
PAGE_RE = re.compile(r"^##(?!#)\s*(.*)$")
H3_RE = re.compile(r"^###(?!#)\s*(.*)$")
H4_RE = re.compile(r"^####(?!#)\s*(.*)$")
H5_RE = re.compile(r"^#####(?!#)\s*(.*)$")
UL_RE = re.compile(r"^[-*+]\s+(.*)$")
OL_RE = re.compile(r"^\d+[.)]\s+(.*)$")
QUOTE_RE = re.compile(r"^>\s?(.*)$")
IMG_RE = re.compile(r"^!\[(.*?)\]\((.+?)\)\s*$")
IMG_ALL = re.compile(r"!\[(.*?)\]\((.+?)\)")
NOTE_RE = re.compile(r"^<!--\s*备注[:：]\s*(.*?)\s*-->$")
TABLE_SEP = re.compile(r"^:?-{3,}:?$")

TYPES = ("封面", "封底", "目录", "章节", "正文")
INLINE_RE = re.compile(r"(\*\*.+?\*\*|(?<!\*)\*[^*]+?\*(?!\*))")


def parse_inline(text):
    """拆行内格式，返回 [(文字, 粗体, 斜体), ...]"""
    out = []
    for piece in INLINE_RE.split(text):
        if not piece:
            continue
        if piece.startswith("**") and piece.endswith("**") and len(piece) > 4:
            out.append((piece[2:-2], True, False))
        elif piece.startswith("*") and piece.endswith("*") and len(piece) > 2:
            out.append((piece[1:-1], False, True))
        else:
            out.append((piece, False, False))
    return out or [(text, False, False)]


def plain(runs):
    return "".join(t for t, _, _ in runs)


def _row(line):
    s = line.strip().replace("｜", "|")
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    return [c.replace("\\|", "|").strip(" \t") for c in re.split(r"(?<!\\)\|", s)]


def is_sep(cells):
    return bool(cells) and all(TABLE_SEP.match(c) for c in cells)


def read_header(lines, start):
    """从 start 位置读 --- 包起来的键值对，没有闭合围栏就返回 (None, start)。"""
    header = {}
    if start >= len(lines) or lines[start].strip() != "---":
        return None, start
    for i in range(start + 1, len(lines)):
        if lines[i].strip() == "---":
            for raw in lines[start + 1:i]:
                m = re.match(r"^([^:：]+)[:：]\s*(.*)$", raw.strip())
                if m:
                    header[m.group(1).strip()] = m.group(2).strip()
            return header, i + 1
    return None, start


def parse_decks(text, default_name=None):
    """解析成多卷，返回 [{name, header, pages, named}]。"""
    lines = text.splitlines()
    decks = []
    cur_deck = None
    cur_page = None
    pend = None
    pending_header = {}

    def new_deck(name, named):
        nonlocal pending_header
        d = dict(name=(name or default_name or "未命名"), header=pending_header,
                 pages=[], named=named)
        pending_header = {}
        return d

    def pages():
        return cur_deck["pages"] if cur_deck else []

    def add_page(title_text):
        type_ = title_text.strip() or "正文"
        if type_ not in TYPES:
            type_ = "正文"
        p = dict(no=len(pages()) + 1, type=type_, title=[], subtitle=[],
                 texts=[], items=[], blocks=[], table=[], align=[], tcap=[],
                 images=[], notes=[], lineno=0)
        cur_deck["pages"].append(p)
        return p

    def emit():
        nonlocal pend
        if cur_page is None or pend is None:
            pend = None
            return
        k = pend["kind"]
        if k == "p":
            runs = parse_inline("".join(pend["lines"]))
            if plain(runs).strip():
                cur_page["blocks"].append(dict(kind="p", runs=runs))
        elif k in ("ul", "ol"):
            if pend["items"]:
                cur_page["blocks"].append(dict(kind=k, items=pend["items"]))
        elif k == "quote":
            if pend["lines"]:
                cur_page["blocks"].append(dict(kind="quote", lines=pend["lines"]))
        elif k == "table":
            if pend["rows"]:
                cur_page["blocks"].append(dict(kind="table", rows=pend["rows"],
                                               align=pend["align"]))
        pend = None

    def ensure(kind):
        if pend is not None and pend["kind"] != kind:
            emit()

    i = 0
    while i < len(lines):
        line = lines[i].rstrip("\n")
        stripped = line.strip()

        # 文件头：只在还没进入页面时按头部处理
        if stripped == "---" and cur_page is None:
            header, nxt = read_header(lines, i)
            if header is not None:
                if (cur_deck is not None and not cur_deck["pages"]
                        and not cur_deck["header"]):
                    cur_deck["header"] = header      # 紧跟在 # 一级标题后面的文件头
                else:
                    pending_header = header
                i = nxt
                continue

        m = DECK_RE.match(line)
        if m:
            emit()
            cur_deck = new_deck(m.group(1).strip(), True)
            decks.append(cur_deck)
            cur_page = None
            i += 1
            continue
        m = PAGE_RE.match(line)
        if m:
            emit()
            if cur_deck is None:
                cur_deck = new_deck(None, False)
                decks.append(cur_deck)
            cur_page = add_page(m.group(1))
            cur_page['lineno'] = i + 1
            i += 1
            continue
        m = H3_RE.match(line)
        if m:
            emit()
            if cur_page is not None:
                cur_page["title"].append(m.group(1).strip())
            i += 1
            continue
        m = H4_RE.match(line)
        if m:
            emit()
            if cur_page is not None:
                cur_page["subtitle"].append(m.group(1).strip())
            i += 1
            continue
        m = H5_RE.match(line)
        if m:
            emit()
            if cur_page is not None:
                cur_page["blocks"].append(dict(kind="h",
                                               runs=parse_inline(m.group(1).strip())))
            i += 1
            continue
        m = NOTE_RE.match(stripped)
        if m:
            if cur_page is not None:
                cur_page["notes"].append(m.group(1))
            i += 1
            continue
        imgs = IMG_ALL.findall(stripped)
        if imgs and not IMG_ALL.sub("", stripped).strip():
            # 一行写多张图 → 同一块左右并排；换行再写 → 另一块上下排
            emit()
            if cur_page is not None:
                items = [dict(path=pp.strip(), caption=cc.strip()) for cc, pp in imgs]
                if len(items) == 1:
                    cur_page["blocks"].append(dict(kind="image",
                                                   path=items[0]["path"],
                                                   caption=items[0]["caption"]))
                else:
                    cur_page["blocks"].append(dict(kind="images", items=items))
            i += 1
            continue
        if stripped.startswith("|"):
            ensure("table")
            if pend is None:
                pend = dict(kind="table", rows=[], align=[])
            cells = _row(stripped)
            if is_sep(cells):
                pend["align"] = [("center" if c.startswith(":") and c.endswith(":")
                                  else "right" if c.endswith(":") else "left")
                                 for c in cells]
            else:
                pend["rows"].append(cells)
            i += 1
            continue

        m = UL_RE.match(stripped)
        if m:
            ensure("ul")
            if pend is None:
                pend = dict(kind="ul", items=[])
            pend["items"].append(parse_inline(m.group(1)))
            i += 1
            continue
        m = OL_RE.match(stripped)
        if m:
            ensure("ol")
            if pend is None:
                pend = dict(kind="ol", items=[])
            pend["items"].append(parse_inline(m.group(1)))
            i += 1
            continue
        m = QUOTE_RE.match(stripped)
        if m:
            ensure("quote")
            if pend is None:
                pend = dict(kind="quote", lines=[])
            pend["lines"].append(parse_inline(m.group(1)))
            i += 1
            continue

        if not stripped:
            emit()
            i += 1
            continue

        ensure("p")
        if pend is None:
            pend = dict(kind="p", lines=[])
        pend["lines"].append(stripped)
        if line.endswith("  "):
            emit()
        i += 1

    emit()

    for d in decks:                        # 目录页没写内容时用章节标题补
        secs = [p["title"][0] for p in d["pages"] if p["type"] == "章节" and p["title"]]
        for p in d["pages"]:
            if p["type"] == "目录" and not p["blocks"] and not p["texts"]:
                p["blocks"] = [dict(kind="ul", items=[parse_inline(s) for s in secs])]
    return decks


def load(path):
    """读文件，返回多卷结构。"""
    p = Path(path)
    data = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return parse_decks(data.decode(enc), default_name=p.stem)
        except UnicodeDecodeError:
            pass
    return parse_decks(data.decode("utf-8", errors="replace"), default_name=p.stem)
