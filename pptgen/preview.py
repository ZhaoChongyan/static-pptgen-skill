#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把生成的 pptx 画成 PNG 预览，用于没有 PowerPoint/LibreOffice 时检查排版。"""

import os
import re
import sys
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

try:
    if sys.stdout and sys.stdout.encoding and sys.stdout.encoding.lower() not in ("utf-8", "utf8"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

PPI = 100.0                     # 预览按 100 像素/英寸

FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyh.ttc",                                    # Windows 微软雅黑
    r"C:\Windows\Fonts\simhei.ttf",                                  # Windows 黑体
    r"C:\Windows\Fonts\simsun.ttc",                                  # Windows 宋体
    "/system/fonts/NotoSansCJK-Regular.ttc",                         # Android / 手机 proot
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",        # Linux
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
]
BOLD_CANDIDATES = [
    r"C:\Windows\Fonts\msyhbd.ttc",
    "/system/fonts/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
]
_font_cache = {}


def find_font(bold=False):
    """按平台找中文字体，可用环境变量 PPT_FONT 强制指定。"""
    key = bool(bold)
    if key in _font_cache:
        return _font_cache[key]
    env = os.environ.get("PPT_FONT")
    if env and os.path.exists(env):
        _font_cache[key] = env
        return env
    for p in (BOLD_CANDIDATES if bold else []) + FONT_CANDIDATES:
        if os.path.exists(p):
            _font_cache[key] = p
            return p
    _font_cache[key] = None
    return None


def px(emu):
    return int(emu / 914400 * PPI)


def get_fill(shape):
    try:
        c = shape.fill.fore_color
        if c.type is not None and c.rgb is not None:
            return "#" + str(c.rgb)
    except Exception:
        pass
    return None


TOKEN_RE = re.compile(r"[A-Za-z0-9]+(?:[.,:%/+\-][A-Za-z0-9]+)*|.", re.S)


def wrap_text(d, text, font, maxw):
    """按词换行：拉丁词和数字不拆开（原来会把 155 mm 拆成 15 / 5）。"""
    lines, cur = [], ""
    for tok in TOKEN_RE.findall(text):
        cand = cur + tok
        if not cur or d.textlength(cand, font=font) <= maxw:
            cur = cand
        else:
            lines.append(cur)
            cur = tok
    if cur or not lines:
        lines.append(cur)
    return lines


def draw_text(d, shape, W, H):
    tf = shape.text_frame
    box = (px(shape.left), px(shape.top), px(shape.width), px(shape.height))
    x, y, w, h = box
    cy = y
    for p in tf.paragraphs:
        runs = p.runs
        if not runs:
            cy += 10
            continue
        run = runs[0]
        pt = run.font.size.pt if run.font.size else 18
        bold = bool(run.font.bold)
        try:
            color = "#" + str(run.font.color.rgb) if run.font.color.rgb else "#333333"
        except Exception:
            color = "#333333"
        size = max(8, int(pt * PPI / 72.0))
        fpath = find_font(bold) or find_font(False)
        try:
            font = ImageFont.truetype(fpath, size) if fpath else ImageFont.load_default()
        except Exception:
            font = ImageFont.load_default()
        text = "".join(r.text for r in runs)
        lines = wrap_text(d, text, font, w)
        align = str(p.alignment or "")
        for ln in lines:
            lw = d.textlength(ln, font=font)
            if "CENTER" in align:
                lx = x + (w - lw) / 2
            elif "RIGHT" in align:
                lx = x + w - lw
            else:
                lx = x
            if cy < H:
                d.text((lx, cy), ln, font=font, fill=color)
            cy += int(size * 1.32)
        cy += int(size * 0.25)


def wrap_lines(d, text, font, maxw):
    return wrap_text(d, text, font, maxw)


def draw_table(d, sh):
    """表格是 graphic frame，没有 text_frame，得按单元格自己画。"""
    tbl = sh.table
    xs = [px(sh.left)]
    for col in tbl.columns:
        xs.append(xs[-1] + px(col.width))
    ys = [px(sh.top)]
    for row in tbl.rows:
        ys.append(ys[-1] + px(row.height))
    for i, row in enumerate(tbl.rows):
        for j, cell in enumerate(row.cells):
            x0, y0, x1, y1 = xs[j], ys[i], xs[j + 1], ys[i + 1]
            try:
                fill = "#" + str(cell.fill.fore_color.rgb)
            except Exception:
                fill = None
            d.rectangle([x0, y0, x1, y1], fill=fill, outline="#BBBBBB")
            text = cell.text_frame.text
            if not text.strip():
                continue
            p = cell.text_frame.paragraphs[0]
            run = p.runs[0] if p.runs else None
            pt = run.font.size.pt if (run and run.font.size) else 12
            bold = bool(run.font.bold) if run else False
            try:
                color = "#" + str(run.font.color.rgb) if (run and run.font.color.rgb) else "#333333"
            except Exception:
                color = "#333333"
            size = max(8, int(pt * PPI / 72.0))
            fpath = find_font(bold) or find_font(False)
            try:
                font = ImageFont.truetype(fpath, size) if fpath else ImageFont.load_default()
            except Exception:
                font = ImageFont.load_default()
            pad = 4
            lines = wrap_lines(d, text, font, max(10, (x1 - x0) - pad * 2))
            lh = int(size * 1.3)
            ty = y0 + max(pad, ((y1 - y0) - lh * len(lines)) // 2)
            align = str(p.alignment or "")
            for ln in lines:
                lw = d.textlength(ln, font=font)
                if "CENTER" in align:
                    tx = x0 + ((x1 - x0) - lw) / 2
                elif "RIGHT" in align:
                    tx = x1 - pad - lw
                else:
                    tx = x0 + pad
                if ty < y1:
                    d.text((tx, ty), ln, font=font, fill=color)
                ty += lh


def render(path, outdir):
    prs = Presentation(path)
    W, H = px(prs.slide_width), px(prs.slide_height)
    outs = []
    for i, slide in enumerate(prs.slides, 1):
        bg = "white"
        try:
            bg = "#" + str(slide.background.fill.fore_color.rgb)
        except Exception:
            try:                              # 模板模式：底色在母版上
                bg = "#" + str(slide.slide_layout.slide_master.background.fill.fore_color.rgb)
            except Exception:
                pass
        im = Image.new("RGB", (W, H), bg)
        d = ImageDraw.Draw(im)
        for sh in slide.shapes:
            if getattr(sh, "has_table", False):
                draw_table(d, sh)
                continue
            if sh.shape_type == 13 or hasattr(sh, "image"):
                try:
                    blob = sh.image.blob
                    pic = Image.open(BytesIO(blob)).convert("RGB")
                    x, y, w, h = px(sh.left), px(sh.top), px(sh.width), px(sh.height)
                    pic = pic.resize((max(1, w), max(1, h)))
                    im.paste(pic, (x, y))
                    d.rectangle([x, y, x + w, y + h], outline="#999999")
                    continue
                except Exception:
                    pass
            if sh.has_text_frame and sh.text_frame.text.strip():
                draw_text(d, sh, W, H)
                continue
            c = get_fill(sh)
            if c:
                d.rectangle([px(sh.left), px(sh.top), px(sh.left) + px(sh.width),
                             px(sh.top) + px(sh.height)], fill=c)
        p = Path(outdir) / f"preview_{i:02d}.png"
        im.save(p)
        outs.append(str(p))
    return outs


PS_SCRIPT = r'''
param([string]$Src, [string]$OutDir)
$ErrorActionPreference = "Stop"
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open($Src, $true, $false, $false)
$n = $pres.Slides.Count
for ($i = 1; $i -le $n; $i++) {
  $idx = "{0:D2}" -f $i
  $path = Join-Path $OutDir ("preview_" + $idx + ".png")
  $pres.Slides.Item($i).Export($path, "PNG", 1920, 1080)
}
$pres.Close()
$ppt.Quit()
'''


def render_com(src, outdir):
    """用本机 PowerPoint 导出真渲染，母版/版式装饰都会画出来（仅 Windows）。"""
    import subprocess
    import tempfile
    src_abs = str(Path(src).resolve())
    out_abs = str(Path(outdir).resolve())
    script = PS_SCRIPT
    fd, ps1 = tempfile.mkstemp(suffix=".ps1")
    os.close(fd)
    try:
        Path(ps1).write_text(script, encoding="ascii", errors="replace")
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", ps1, "-Src", src_abs, "-OutDir", out_abs],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0:
            print("PowerPoint 导出失败：", (r.stderr or "").strip()[:300])
            return []
    finally:
        try:
            os.remove(ps1)
        except OSError:
            pass
    return sorted(str(p) for p in Path(outdir).glob("preview_*.png"))


if __name__ == "__main__":
    argv = sys.argv[1:]
    use_com = "--com" in argv
    if use_com:
        argv.remove("--com")
    src = argv[0]
    outdir = argv[1] if len(argv) > 1 else "."
    Path(outdir).mkdir(parents=True, exist_ok=True)
    outs = render_com(src, outdir) if use_com else render(src, outdir)
    for p in outs:
        print(p)
    if use_com:
        print("（PowerPoint 真渲染，含母版装饰）")
        sys.exit(0 if outs else 1)
    try:
        prs = Presentation(src)
        extra = sum(1 for m in prs.slide_masters
                    for s in m.shapes if not s.is_placeholder)
        if extra:
            print(f"提示：母版上有 {extra} 个装饰形状（色条、页眉、校徽等），"
                  f"预览不绘制它们，最终以 PowerPoint 里打开为准。")
    except Exception:
        pass
