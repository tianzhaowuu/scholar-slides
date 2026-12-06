#!/usr/bin/env python3
"""从单位或课题组的 PPT 模板里取出版式外框，给 Deck(frame=...) 用。

    python3 template_frame.py 模板.pptx --list                      # 看有哪些版式、每页用的背景、标题放在哪
    python3 template_frame.py 模板.pptx --slide-bg 3 -o content_bg.png   # 取第 3 页的背景图（标题栏、logo 常在里面）
    python3 template_frame.py 模板.pptx --layout 封面 -o cover_bg.png    # 把某个版式渲染成空白页图片（要 PowerPoint 或 LibreOffice）

--list 会打印每页标题文字框的位置和颜色，抄进 frame 的 title_box、title_color：

    Deck(..., theme="academic", frame={"background": "content_bg.png", "title_box": (1.14, 0.0, 11.9, 0.72),
                                       "title_color": "FFFFFF", "content_top": 0.95,
                                       "cover_background": "cover_bg.png", "cover": {"title_box": …, "align": "c"}})

只读模板，不改原文件。
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from collections import Counter

from pptx import Presentation

NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
IN = 914400


def bg_part(owner):
    """幻灯片 / 版式 / 母版背景里的图片部件，没有就返回 None。"""
    blip = owner._element.find(f".//{NS_P}bg//{NS_A}blip")
    if blip is None:
        return None
    return owner.part.related_part(blip.get(NS_R + "embed"))


def title_shape(slide):
    """页面最上方、文字最多的那个文字框，多半就是标题。"""
    cands = [s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip() and s.top < IN * 1.3]
    return min(cands, key=lambda s: s.top) if cands else None


def run_color(shape):
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            try:
                if r.font.color and r.font.color.type is not None:
                    return str(r.font.color.rgb)
            except AttributeError:
                return "（主题色）"
    return None


def cmd_list(prs):
    print(f"页面 {prs.slide_width / IN:.2f} × {prs.slide_height / IN:.2f} 英寸，{len(prs.slides)} 页")
    used = Counter(s.slide_layout.name for s in prs.slides)
    print("\n版式（括号里是用到的页数）：")
    for m in prs.slide_masters:
        for lay in m.slide_layouts:
            ph = [f"{s.name}@({s.left / IN:.2f},{s.top / IN:.2f},{s.width / IN:.2f},{s.height / IN:.2f})"
                  for s in lay.placeholders]
            print(f"  {lay.name}（{used.get(lay.name, 0)}）  背景图：{'有' if bg_part(lay) else '无'}  占位符：{'; '.join(ph)}")
    print("\n各页背景和标题：")
    for i, s in enumerate(prs.slides, 1):
        part = bg_part(s) or bg_part(s.slide_layout) or bg_part(s.slide_layout.slide_master)
        t = title_shape(s)
        tinfo = (f"标题框 ({t.left / IN:.2f}, {t.top / IN:.2f}, {t.width / IN:.2f}, {t.height / IN:.2f})"
                 f" 颜色 {run_color(t)}「{t.text_frame.text.strip()[:24]}」") if t else "没找到标题"
        print(f"  第 {i} 页  版式「{s.slide_layout.name}」  背景图 {part.partname if part else '无'}  {tinfo}")
        if i >= 12:
            print("  ……（只列前 12 页）")
            break


def cmd_slide_bg(prs, n, out):
    s = prs.slides[n - 1]
    part = bg_part(s) or bg_part(s.slide_layout) or bg_part(s.slide_layout.slide_master)
    if part is None:
        sys.exit(f"第 {n} 页没有背景图片（标题栏可能是形状）：改用 --layout 把它的版式渲染成图片")
    with open(out, "wb") as f:
        f.write(part.blob)
    print(f"已保存 {out}")


def cmd_layout(path, name, out):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import render                                               # 同目录的渲染脚本
    prs = Presentation(path)
    lay = next((l for m in prs.slide_masters for l in m.slide_layouts if l.name == name), None)
    if lay is None:
        sys.exit(f"没有叫「{name}」的版式；先用 --list 看看")
    sld_ids = prs.slides._sldIdLst
    for sid in list(sld_ids):                                   # 删掉原有页面，只留一张空白版式页
        prs.part.drop_rel(sid.rId)
        sld_ids.remove(sid)
    slide = prs.slides.add_slide(lay)
    for ph in list(slide.placeholders):                         # 去掉占位符，只剩版式本身的图形
        ph._element.getparent().remove(ph._element)
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "layout.pptx")
        prs.save(src)
        pdf, used = render.to_pdf(src, os.path.join(tmp, "layout.pdf"))
        pngs, _ = render.to_png(pdf, tmp, dpi=220)
        shutil.copyfile(pngs[0], out)
    print(f"已保存 {out}（{used} 渲染）")


def _console():
    """终端不是 UTF-8 编码时（Windows 的 cp936、cp1252），打不出的字换成问号，不让脚本因为一个 ✅ 报错退出。"""
    for st in (sys.stdout, sys.stderr):
        if (getattr(st, "encoding", "") or "").lower().replace("-", "") != "utf8" and hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")


def main():
    _console()
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("template")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--slide-bg", type=int, metavar="N")
    ap.add_argument("--layout", metavar="版式名")
    ap.add_argument("-o", "--out")
    a = ap.parse_args()
    if a.template.lower().endswith((".potx", ".ppt", ".pot")):
        sys.exit("python-pptx 只能读 .pptx：请先在 PowerPoint 里把模板另存为 .pptx 再来取外框")
    prs = Presentation(a.template)
    if a.list or not (a.slide_bg or a.layout):
        cmd_list(prs)
    if a.slide_bg:
        cmd_slide_bg(prs, a.slide_bg, a.out or "content_bg.png")
    if a.layout:
        cmd_layout(a.template, a.layout, a.out or "layout_bg.png")


if __name__ == "__main__":
    main()
