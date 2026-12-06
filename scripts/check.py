#!/usr/bin/env python3
"""检查 .pptx 有没有看得见的毛病。是否通过由这个脚本判定，不由人或 AI 口头宣布。

    python3 check.py deck.pptx            # 打印结果，并写出 deck.check.json
    python3 check.py deck.pptx --mode read

查什么（「不通过」= 观众能直接看到的问题，必须改；「提醒」= 要看一眼再决定）：

  不通过  文字放不下（读取生成时的 deck.layout.json）
          元素压在一起、卡片压住旁边的内容、元素跑出页面
          字号低于下限；用了 Office/WPS 不自带的字体
          残留占位文字（TODO、XXX、待补、lorem…）
  提醒    中文里夹半角标点、直引号；标题以句号结尾、最后一行只剩一两个字；中文用了斜体
          正文词数超过每页上限；同类页标题位置不一致
          讲演型没有写讲稿；最后一页是「谢谢」而不是结论
          AI 腔：套话（delve、crucial、赋能、综上所述…）；标题用分号对仗；
                 一页里多条要点都是「**粗体标签**：说明」的格式
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

from pptx import Presentation
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from scholar_slides.themes import SIZES, WORD_BUDGET  # noqa: E402

EMU_IN = 914400
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
SAFE_FONTS = {"微软雅黑", "Microsoft YaHei", "宋体", "SimSun", "黑体", "SimHei", "楷体", "KaiTi",
              "仿宋", "FangSong", "等线", "DengXian", "Arial", "Times New Roman", "Calibri",
              "Cambria", "Cambria Math", "Courier New", "Consolas", "Symbol", "+mn-lt", "+mj-lt",
              "+mn-ea", "+mj-ea", "+mn-cs", "+mj-cs"}
SMALL_ROLES = ("footer", "pagenum", "source", "caption", "eqno", "refs", "contact", "num")
FRAME_ROLES = ("card", "bg", "deco")
PLACEHOLDER_RE = re.compile(r"TODO|XXX|xxx|待补|待定|待填|lorem|ipsum|此处输入|【.*?(填写|补充).*?】", re.I)
CJK = r"一-鿿"
HALF_PUNCT_RE = re.compile(rf"[{CJK}][,;:?!()]|[,;:?!()][{CJK}]|[{CJK}]\.(?![0-9])")
STRAIGHT_QUOTE_RE = re.compile(rf"[{CJK}]\s*[\"']|[\"']\s*[{CJK}]")
# AI 写作的高频套话。命中只是提醒：学术里偶尔确实需要其中个别词，看语境决定
AI_WORDS_EN = re.compile(r"\b(delve[sd]?|leverag(e|es|ed|ing)|crucial|pivotal|seamless(ly)?|unlock(s|ing)?|"
                         r"harness(es|ing)?|game[- ]changer|cutting[- ]edge|transformative|holistic|synerg(y|ies)|"
                         r"empower(s|ing)?|elevate[sd]?|landscape|tapestry|realm|paradigm shift|"
                         r"it'?s worth noting|key takeaways?|in summary|in conclusion|let'?s (dive|explore)|"
                         r"dive into|deep dive|a testament to|navigat(e|ing) the|not only .{1,40} but also|"
                         r"plays? a (vital|crucial|key|pivotal) role|robust and|comprehensive overview)\b", re.I)
AI_WORDS_ZH = re.compile(r"赋能|助力|抓手|闭环|全方位|多维度|深度融合|打造|值得注意的是|综上所述|不难发现|"
                         r"显著提升|底层逻辑|一站式|全面提升|重要意义|新时代|硬核|干货|揭秘|一文读懂")
ENDING_RE = re.compile(r"^(谢谢|感谢|致谢|Thank|Q\s*&\s*A|欢迎提问|敬请指正)", re.I)


def all_shapes(slide):
    """页面上的全部形状，包括公式外壳（mc:AlternateContent 的 Choice）里的文本框和表格。"""
    from pptx.shapes.autoshape import Shape
    from pptx.shapes.graphfrm import GraphicFrame
    out = list(slide.shapes)
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
    for ch in slide.shapes._spTree.iter(mc):
        for el in ch:
            tag = el.tag.split("}")[-1]
            if tag == "sp":
                out.append(Shape(el, slide.shapes))
            elif tag == "graphicFrame":
                out.append(GraphicFrame(el, slide.shapes))
    return out


def box(shp):
    return (shp.left / EMU_IN, shp.top / EMU_IN, (shp.left + shp.width) / EMU_IN,
            (shp.top + shp.height) / EMU_IN)


def inter(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if w > 0.02 and h > 0.02 else 0.0


def inside(inner, outer, tol=0.03):
    return (inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol and
            inner[2] <= outer[2] + tol and inner[3] <= outer[3] + tol)


def role(shp):
    return (shp.name or "").split(" ")[0].lower()


SCRIPT_TAGS = {"{%s}%s" % ("http://schemas.openxmlformats.org/officeDocument/2006/math", t)
               for t in ("sub", "sup", "lim", "deg")}


def texts(shp):
    """(文字, 字号, 是否斜体, 西文字体, 中文字体) —— 包括表格单元格和公式里的 run。"""
    out = []
    el = shp._element
    for r in el.iter("{%s}r" % NS["a"], "{%s}r" % NS["m"]):
        rpr = r.find("a:rPr", NS)
        t = "".join(x.text or "" for x in r.findall("a:t", NS) + r.findall("m:t", NS))
        sz = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else None
        it = rpr is not None and rpr.get("i") == "1"
        lat = rpr.find("a:latin", NS) if rpr is not None else None
        ea = rpr.find("a:ea", NS) if rpr is not None else None
        is_math = r.tag.startswith("{%s" % NS["m"])
        if is_math and sz is not None and any(a.tag in SCRIPT_TAGS for a in r.iterancestors()):
            sz = None                    # 上下标、极限下面的字本来就小一级，不拿正文的字号下限去卡它
        out.append((t, sz, it, lat.get("typeface") if lat is not None else None,
                    ea.get("typeface") if ea is not None else None, is_math))
    return out


def check(path, mode):
    prs = Presentation(path)
    sw, sh = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN
    S = SIZES[mode]
    fails, warns, infos = [], [], []

    def F(page, msg):
        fails.append({"page": page, "msg": msg})

    def Wn(page, msg):
        warns.append({"page": page, "msg": msg})

    layout = os.path.splitext(path)[0] + ".layout.json"
    if os.path.exists(layout):
        with open(layout, encoding="utf-8") as f:
            lj = json.load(f)
        for o in lj.get("overflow", []):
            if o.get("dim") == "w":          # 公式宽度是估算的（偏大），超出不多时只提醒
                msg = (f"「{o['element']}」里的公式比文本框宽：估算 {o['need_in']} 英寸，框只有 {o['have_in']} 英寸。"
                       "公式不会自动折行：拆成两行（aligned）、缩短，或换成更宽的版式")
                (F if o["need_in"] > 1.3 * o["have_in"] else Wn)(o["page"], msg + ("" if o["need_in"] > 1.3 * o["have_in"]
                                                                                 else "；看渲染图确认"))
                continue
            F(o["page"], f"「{o['element']}」放不下：内容约需 {o['need_in']} 英寸高，框只有 {o['have_in']} 英寸")
        for o in lj.get("widows", []):
            Wn(o["page"], f"「{o['element']}」最后一行只剩「{o['last_line']}」，改写得长一点或短一点")
        nonbody = ("cover", "section", "references", "credits", "closing", "statement", "agenda", "summary")
        appendix = False                 # 参考文献之后是备用页、附录，不要求结论条
        for pg in lj.get("pages", []):
            appendix = appendix or pg["kind"] == "references"
            if pg["kind"] in nonbody or appendix:
                continue
            if lj.get("style") == "frame" and not pg.get("takeaway"):
                Wn(pg["page"], "学术汇报的内容页没有底部结论条（takeaway=）：听众抓不到这一页的重点")
            if mode == "dense" and pg.get("words", 0) < 30:
                Wn(pg["page"], f"正文只有约 {pg.get('words', 0)} 词，信息量偏低：和相邻页合并，或补上数据和解读")
            cf = pg.get("col_fill") or []
            if (mode == "dense" or lj.get("style") == "frame") and cf and (pg.get("fill") or 0) >= 0.6 and min(cf) < 0.5:
                k = cf.index(min(cf)) + 1
                Wn(pg["page"], f"第 {k} 栏只用了正文区高度的 {min(cf):.0%}，另一栏是满的：这一栏放大字号、补一项证据，"
                               "或把分栏比例调小")
            if (mode == "dense" or lj.get("style") == "frame") and pg.get("fill") is not None and pg["fill"] < 0.6:
                Wn(pg["page"], f"内容只占正文区高度的 {pg['fill']:.0%}，下面空了一大块：放大字号（表格、条形、森林图都有 size=），"
                               "或补上证据，或和相邻页合并")
        if lj.get("font_fallback"):
            infos.append("生成时没找到这些字体的文件，字宽是近似值：" + "、".join(lj["font_fallback"]) +
                         "。「放不下」的判断偏保守，以渲染图为准")
        for pg in lj.get("pages", []):
            if pg.get("over_budget"):
                Wn(pg["page"], f"正文约 {pg['words']} 词，超过每页 {lj.get('word_budget', WORD_BUDGET[mode])} 词的上限"
                               "（1 个英文单词或 2 个汉字算 1 词）")
    else:
        infos.append("没有找到 .layout.json（不是用 scholar-slides 生成的），跳过「放不下」检查，请靠渲染图判断")

    title_pos = {}
    no_notes = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = all_shapes(slide)
        # ---- 越界
        for s in shapes:
            if role(s).startswith("deco"):      # 装饰图形允许出血到页面外
                continue
            b = box(s)
            if b[0] < -0.01 or b[1] < -0.01 or b[2] > sw + 0.01 or b[3] > sh + 0.01:
                F(i, f"「{s.name}」超出页面")
        # ---- 重叠
        content = [s for s in shapes if not role(s).startswith(FRAME_ROLES)
                   and role(s) not in ("footer", "pagenum")]
        frames = [s for s in shapes if role(s).startswith("card")]
        for a_i in range(len(content)):
            for b_i in range(a_i + 1, len(content)):
                a, b = content[a_i], content[b_i]
                ov = inter(box(a), box(b))
                if ov > 0.03:
                    F(i, f"「{a.name}」和「{b.name}」重叠（约 {ov:.2f} 平方英寸）")
        for c in frames:
            for s in content:
                ov = inter(box(c), box(s))
                if ov > 0.03 and not inside(box(s), box(c)):
                    F(i, f"卡片「{c.name}」压住了「{s.name}」的一部分")
        # ---- 文字
        for s in shapes:
            r = role(s)
            floor = 9.5 if r.startswith(SMALL_ROLES) else S["min_body"]
            for t, sz, it, lat, ea, is_math in texts(s):
                if not t.strip():
                    continue
                if sz is not None and sz < floor:
                    F(i, f"「{s.name}」字号 {sz:g} 磅，低于下限 {floor:g} 磅：「{t[:12]}」")
                for fnt in (lat, ea):
                    if fnt and fnt not in SAFE_FONTS:
                        F(i, f"「{s.name}」用了 {fnt}，对方电脑上可能没有这个字体")
                if it and not is_math and re.search(f"[{CJK}]", t):
                    Wn(i, f"中文用了斜体：「{t[:12]}」")
                if PLACEHOLDER_RE.search(t):
                    F(i, f"残留占位文字：「{t[:20]}」")
                if not is_math and r not in ("refs", "footer"):
                    m = AI_WORDS_EN.search(t) or AI_WORDS_ZH.search(t)
                    if m:
                        Wn(i, f"AI 腔套话「{m.group(0)}」：「{t[max(0, m.start() - 10):m.end() + 10]}」")
                if not is_math and r != "refs":      # 参考文献按 GB/T 7714 用半角标点
                    m = HALF_PUNCT_RE.search(t)
                    if m:
                        Wn(i, f"中文里夹了半角标点「{m.group(0)}」：「{t[max(0, m.start() - 6):m.end() + 6]}」")
                    if STRAIGHT_QUOTE_RE.search(t):
                        Wn(i, f"中文里用了直引号，应改为“”：「{t[:16]}」")
            if r == "title":
                title_text = "".join(x[0] for x in texts(s)).strip()
                if re.search(r"[;；]", title_text):
                    Wn(i, f"标题用分号连两个分句（AI 常见的对仗写法），改成一个主张：「{title_text[:30]}」")
                if title_text.endswith(("。", ".")) and not title_text.endswith(("...", "etc.")):
                    Wn(i, f"标题不要以句号结尾：「{title_text[-12:]}」")
                if s.top / EMU_IN < 1.5 and s.width / EMU_IN > 8:      # 内容页标题
                    key = (round(s.left / EMU_IN, 2), round(s.top / EMU_IN, 2))
                    title_pos.setdefault(key, []).append(i)
        # 「**标签**：说明」式要点：一页超过两条就提醒
        labelled = 0
        for s in shapes:
            if not s.has_text_frame:
                continue
            for para in s.text_frame._txBody.findall("a:p", NS):
                rs = para.findall("a:r", NS)
                if len(rs) >= 2:
                    first = rs[0].find("a:rPr", NS)
                    nxt = "".join(x.text or "" for x in rs[1].findall("a:t", NS))
                    if first is not None and first.get("b") == "1" and nxt.lstrip()[:1] in (":", "："):
                        labelled += 1
        if labelled >= 3:
            Wn(i, f"{labelled} 条要点都是「粗体标签：说明」格式，这是 AI 常见写法；改成完整的句子或只留一两处")
        if mode == "talk":       # 内容页要有讲稿；封面、章节页、参考文献页不要求
            has = slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()
            content_title = [s for s in shapes if role(s) == "title" and s.top / EMU_IN < 1.5
                             and s.has_text_frame and not re.match(r"(References|参考文献|Outline|目录)",
                                                                    s.text_frame.text.strip())]
            if not has and content_title:
                no_notes.append(i)
    # 标题几乎一样的两页，多半在重复讲同一件事
    def grams(t):
        t = re.sub(r"\s+", "", t)
        return {t[k:k + 2] for k in range(len(t) - 1)}
    tl = []
    for i, slide in enumerate(prs.slides, 1):
        for s in all_shapes(slide):
            if role(s) == "title" and s.has_text_frame and s.top / EMU_IN < 1.5:
                tl.append((i, s.text_frame.text.strip()))
    for a_i in range(len(tl)):
        for b_i in range(a_i + 1, len(tl)):
            ga, gb = grams(tl[a_i][1]), grams(tl[b_i][1])
            if ga and gb and len(ga & gb) / len(ga | gb) > 0.6:
                Wn(tl[b_i][0], f"标题和第 {tl[a_i][0]} 页几乎一样，可能在重复讲同一件事：「{tl[b_i][1][:24]}」")
    if os.path.exists(layout):         # 结论条也查：同一个结论写在两页上，就是在绕圈子
        tk = [(pg["page"], pg["takeaway"]) for pg in lj.get("pages", []) if pg.get("takeaway")]
        titles = dict(tl)
        for pg, text in tk:            # 结论条大半是标题原话（本页或别的页）：结论条应该补上关键数字或含义
            gk = grams(text)
            for tp, tt in titles.items():
                gt = grams(tt)
                if gt and len(gt & gk) / len(gt) >= 0.65:
                    where = "本页标题" if tp == pg else f"第 {tp} 页的标题"
                    Wn(pg, f"结论条大半在重复{where}：结论条写这一页的含义、关键数字或下一步，不要把标题再说一遍")
        for a_i in range(len(tk)):
            for b_i in range(a_i + 1, len(tk)):
                ga, gb = grams(tk[a_i][1]), grams(tk[b_i][1])
                if ga and gb and len(ga & gb) / len(ga | gb) > 0.6:
                    Wn(tk[b_i][0], f"结论条和第 {tk[a_i][0]} 页几乎一样，同一个结论讲了两遍：合并，或改写成这一页独有的发现")
    if len(title_pos) > 1:
        main = max(title_pos.values(), key=len)
        odd = sorted(p for v in title_pos.values() if v is not main for p in v)
        Wn(odd[0], f"这些页的标题位置和其他内容页不一致：{odd}")
    if no_notes:
        infos.append(f"讲演型：{len(no_notes)} 页没写讲稿（备注）：{no_notes}")
    # ---- 结尾页
    ttl = []
    for s in all_shapes(prs.slides[-1]) if len(prs.slides) else []:
        if role(s) in ("title", "statement") and s.has_text_frame:
            ttl.append(s.text_frame.text.strip())
    if ttl and ENDING_RE.match(ttl[0]):
        Wn(len(prs.slides), "最后一页是致谢/提问页。学术报告应以结论页收尾，答疑时停在结论页")
    return {"file": path, "mode": mode, "passed": not fails, "fails": fails, "warns": warns,
            "infos": infos}


def _console():
    """终端不是 UTF-8 编码时（Windows 的 cp936、cp1252），打不出的字换成问号，不让脚本因为一个 ✅ 报错退出。"""
    for st in (sys.stdout, sys.stderr):
        if (getattr(st, "encoding", "") or "").lower().replace("-", "") != "utf8" and hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")


def main():
    _console()
    ap = argparse.ArgumentParser(description="检查 .pptx 的版面和中文排版问题")
    ap.add_argument("pptx")
    ap.add_argument("--mode", choices=["talk", "read", "dense"],
                    help="talk 讲给人听 / read 发给人看；默认读 layout.json，没有则 talk")
    a = ap.parse_args()
    path = os.path.abspath(a.pptx)
    mode = a.mode
    lj = os.path.splitext(path)[0] + ".layout.json"
    if not mode and os.path.exists(lj):
        with open(lj, encoding="utf-8") as f:
            mode = json.load(f).get("mode")
    res = check(path, mode or "talk")
    out = os.path.splitext(path)[0] + ".check.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    print(("✅ 通过" if res["passed"] else f"❌ 不通过：{len(res['fails'])} 项必须改") +
          f"，{len(res['warns'])} 项提醒")
    for x in sorted(res["fails"], key=lambda d: d["page"]):
        print(f"  ❌ 第 {x['page']} 页  {x['msg']}")
    for x in sorted(res["warns"], key=lambda d: d["page"]):
        print(f"  ⚠ 第 {x['page']} 页  {x['msg']}")
    for x in res["infos"]:
        print(f"  ℹ {x}")
    print(f"结果已写入 {out}")
    sys.exit(0 if res["passed"] else 1)


if __name__ == "__main__":
    main()
