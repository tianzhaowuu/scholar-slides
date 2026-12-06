"""自由排版：一页里并排放表格、条形、森林图、原生图表、图片和说明文字。

组会、答辩、会议报告常要「一页讲透一个分析」：左边证据表，右边图，底部一句结论。固定页型放不下这种组合时用：

    s = d.page("Flipped groups scored 4.3 points higher, in five of six sections",
               takeaway="Pooled gain 4.3 points (95% CI 2.7 to 5.9): only section D is below zero", notes="讲稿……")
    (lx, lw), (rx, rw) = d.split(0.62)                      # 左 62%，右 38%
    y = d.heading(s, lx, d.cy, lw, "Final exam: flipped minus lecture (points)")
    y = d.forest(s, lx, y, lw, rows, xlim=(-8, 14), ticks=[-5, 0, 5, 10], ref=0, cols=["n", "Difference (95% CI)"])
    d.para(s, lx, y + 0.1, lw, "Fixed-effect pooling; section D changed instructor mid-term.", muted=True)
    y = d.heading(s, rx, d.cy, rw, "Passed the final (score ≥ 60)")
    y = d.bars(s, rx, y, rw, [("Lecture", 79.3, "muted"), ("Flipped", 89.8)], vmax=100, fmt="{:.1f}%")
    d.grid(s, rx, y + 0.2, rw, ["Analysis", "Difference"], checks, marks={(1, 1): "good"})

每个放置函数都返回放完后的下边 y，接着往下放时自己加一点间距（0.08–0.15 英寸）。
正文区是 x ∈ [ML, ML + d.cw]、y ∈ [d.cy, d.cb]；有结论条时 d.cb 已经让到结论条上方。
这一页最低放到了哪里由引擎记下，超出正文区时保存时报「放不下」。
"""
from __future__ import annotations

import math
import re

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

from . import metrics


def _deck():
    from . import deck      # 延迟导入：deck.py 里的 Deck 继承这里的 Panels
    return deck


def _dw(text):
    """显示宽度的粗略估计：汉字算 2，其他字符算 1。"""
    text = _deck().visible(str(text), math="xxxx")
    return len(text) + len(metrics.CJK_RE.findall(text))


class Panels:
    # ------------------------------------------------------------ 页面和分栏
    def page(self, title, takeaway=None, notes=None):
        """空白内容页：只有标题、页脚和底部结论条，正文用下面的放置函数自己排。返回 slide。"""
        slide = self._content("custom", title, notes, takeaway)
        self._low = self.cy
        self._cols, self._marks = [], []
        return slide

    def split(self, *parts, gap=0.4):
        """把正文宽度分成几栏，返回 [(x, w), …]。split(0.6)：左 60% 右 40%；split(1, 1, 1)：三等分。"""
        if len(parts) == 1:
            parts = (parts[0], 1 - parts[0])
        avail = self.cw - gap * (len(parts) - 1)
        out, x = [], _deck().ML
        for p in parts:
            w = avail * p / sum(parts)
            out.append((x, w))
            x += w + gap
        self._cols = list(out)           # 记下分栏，页面结束时算每一栏各用了多少
        return out

    def _used(self, bottom, x=None):
        """记下这一页放到了哪里。x 是这块东西的左边，用来算它在哪一栏。"""
        self._low = max(self._low if self._low is not None else bottom, bottom)
        if x is not None and getattr(self, "_marks", None) is not None:
            self._marks.append((x, bottom))
        return bottom

    used = _used             # 公开名字：自己画完一块后 d.used(下边 y)，引擎才知道这一页放到了哪里

    def _close_page(self):
        """上一页用了放置函数时，检查内容有没有超出正文区，并记下内容占了正文区多高（check.py 据此提醒半页空白）。"""
        if self.pages and getattr(self, "_low", None) is not None:
            self._record("page", self._low - self.cy, self.cb - self.cy)
            have = max(self.cb - self.cy, 0.1)
            self.pages[-1]["fill"] = round((self._low - self.cy) / have, 2)
            cols, marks = getattr(self, "_cols", None) or [], getattr(self, "_marks", None) or []
            if len(cols) > 1:            # 分栏页：每一栏各用了正文区多高（一栏满、一栏空，整页的数字看不出来）
                self.pages[-1]["col_fill"] = [
                    round(max([b - self.cy for mx, b in marks if cx - 0.02 <= mx < cx + cw] + [0]) / have, 2)
                    for cx, cw in cols]
        self._low, self._cols, self._marks = None, None, None

    def _ps(self):
        """放置函数的默认字号：dense 14、read 15、talk 18 磅（表格、条形、森林图、正文）。"""
        return max(self.s["small"], self.s["sub"] - 1)

    def _line_h(self, size):
        """一行字（含文本框上下内边距）的高度。"""
        return self.measure([self.P("国A", size=size)], 20)

    def _tone(self, tone):
        """色调 → (图形颜色, 文字颜色)：accent 主色、muted 灰、key 鲜艳红、text 正文色，或直接给六位色号。"""
        vivid = self.c.get("vivid", "FF3B30")
        if tone in (None, "accent"):
            return self._accent, self._accent
        if tone == "muted":
            return self._tint_of(self.c["muted"], 0.45), self.c["muted"]
        if tone in ("key", "neg"):
            return vivid, vivid
        if tone in ("pos", "warn"):              # 和流程图的判断标签同一套：pos 绿、warn 橙
            c = {"pos": "248A3D", "warn": "B25000"}[tone]
            return c, c
        if tone == "text":
            return self.c["text"], self.c["text"]
        try:
            tone = _deck()._hex(tone)
        except ValueError:
            raise ValueError(f"色调 {tone!r} 不认识，可以用 accent、muted、key、pos、warn、neg、text 或六位色号") from None
        r, g, b = (int(tone[i:i + 2], 16) for i in (0, 2, 4))     # 六位色号：太浅的颜色写字时换成灰字
        light = 0.299 * r + 0.587 * g + 0.114 * b > 165
        return tone, (self.c["muted"] if light else tone)

    def _seg(self, slide, x1, y1, x2, y2, color, weight=1.0, dash=None, head=False, name="deco-line"):
        """任意方向的一段线（可带箭头、虚线）。"""
        ln = self.rule(slide, x1, y1, 0.01, color=color, weight=weight, name=name)
        D = _deck()
        ln.begin_x, ln.begin_y, ln.end_x, ln.end_y = D._emu(x1), D._emu(y1), D._emu(x2), D._emu(y2)
        lnx = ln.line._get_or_add_ln()
        if dash:
            etree.SubElement(lnx, qn("a:prstDash")).set("val", dash)
        if head:
            t = etree.SubElement(lnx, qn("a:tailEnd"))
            t.set("type", "triangle")
            t.set("w", "med")
            t.set("len", "med")
        return ln

    def _dot(self, slide, cx, cy, size, color, shape="oval", name="deco-dot"):
        D = _deck()
        kind = MSO_SHAPE.DIAMOND if shape == "diamond" else MSO_SHAPE.OVAL
        shp = slide.shapes.add_shape(kind, D._emu(cx - size / 2), D._emu(cy - size / 2), D._emu(size), D._emu(size))
        shp.name = name
        self._paint(shp, [(0, color, 100)])
        return shp

    # ------------------------------------------------------------ 文字
    def heading(self, slide, x, y, w, text, size=None, color=None):
        """栏目小标题（主色粗体），返回下面内容开始的 y。"""
        p = self.P(text, size=size or self.s["sub"], bold=True, color=color or self._accent)
        _, h = self.text(slide, x, y, w, 0, [p], name="body-heading", fit=True)
        return self._used(y + h, x) + 0.04

    def para(self, slide, x, y, w, text, size=None, color=None, muted=False, bold=False, align="l", bullet=False,
             after=4, name="body-para"):
        """一段或几段文字（可以用 **加粗**、!!重点!!、$公式$），返回下边 y。text 是字符串或字符串列表。
        muted=True 用小一号的灰字，写口径、样本量、数据来源这类说明；bullet=True 每段前加圆点。"""
        items = [text] if isinstance(text, str) else list(text)
        size = size or (max(self.s["caption"] + 1, self._ps() - 2) if muted else self._ps())
        col = color or (self.c["muted"] if muted else self.c["text"])
        paras = [self.P(t, size=size, color=col, bold=bold, align=align, bullet="•" if bullet else None,
                        after=after if k < len(items) - 1 else 0) for k, t in enumerate(items)]
        _, h = self.text(slide, x, y, w, 0, paras, name=name, fit=True)
        return self._used(y + h, x)

    # ------------------------------------------------------------ 表格
    def _grid_layout(self, w, header, rows, col_widths, size, highlight, marks, align, pad):
        """表格排版：列宽、每行高度、每列对齐。不画。"""
        all_rows = [list(header)] + [list(r) for r in rows]
        ncol = len(header)
        for k, r in enumerate(rows):
            if len(r) != ncol:
                raise ValueError(f"表格第 {k} 行有 {len(r)} 格，表头有 {ncol} 列")
        for (ri, ci), mk in marks.items():
            if mk not in ("key", "fill", "good", "bold"):
                raise ValueError(f"marks 里 ({ri}, {ci}) 写的 {mk!r} 不认识，可以用 key、fill、good、bold")
            if not (0 <= ri < len(rows) and 0 <= ci < ncol):
                raise ValueError(f"marks 里的 ({ri}, {ci}) 不在表格里：数据有 {len(rows)} 行 {ncol} 列，"
                                 "行号、列号都从 0 起，行号不含表头")
        m = 0.08 if self.mode == "dense" else 0.1          # 单元格左右内边距
        widths = ([w * c / sum(col_widths) for c in col_widths] if col_widths else
                  self._auto_widths(all_rows, w, size, m))
        if align is None:      # 第一列、会折行的列和长文字列左对齐；短的数字和词居中
            one = self._line_h(size) * 1.4
            align = []
            for j in range(ncol):
                body = [str(r[j]) for r in all_rows[1:]] or [""]
                wraps = any(self.measure([self.P(t, size=size)], widths[j] - 2 * m) > one for t in body)
                avg = sum(_dw(t) for t in body) / len(body)
                align.append("l" if j == 0 or wraps or avg > 14 else "c")
        else:
            align = list(align)
        heights, orphans = [], []
        for i, r in enumerate(all_rows):
            hmax = 0.0
            for j, cell in enumerate(r):
                bold = i == 0 or (i - 1) in highlight or bool(marks.get((i - 1, j)))
                p = self.P(str(cell), size=size, bold=bold)
                hmax = max(hmax, self.measure([p], widths[j] - 2 * m))
                last = self._orphan(p, widths[j] - 2 * m)
                if last:
                    orphans.append(f"{str(cell)[:10]}…→{last}")
            heights.append(hmax + pad)
        return dict(rows=all_rows, widths=widths, heights=heights, align=align, margin=m, size=size, orphans=orphans)

    def _auto_widths(self, all_rows, w, size, m):
        """没给列宽时按内容定：正文里短的格子（名称、数字）整个不折行，表头可以在词间折行，任何一个词都不许从中间断开；
        剩下的宽度按各列还想要多少分。"""
        ea, latin = self.f["ea"], self.f["latin"]

        def width(t):
            return metrics.text_width(t, size, ea, latin, True) / 72          # 按粗体算，留一点余量

        nat, mins = [], []
        for j in range(len(all_rows[0])):
            nj = mj = 0.0
            for i, r in enumerate(all_rows):
                t = _deck().visible(str(r[j]), math="XXXX")
                full = width(t)
                nj = max(nj, full)
                if i > 0 and _dw(t) <= 12:
                    mj = max(mj, full)
                else:
                    parts = re.findall(r"[^\s　-〿一-鿿＀-￯]+|[一-鿿]", t)
                    mj = max([mj] + [width(p) for p in parts])
            nat.append(nj + 2 * m + 0.04)
            mins.append(mj + 2 * m + 0.04)
        if sum(nat) <= w:                      # 每列都能一行放下：按需要的宽度等比放大
            return [n * w / sum(nat) for n in nat]
        if sum(mins) >= w:                     # 连最短都放不下：按最短的比例分，放不下会在保存时报出来
            return [x * w / sum(mins) for x in mins]
        want = [max(n - mn, 0.0) for n, mn in zip(nat, mins)]
        return [mn + (w - sum(mins)) * wt / (sum(want) or 1) for mn, wt in zip(mins, want)]

    def _grid(self, slide, x, y, w, header, rows, col_widths=None, size=None, highlight=None, marks=None,
              align=None, pad=0.08, extra=0.0, name="table", lay=None):
        """画一张表，返回 (形状, 高度)。三种风格各有线型：学术外框是浅主色表头 + 每行一条细线；
        苹果风是灰色表头 + 细线；论文风是三线表。"""
        D = _deck()
        size = size or self.s["small"]
        highlight = set(highlight or [])
        marks = marks or {}
        lay = lay or self._grid_layout(w, header, rows, col_widths, size, highlight, marks, align, pad)
        for o in lay.get("orphans", []):       # 单元格最后一行只剩一个字：调列宽或改写
            self.widows.append({"page": self.n, "element": "表格单元格", "last_line": o})
        all_rows, widths, heights = lay["rows"], lay["widths"], [h + extra for h in lay["heights"]]
        total = sum(heights)
        gf = slide.shapes.add_table(len(all_rows), len(header), D._emu(x), D._emu(y), D._emu(w), D._emu(total))
        gf.name = name
        tbl = gf.table
        tbl_pr = tbl._tbl.tblPr
        for child in list(tbl_pr):
            tbl_pr.remove(child)
        etree.SubElement(tbl_pr, qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        tbl.first_row = False
        tbl.horz_banding = False
        for j, wj in enumerate(widths):
            tbl.columns[j].width = D._emu(wj)
        vivid = self.c.get("vivid", "FF3B30")
        heavy, light = 19050, 9525
        last = len(all_rows) - 1
        for i, r in enumerate(all_rows):
            tbl.rows[i].height = D._emu(heights[i])
            for j, val in enumerate(r):
                cell = tbl.cell(i, j)
                cell.margin_left = cell.margin_right = D._emu(lay["margin"])
                cell.margin_top = cell.margin_bottom = D._emu(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                txb = cell.text_frame._txBody
                for old in txb.findall(qn("a:p")):
                    txb.remove(old)
                hl = i > 0 and (i - 1) in highlight
                mk = marks.get((i - 1, j)) if i > 0 else None
                if self.framed:
                    color = self.c["primary"] if i == 0 else (self._accent if hl else self.c["text"])
                elif self.apple:
                    color = self.c["muted"] if i == 0 else (self._accent if hl else self.c["text"])
                else:
                    color = self.c["primary"] if hl else self.c["text"]
                if mk in ("key", "fill"):
                    color = vivid
                elif mk == "good":
                    color = self._accent
                p = self.P(str(val), size=size, bold=(i == 0 or hl or bool(mk)), color=color, align=lay["align"][j])
                txb.append(etree.fromstring(self._p_xml(p)))
                if self.framed:          # 每行下面一条细线，表头浅主色底
                    bt, bb, lc = 0, light, self.c["line"]
                elif self.apple:
                    bt, bb, lc = 0, light, self.c["line"]
                else:                    # 三线表
                    bt = heavy if i == 0 else (light if i == 1 else 0)
                    bb, lc = (heavy if i == last else 0), self.c["text"]
                fill = "<a:noFill/>"
                if self.framed and i == 0:
                    fill = f'<a:solidFill><a:srgbClr val="{self.c["accent_tint"]}"/></a:solidFill>'
                if mk == "fill":         # 浅红底：这一格是本页结论的依据
                    fill = f'<a:solidFill><a:srgbClr val="{self._tint_of(vivid, 0.88)}"/></a:solidFill>'
                elif mk == "good":       # 浅主色底：通过、正面的依据
                    fill = f'<a:solidFill><a:srgbClr val="{self._tint_of(self._accent, 0.86)}"/></a:solidFill>'

                def ln(tag, wdt):
                    if not wdt:
                        return f'<a:{tag} w="0"><a:noFill/></a:{tag}>'
                    return f'<a:{tag} w="{wdt}"><a:solidFill><a:srgbClr val="{lc}"/></a:solidFill></a:{tag}>'
                tcpr = cell._tc.get_or_add_tcPr()
                for child in list(tcpr):
                    tcpr.remove(child)
                frag = etree.fromstring(f'<x xmlns:a="{D.NS_A}">{ln("lnL", 0)}{ln("lnR", 0)}'
                                        f'{ln("lnT", bt)}{ln("lnB", bb)}{fill}</x>')
                for child in frag:
                    tcpr.append(child)
                self.pages[-1]["words"] += D.words(str(val))
        D.wrap_math_shape(gf._element)          # 单元格里有公式时同样要包一层
        return gf, total

    def grid(self, slide, x, y, w, header, rows, col_widths=None, size=None, highlight=None, marks=None,
             align=None, name="table"):
        """在 (x, y) 放一张宽 w 的表，返回下边 y。highlight：整行强调的行号；marks {(行, 列): "key" / "fill" / "good" / "bold"}：
        key 鲜艳红加粗、fill 浅红底加粗（这一格是本页结论的依据，多是否定、警示）、good 浅主色底加粗（通过、正面的依据）、
        bold 只加粗。行号从 0 起、不含表头。
        align：每列对齐，如 "llcc"；默认第一列和长文字列左对齐、短的数字居中。
        字号默认 dense 14 磅；行多、列多时给 size=12 或 13，页面空时往上加。"""
        _, h = self._grid(slide, x, y, w, header, rows, col_widths, size or self._ps(), highlight, marks, align,
                          pad=0.06, name=name)
        return self._used(y + h, x)

    # ------------------------------------------------------------ 条形和森林图
    def bars(self, slide, x, y, w, items, vmax=None, ref=None, ref_label=None, fmt="{:g}", size=None,
             label_w=None, row_h=None):
        """横向条形（原生形状，可编辑），比较几个数：items [(名称, 数值) 或 (名称, 数值, 色调)]。
        色调 "accent"（默认，主色）、"muted"（灰：对照、背景）、"key"（鲜艳红：本页结论的依据）或六位色号。
        ref 画一条参考竖线（随机期望、阈值），ref_label 写在线下。返回下边 y。"""
        D = _deck()
        size = size or self._ps()
        ea, latin = self.f["ea"], self.f["latin"]
        vals = [it[1] for it in items]
        if not vals:
            raise ValueError("bars() 的 items 是空的")
        if min(vals) < 0:
            raise ValueError('bars() 只画非负的数；有负值时用 plot(..., kind="barh")')
        vmax = vmax or max(max(vals), ref or 0) or 1
        th = self._line_h(size)
        row_h = row_h or th + 0.08
        if label_w is None:
            label_w = min(max(metrics.text_width(str(it[0]), size, ea, latin, False) for it in items) / 72 + 0.1,
                          w * 0.45)
        val_w = max(metrics.text_width(fmt.format(v), size, ea, latin, True) for v in vals) / 72 + 0.1
        bx = x + label_w + 0.1
        bw = max(w - label_w - 0.1 - val_w - 0.06, 0.4)
        for k, it in enumerate(items):
            col, tcol = self._tone(it[2] if len(it) > 2 else "accent")
            yy = y + k * row_h
            self.text(slide, x, yy + (row_h - th) / 2, label_w, th, [self.P(str(it[0]), size=size, align="r")],
                      name="body-barlabel")
            L = max(it[1] / vmax * bw, 0.02)
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, D._emu(bx), D._emu(yy + row_h * 0.2), D._emu(L),
                                         D._emu(row_h * 0.6))
            bar.name = "deco-bar"
            self._paint(bar, [(0, col, 100)])
            self.text(slide, bx + L + 0.06, yy + (row_h - th) / 2, val_w, th,
                      [self.P(fmt.format(it[1]), size=size, bold=True, color=tcol)], name="body-barvalue")
        end = y + len(items) * row_h
        if ref is not None:
            rx = bx + ref / vmax * bw
            self._seg(slide, rx, y - 0.03, rx, end + 0.03, self.c["muted"], weight=1.0, dash="dash", name="deco-ref")
            if ref_label:
                cs = self.s["caption"] + 1
                ch = self._line_h(cs)
                self.text(slide, rx - 0.8, end + 0.04, 1.6, ch,
                          [self.P(ref_label, size=cs, color=self.c["muted"], align="c")], name="caption-ref")
                end += ch + 0.04
        return self._used(end, x)

    def forest(self, slide, x, y, w, rows, xlim, ticks=None, ref=1.0, log=False, cols=None, col_w=None,
               label=None, ref_label=None, left_note=None, right_note=None, size=None, label_w=None, row_h=None):
        """森林图（原生形状，可编辑）：每行一个效应量和 95% 置信区间，右边可带数值列。返回下边 y。
        rows: [{"label": "C 核心", "est": 0.59, "lo": 0.40, "hi": 0.89, "vals": ["0.59 (0.40–0.89)", "0.010"],
                "tone": "text"（默认）/ "accent" / "muted" / "key", "bold": True, "shape": "diamond"（合并效应）}]
        xlim=(左, 右) 横轴范围，log=True 用对数轴（HR、OR）；ref 是无效线（HR = 1、AUC = 0.5）；
        cols 是右边数值列的列名；label 是行名那一列的列名；left_note / right_note 写在横轴下两端（「← 风险更低」）。"""
        size = size or self._ps()
        cs = self.s["caption"] + 1
        ea, latin = self.f["ea"], self.f["latin"]
        muted, line = self.c["muted"], self.c["line"]
        axis = self._tint_of(muted, 0.45)
        cols = cols or []
        th, ch = self._line_h(size), self._line_h(cs)
        row_h = row_h or th + 0.1
        if label_w is None:
            cands = [metrics.text_width(r["label"], size, ea, latin, r.get("bold", False)) for r in rows]
            if label:
                cands.append(metrics.text_width(label, cs, ea, latin, True))
            label_w = min(max(cands) / 72 + 0.12, w * 0.34)
        if cols and col_w is None:
            col_w = []
            for j, c in enumerate(cols):
                cand = [metrics.text_width(c, cs, ea, latin, True)] + \
                       [metrics.text_width(str(r["vals"][j]), size, ea, latin, r.get("bold", False))
                        for r in rows if r.get("vals")]
                col_w.append(max(cand) / 72 + 0.2)
        col_w = col_w or []
        px0 = x + label_w + 0.1
        plot_w = w - label_w - 0.1 - sum(col_w) - (0.15 if cols else 0)
        px1 = px0 + plot_w
        lo_lim, hi_lim = xlim
        if not rows:
            raise ValueError("forest() 的 rows 是空的")
        if log:
            nums = [v for r in rows for v in (r.get("est"), r.get("lo"), r.get("hi")) if v is not None]
            if lo_lim <= 0 or ref <= 0 or any(v <= 0 for v in nums):
                raise ValueError("forest(log=True) 用对数轴，xlim、ref 和每行的 est / lo / hi 都必须大于 0")
        if not lo_lim < hi_lim:
            raise ValueError(f"forest() 的 xlim={xlim!r} 要写成 (左, 右)，左边小于右边")
        outside = [f"ref={ref:g}"] if not lo_lim <= ref <= hi_lim else []
        outside += [f"{r['label']} 的 est={r['est']:g}" for r in rows
                    if r.get("est") is not None and not lo_lim <= r["est"] <= hi_lim]
        outside += [f"刻度 {t:g}" for t in ticks or [] if not lo_lim <= t <= hi_lim]
        if outside:
            raise ValueError(f"forest() 里这些值不在横轴范围 xlim={xlim!r} 里：{'、'.join(outside)}。把 xlim 放宽")

        def X(v):
            v = min(max(v, lo_lim), hi_lim)
            if log:
                return px0 + (math.log(v) - math.log(lo_lim)) / (math.log(hi_lim) - math.log(lo_lim)) * plot_w
            return px0 + (v - lo_lim) / (hi_lim - lo_lim) * plot_w

        if label:
            self.text(slide, x, y, label_w, ch, [self.P(label, size=cs, color=muted, bold=True)], name="caption-fh")
        if ref_label:                    # 无效线的说明写在线的正上方；线靠左时往右让，不压行名一栏的表头
            tw = metrics.text_width(ref_label, cs, ea, latin, False) / 72 + 0.1
            lab_end = x + (metrics.text_width(label, cs, ea, latin, True) / 72 + 0.15 if label else 0)
            left = max(min(X(ref) - tw / 2, px1 + 0.1 - tw), lab_end)
            self.text(slide, left, y, tw, ch, [self.P(ref_label, size=cs, color=muted, align="c")],
                      name="caption-fref")
        cx = px1 + 0.15
        for c, wd in zip(cols, col_w):
            self.text(slide, cx, y, wd, ch, [self.P(c, size=cs, color=muted, bold=True, align="c")], name="caption-fc")
            cx += wd
        self.rule(slide, x, y + ch + 0.03, w, color=line, weight=0.75, name="deco-fhrule")
        yy = y + ch + 0.08
        y_first = yy
        for r in rows:
            col, tcol = self._tone(r.get("tone", "text"))
            yc = yy + row_h / 2
            bold = r.get("bold", False)
            self.text(slide, x, yc - th / 2, label_w, th, [self.P(r["label"], size=size, color=tcol, bold=bold)],
                      name="body-forestlabel")
            if r.get("lo") is not None and r.get("hi") is not None:
                mid = X(r["est"]) if r.get("est") is not None else (X(r["lo"]) + X(r["hi"])) / 2
                # 区间超出横轴范围时画到边上，那一头加箭头（森林图的惯例）
                self._seg(slide, mid, yc, X(r["lo"]), yc, col, weight=2.0, head=r["lo"] < lo_lim, name="deco-ci")
                self._seg(slide, mid, yc, X(r["hi"]), yc, col, weight=2.0, head=r["hi"] > hi_lim, name="deco-ci")
            if r.get("est") is not None:
                diamond = r.get("shape") == "diamond"
                self._dot(slide, X(r["est"]), yc, 0.2 if diamond else 0.14, col, "diamond" if diamond else "oval")
            cx = px1 + 0.15
            for v, wd in zip(r.get("vals") or [], col_w):
                self.text(slide, cx, yc - th / 2, wd, th, [self.P(str(v), size=size, color=tcol, bold=bold, align="c")],
                          name="body-forestvalue")
                cx += wd
            yy += row_h
        self._seg(slide, X(ref), y_first - 0.02, X(ref), yy + 0.04, muted, weight=1.0, dash="dash", name="deco-ref")
        self._seg(slide, px0, yy + 0.06, px1, yy + 0.06, axis, weight=1.0, name="deco-axis")
        xs = sorted(X(t) for t in ticks or [])
        tw = max(0.25, min([0.7] + [b - a - 0.02 for a, b in zip(xs, xs[1:])]))   # 刻度挨得近时标签窄一点，不互相压
        for t in ticks or []:
            self._seg(slide, X(t), yy + 0.06, X(t), yy + 0.12, axis, weight=1.0, name="deco-tick")
            self.text(slide, X(t) - tw / 2, yy + 0.13, tw, ch, [self.P(f"{t:g}", size=cs, color=muted, align="c")],
                      name="caption-tick")
        end = yy + 0.13 + (ch if ticks else 0)
        rx = X(ref)                    # 两端说明贴着无效线往两边写，图窄时可以伸到行名和数值列下面
        if left_note:
            self.text(slide, x, end, rx - 0.06 - x, ch, [self.P(left_note, size=cs, color=muted, align="r")],
                      name="caption-axl")
        if right_note:
            self.text(slide, rx + 0.06, end, x + w - rx - 0.06, ch, [self.P(right_note, size=cs, color=muted)],
                      name="caption-axr")
        if left_note or right_note:
            end += ch
        return self._used(end, x)

    # ------------------------------------------------------------ 图片和图表
    def picture(self, slide, path, x, y, w, h, marks=None, caption=None, alt=None):
        """图片按比例放进 (x, y, w, h) 的方框（居中），marks 在图上标重点（坐标是图内比例，见 mark()），
        caption 写在图下（灰色小字，写清每个点、每条线是什么）。alt 是替代文字，不给时用 caption。返回下边 y。"""
        cap = self.P(caption, size=self.s["caption"] + 1, color=self.c["muted"]) if caption else None
        cap_h = self.measure([cap], w) + 0.06 if cap else 0
        rect = self._image(slide, path, x, y, w, h - cap_h, alt=alt or caption)
        if marks:
            self.mark(slide, rect, marks)
        bottom = rect[1] + rect[3]
        if cap:
            self.text(slide, x, bottom + 0.06, w, cap_h - 0.06, [cap], name="caption")
            bottom += cap_h
        return self._used(bottom, x)

    def plot(self, slide, x, y, w, h, categories, series, kind="line", y_title=None, x_title=None, labels=False,
             log_y=False, highlight=None, number_format="General", y_range=None, caption=None):
        """原生图表放进 (x, y, w, h)，返回下边 y。画图的参数和 chart() 一样（kind、highlight、y_range…），
        只是没有右侧要点 points：解读用 para() 写在旁边。caption 是图下的灰色说明，高度算在 h 里面。"""
        cap = self.P(caption, size=self.s["caption"] + 1, color=self.c["muted"]) if caption else None
        cap_h = self.measure([cap], w) + 0.06 if cap else 0
        self._chart(slide, x, y, w, h - cap_h, categories, series, kind=kind, y_title=y_title, x_title=x_title,
                    labels=labels, log_y=log_y, highlight=highlight, number_format=number_format, y_range=y_range)
        if cap:
            self.text(slide, x, y + h - cap_h + 0.06, w, cap_h - 0.06, [cap], name="caption")
        return self._used(y + h, x)
