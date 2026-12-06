"""学术 / 课件 PPT 排版引擎：用 python-pptx 生成原生可编辑的 .pptx。

    from scholar_slides import Deck
    d = Deck("Power Flow Analysis", short="Power flow", lang="en", theme="navy", mode="talk")
    d.cover("…", subtitle="…", author="…")
    d.formula("Power injections couple every bus voltage", [r"S_i = P_i + jQ_i"])
    d.save("out.pptx")

lang="en" 时页面上自动生成的文字是英文（Outline、Figure 1、Source…），lang="zh" 时是中文。
中英文混排都可以：每个文字都同时写了西文字体和中文字体。

正文里可以写 **加粗**、==强调==（强调色）和 $行内公式$。公式用 LaTeX 写，
生成的是 Office 原生公式，在 PowerPoint 和 WPS 里都能双击编辑。

每页放不放得下由引擎按真实字宽估算，放不下会记进 layout.json 并在保存时打印，
**引擎不会自动缩小字号**——放不下就删字、拆页或换页型。
"""
from __future__ import annotations

import datetime
import io
import json
import os
import re
import sys
import uuid
from xml.sax.saxutils import escape

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from . import metrics
from .latex2omml import TexError, omml, wrap_math_shape
from .panels import Panels
from .themes import FONTS, LABELS, SIZES, THEME_ALIAS, THEMES, WORD_BUDGET

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
W, H = 13.333, 7.5            # 16:9 宽屏，英寸
ML = MR = 0.65                 # 左右页边距
TITLE_Y, TITLE_H = 0.42, 1.0
CY, CB = 1.6, 6.82             # 正文区上下边
CW = W - ML - MR
FOOT_Y = 7.02
SKILL_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ICON_DIR = os.path.join(SKILL_DIR, "assets", "icons")      # 自带的单色图标（Material Design Icons）

# 行内标记。开头的记号后面、结尾的记号前面不能是空格，所以「* p < 0.05, ** p < 0.01」「from $12 to $8」
# 这类普通文字不会被当成斜体、粗体或公式；真要写一个字面的 * $ ! = 用反斜杠转义（\\*、\\$）。
_MATH = r"\$(?!\s)(?:\\.|[^$\\])+?(?<![\s\\])\$(?!\d)"
MATH_RE = re.compile("(" + _MATH + ")")
_INNER_RE = re.compile(r"(?P<esc>\\[*$!=])|(?P<math>" + _MATH + ")")
INLINE_RE = re.compile(r"(?P<esc>\\[*$!=])|(?P<math>" + _MATH + r")"
                       r"|\*\*\*(?!\s)(?P<bi>.+?)(?<!\s)\*\*\*"
                       r"|\*\*(?!\s)(?P<bold>.+?)(?<!\s)\*\*"
                       r"|!!(?!\s)(?P<vivid>.+?)(?<!\s)!!"
                       r"|==(?!\s)(?P<em>.+?)(?<!\s)=="
                       r"|(?<![*\w])\*(?![\s*])(?P<it>[^*]*?)(?<![\s*])\*(?![*\w])")
# 行内样式 → (颜色键, 粗体, 斜体)。颜色键 None 表示用段落颜色
STYLES = {"bold": (None, True, False), "it": (None, False, True), "bi": (None, True, True),
          "em": ("accent", True, False), "vivid": ("vivid", True, False)}


def segments(text):
    """把正文切成 (类型, 内容, 样式)：类型 t 文字 / m 公式；样式见 STYLES，None 是普通。
    **粗体**、*斜体*（只对西文）、***粗斜体***、==强调色==、!!鲜艳色重点!!；样式里可以夹 $公式$。"""
    out = []

    def emit(kind, val, style):
        if not val:
            return
        if kind == "t" and out and out[-1][0] == "t" and out[-1][2] == style:
            out[-1] = ("t", out[-1][1] + val, style)
        else:
            out.append((kind, val, style))

    def inner(s, style):                  # 样式里面只再认公式和转义
        pos = 0
        for m in _INNER_RE.finditer(s):
            emit("t", s[pos:m.start()], style)
            if m.group("esc"):
                emit("t", m.group("esc")[1], style)
            else:
                emit("m", m.group("math")[1:-1], style)
            pos = m.end()
        emit("t", s[pos:], style)

    text = text or ""
    pos = 0
    for m in INLINE_RE.finditer(text):
        emit("t", text[pos:m.start()], None)
        pos = m.end()
        if m.group("esc"):
            emit("t", m.group("esc")[1], None)
        elif m.group("math"):
            emit("m", m.group("math")[1:-1], None)
        else:
            for st in ("bi", "bold", "vivid", "em", "it"):
                if m.group(st) is not None:
                    inner(m.group(st), st)
                    break
    emit("t", text[pos:], None)
    return out


def visible(text, math="Xx"):
    """去掉行内标记后页面上看到的字；公式换成占位（默认两个字母）。量宽度、数词数、写替代文字时用。"""
    return "".join(val if kind == "t" else math for kind, val, _ in segments(text))


def words(text):
    """正文「词数」：英文单词各算 1，汉字每 2 个算 1，公式 $…$ 整个算 1。"""
    segs = segments(text)
    plain = " ".join(val for kind, val, _ in segs if kind == "t")
    return len(re.findall(r"[A-Za-z0-9][A-Za-z0-9'’\-.]*", plain)) + \
        len(metrics.CJK_RE.findall(plain)) / 2 + sum(1 for kind, _, _ in segs if kind == "m")


def _excel_fmt(fmt):
    """Python 的数字格式（".2f"、".1%"、",.0f"）换成 Excel 的（"0.00"、"0.0%"、"#,##0"）；本来就是 Excel 写法的原样返回。"""
    m = re.fullmatch(r"(,?)\.(\d+)([f%])", fmt or "")
    if not m:
        return fmt
    comma, n, kind = m.groups()
    base = ("#,##0" if comma else "0") + ("." + "0" * int(n) if int(n) else "")
    return base + ("%" if kind == "%" else "")


def _emu(x):
    return Emu(int(round(x * 914400)))


def _hex(color, what="颜色"):
    """颜色写成六位十六进制：接受 "8B0012"、"#8b0012"，别的写法报错（写进文件会让 PowerPoint 打不开）。"""
    c = str(color).strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", c):
        raise ValueError(f"{what} 写的 {color!r} 不是六位十六进制颜色，例如 8B0012")
    return c


def _say(msg):
    """打印一行。终端不是 UTF-8 编码时（Windows 的 cp936、cp1252）把打不出的字换成问号，不报错。"""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, "replace").decode(enc))


class Deck(Panels):
    def __init__(self, title, short=None, lang="en", theme="apple", mode="talk", font="classic",
                 custom_colors=None, style=None, card_tone=None, icons=None, photo_credits="notes", logo=None,
                 frame=None):
        """title: 整套标题；short: 页脚上显示的短标题；lang: en / zh（页面上自动生成的文字）；
        theme: apple（默认）/ apple-dark / navy / forest / mono；mode: talk 讲给人听 / read 发给人看；
        font: classic（Cambria 标题 + Arial 正文）/ sans / calibri / serif。
        custom_colors: 覆盖主题里的颜色，例如学校标准色 {"primary": "8B0012"}。
        card_tone: 苹果风卡片底色，hue 带本章色相的极浅色（默认）或 neutral 中性浅灰。
        style: paper（论文 / Beamer 风，navy 等主题的默认）或 apple（苹果风：标题上方章节小标签、
        浅灰圆角卡片、黑底章节页，apple / apple-dark 主题的默认）。
        icons: 提示条前加图标（易错点是警示三角，其他是灯泡），苹果风默认开。
        photo_credits: 照片署名放哪里。"notes"（默认，页面上不标出处）写进那一页的讲稿备注；
        "slide" 另外在最后加一页「Image credits」（课件要发给别人或公开放映时用，CC BY / BY-SA 要求署名）；
        "page" 印在照片页右下角。
        logo: 作者单位的 logo（透明底 PNG，四周不留白）。给路径，或 {"path": 彩色版, "white": 白色版,
        "pages": "all" / "cover"}。封面和结尾页放在右下角（照片和深色页上用白色版，没给就按形状自动生成），
        "all" 时内容页右上角再放一个小的（论文风放在页脚）。
        frame: 学术汇报的版式外框（theme="academic" 时自动启用）。套用单位或课题组模板时给
        {"background": 内容页背景图（模板的标题栏、logo 都在图里）, "title_box": (x, y, w, h) 标题写在哪（英寸）,
         "title_color": "FFFFFF", "content_top": 正文从多高开始, "cover_background": 封面背景图,
         "cover": {"title_box": …, "title_color": …, "align": "c"}}；用 scripts/template_frame.py 从模板里取。
        没有模板时画一条主色标题栏。外框模式下全篇一个主色，不按章换色，默认不出章节过渡页。"""
        self.title = title
        self.short = short or title
        self.lang = lang
        theme = THEME_ALIAS.get(theme, theme)
        for what, val, known in (("lang", lang, LABELS), ("theme", theme, THEMES), ("mode", mode, SIZES),
                                 ("font", font, FONTS)):
            if val not in known:
                raise ValueError(f"{what}={val!r} 不认识，可以用：{'、'.join(sorted(known))}")
        self.L = LABELS[lang]
        self.c = dict(THEMES[theme])
        if custom_colors:                # 颜色可以带 #、可以小写，统一成六位大写；写错的直接报出来

            def norm(v, key):
                if isinstance(v, str):
                    return _hex(v, f"custom_colors[{key!r}]")
                return type(v)(norm(x, key) for x in v) if isinstance(v, (list, tuple)) else v
            self.c.update({k: (v if k == "style" else norm(v, k)) for k, v in custom_colors.items()})
        self.style = style or self.c.get("style", "paper")
        if frame and self.style != "frame":
            self.style = "frame"
        self.framed = self.style == "frame"
        self.apple = self.style in ("apple", "frame")      # 卡片、提示条这些组件两种风格共用
        self.card_tone = card_tone or "hue"
        if self.apple and font == "classic":
            font = "apple"
        self.f = FONTS[font]
        self.mode = mode
        self.s = dict(SIZES[mode])
        if self.style == "apple":      # 苹果风：标题更大，章节页和封面用超大字
            self.s["title"] += 4
            self.s["cover"] += 12
            self.s["section"] += 8
        self.fspec = self._frame_spec(frame) if self.framed else None   # 外框设置（不能叫 self.frame：那是画细线框的方法）
        self.cy = self.fspec["content_top"] if self.framed else (1.95 if self.apple else CY)
        self.cw = CW
        self.cb = CB
        self.icons = (self.style == "apple") if icons is None else icons   # 学术外框不加装饰图标
        self._pending_aside = None
        self.photo_credits = photo_credits
        self.logo = self._logo_spec(logo)
        self._credit_notes = {}          # 页码 → 这一页照片的署名（写进讲稿备注）
        self._all_credits = []           # 全部署名，给 image_credits() 用
        self.pal = {"accent": self.c["accent"], "primary": self.c["primary"], "muted": self.c["muted"]}
        self.part = 0
        self.prs = Presentation()
        self.prs.slide_width = _emu(W)
        self.prs.slide_height = _emu(H)
        self._set_theme_fonts()
        self.section_name = ""
        self.outline = []
        self._outline_items = []
        self.author = ""
        self.fig_no = 0
        self.eq_no = 0
        self.log = []            # 排版估算记录
        self.widows = []         # 标题最后一行只剩一两个字
        self.pages = []          # 每页的页型和正文字数
        self._low = None         # 自由排版页（page()）放到的最低处

    # ------------------------------------------------------------ 基础设施
    def _set_theme_fonts(self):
        """把主题里的标题/正文字体（含中文 ea 字体）填上，避免 WPS 自己挑默认中文字体。"""
        # 幻灯片母版和备注母版各有一个主题，两个都要填（WPS 体检会查备注页的主题）
        parts = [p for p in self.prs.part.package.iter_parts()
                 if re.match(r"/ppt/theme/theme\d+\.xml$", str(p.partname))]
        for part in parts:
            xml = part.blob.decode("utf-8")
            for tag, ea, latin in (("majorFont", self.f["title_ea"], self.f["title_latin"]),
                                   ("minorFont", self.f["ea"], self.f["latin"])):
                xml = re.sub(rf"(<a:{tag}>\s*<a:latin typeface=\")[^\"]*(\")", rf"\g<1>{latin}\2", xml)
                xml = re.sub(rf"(<a:{tag}>.*?<a:ea typeface=\")[^\"]*(\")", rf"\g<1>{ea}\2", xml, flags=re.S)
            if hasattr(part, "_element"):      # 备注母版的主题是 XmlPart，保存时从元素树重新生成
                part._element = etree.fromstring(xml.encode("utf-8"))
            else:
                part._blob = xml.encode("utf-8")

    def _new_slide(self, kind, dark=False):
        self._close_page()               # 上一页是自由排版页时，查有没有超出正文区
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.cw = CW                     # 正文宽度：每页从整宽开始，aside() 会让出右侧一栏
        self.cb = CB                     # 正文区下边：结论条会往上让
        if self.framed:                  # 学术外框：内容页铺模板背景（标题栏、logo），不出深色页
            img = self.fspec.get("cover_background") if kind == "cover" else self.fspec.get("background")
            if img:
                self._bg_image(slide, img)
            self.pages.append({"kind": kind, "words": 0})
            return slide
        color = self.c.get("section_bg", self.c["primary"]) if dark else self.c.get("bg")
        if color:
            bg = slide.background.fill
            bg.solid()
            bg.fore_color.rgb = RGBColor.from_string(color)
        self.pages.append({"kind": kind, "words": 0})
        return slide

    @property
    def n(self):
        return len(self.prs.slides)

    def _note(self, slide, notes):
        if notes:
            slide.notes_slide.notes_text_frame.text = notes

    def _record(self, name, need, have):
        if need > have + 0.02:
            self.log.append({"page": self.n, "element": name, "need_in": round(need, 2),
                             "have_in": round(have, 2)})

    # ------------------------------------------------------------ 文字
    def P(self, text="", size=None, color=None, bold=False, align="l", bullet=None, lvl=0,
          after=0, spacing=1.0, math=None, math_align="center", font=None, italic=False, tight=False,
          label=None):
        """一个段落的描述。math 给 LaTeX 字符串时整段是一个独立公式。italic 只对西文生效。
        label=(文字, 颜色)：段首一个加粗彩色标签（流程图里的「保留 / 修正 / 未解决」）。"""
        return dict(text=text, size=size or self.s["body"], color=color or self.c["text"],
                    bold=bold, align=align, bullet=bullet, lvl=lvl, after=after, spacing=spacing,
                    math=math, math_align=math_align, font=font, italic=italic, tight=tight, label=label)

    def _segs(self, text):
        """正文切成 (类型, 内容, 样式)，见模块里的 segments()。"""
        return segments(text)

    def _style_color(self, style, default):
        key = STYLES.get(style, (None,))[0]
        if key == "accent":
            return self._accent
        if key == "vivid":
            return self.c.get("vivid", "FF3B30")
        return default

    @property
    def _palette(self):
        """公式里 \\hl{…} 和 \\key{…} 用的颜色。"""
        return {**self.pal, "accent": self._accent, "vivid": self.c.get("vivid", "FF3B30")}

    def _fonts(self, p):
        if p.get("font") == "title":
            return self.f["title_ea"], self.f["title_latin"]
        if p.get("font") == "sub":
            return self.f.get("sub_ea", self.f["ea"]), self.f.get("sub_latin", self.f["latin"])
        return self.f["ea"], self.f["latin"]

    def Sub(self, text, size=None, color=None, **kw):
        """解释性副标题：圆润字体（Calibri / 等线）、西文斜体，比同级正文大 1 磅（Calibri 的字身偏小）。
        封面、章节页、结尾页的副标题，目录里每章的说明，内容页标题下的引导句都用它。"""
        return self.P(text, size=(size or self.s["sub"]) + 1, color=color or self.c["text"], font="sub",
                      italic=True, **kw)

    def _indent(self, p):
        if p["bullet"] in ("•", "num"):
            return 0.32 + 0.35 * p["lvl"], -0.32
        if p["bullet"] == "–":
            return 0.32 + 0.35 * p["lvl"], -0.25
        if p["bullet"] == "hang":        # 参考文献的悬挂缩进
            return 0.42, -0.42
        return 0.0, 0.0

    def _rpr(self, size, color, bold, ea, latin, text, italic=False, spc=0):
        cjk = bool(metrics.CJK_RE.search(text))
        lang = 'lang="zh-CN" altLang="en-US"' if cjk else 'lang="en-US"'
        it = 1 if italic and not cjk else 0          # 中文不用斜体
        sp = f' spc="{int(spc)}"' if spc and not cjk else ""   # 大标题收紧字距（中文不收）
        return (f'<a:rPr {lang} sz="{int(round(size * 100))}" b="{1 if bold else 0}" i="{it}"{sp} dirty="0">'
                f'<a:solidFill><a:srgbClr val="{_hex(color)}"/></a:solidFill>'
                f'<a:latin typeface="{escape(latin)}"/><a:ea typeface="{escape(ea)}"/>'
                f'<a:cs typeface="{escape(latin)}"/></a:rPr>')

    def _p_xml(self, p):
        ea, latin = self._fonts(p)
        marL, indent = self._indent(p)
        algn = {"l": "l", "c": "ctr", "r": "r", "j": "just"}[p["align"]]
        ppr = (f'<a:pPr marL="{int(marL * 914400)}" indent="{int(indent * 914400)}" algn="{algn}" '
               f'eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
               f'<a:lnSpc><a:spcPct val="{int(p["spacing"] * 100000)}"/></a:lnSpc>'
               f'<a:spcBef><a:spcPts val="0"/></a:spcBef>'
               f'<a:spcAft><a:spcPts val="{int(p["after"] * 100)}"/></a:spcAft>')
        if p["bullet"] in ("•", "–"):
            bc = self.c["muted"]
            ppr += (f'<a:buClr><a:srgbClr val="{bc}"/></a:buClr><a:buSzPct val="100000"/>'
                    f'<a:buFont typeface="Arial"/><a:buChar char="{p["bullet"]}"/>')
        elif p["bullet"] == "num":
            ppr += (f'<a:buClr><a:srgbClr val="{self.c["muted"]}"/></a:buClr>'
                    f'<a:buFont typeface="{self.f["latin"]}"/><a:buAutoNum type="arabicPeriod"/>')
        else:
            ppr += "<a:buNone/>"
        ppr += "</a:pPr>"
        runs = []
        if p["math"]:
            x = omml(p["math"], display=True, size_pt=p["size"], color=p["color"],
                     align=p["math_align"], ea_font=ea, palette=self._palette)[0]
            runs.append(x)
        else:
            if p.get("label"):
                lt, lc = p["label"]
                runs.append(f'<a:r>{self._rpr(p["size"], lc, True, ea, latin, lt)}<a:t>{escape(lt)}</a:t></a:r>'
                            f'<a:r>{self._rpr(p["size"], p["color"], False, ea, latin, " ")}<a:t>{self.L["gap"] if metrics.CJK_RE.search(lt) else " "}</a:t></a:r>')
            for seg in self._segs(p["text"]):
                if seg[0] == "m":
                    runs.append(omml(seg[1], display=False, size_pt=p["size"],
                                     color=self._style_color(seg[2], p["color"]),
                                     ea_font=ea, palette=self._palette)[0])
                    continue
                txt, style = seg[1], seg[2]
                color = self._style_color(style, p["color"])
                bold = p["bold"] or STYLES.get(style, (None, False, False))[1]
                ital = STYLES.get(style, (None, False, False))[2] or p.get("italic")
                for k, line in enumerate(txt.split("\n")):
                    if k:
                        runs.append(f'<a:br>{self._rpr(p["size"], color, bold, ea, latin, "")}</a:br>')
                    if line:
                        runs.append(f'<a:r>{self._rpr(p["size"], color, bold, ea, latin, line, ital, -2 * p["size"] if p.get("tight") else 0)}'
                                    f'<a:t>{escape(line)}</a:t></a:r>')
        end = (f'<a:endParaRPr lang="zh-CN" sz="{int(round(p["size"] * 100))}" dirty="0">'
               f'<a:latin typeface="{escape(latin)}"/><a:ea typeface="{escape(ea)}"/></a:endParaRPr>')
        return f'<a:p xmlns:a="{NS_A}">{ppr}{"".join(runs)}{end}</a:p>'

    def measure(self, paras, width):
        """一组段落占多高（英寸）。width 是文本框宽度（英寸）。"""
        total = 0.0
        for k, p in enumerate(paras):
            ea, latin = self._fonts(p)
            has_cjk = bool(metrics.CJK_RE.search(p["text"] or ""))
            base = metrics.line_height(p["size"], p["spacing"], latin)
            if has_cjk:
                base = max(base, metrics.line_height(p["size"], p["spacing"], ea))
            marL, indent = self._indent(p)
            avail = (width - marL) * 72
            if p["math"]:
                _, _, _, h_em = omml(p["math"], size_pt=p["size"])
                h = max(base, h_em * p["size"])
            else:
                toks = []
                if p.get("label"):
                    lt = p["label"][0] + (self.L["gap"] if metrics.CJK_RE.search(p["label"][0]) else " ")
                    for s, w, _ in metrics.tokens_of(lt, p["size"], ea, latin, True):
                        toks.append((s, w, None))
                for seg in self._segs(p["text"]):
                    if seg[0] == "m":
                        _, _, w_em, h_em = omml(seg[1], display=False, size_pt=p["size"])
                        toks.append(("∎", w_em * p["size"], max(base, h_em * p["size"])))
                    else:
                        bold = p["bold"] or STYLES.get(seg[2], (None, False, False))[1]
                        for s, w, _ in metrics.tokens_of(seg[1], p["size"], ea, latin, bold):
                            toks.append((s, w, None))
                lines = metrics.wrap(toks, avail, base)
                h = sum(line[2] for line in lines)
            total += h + (p["after"] if k < len(paras) - 1 else 0)
        return total / 72 + 0.06   # 上下内边距

    def _widow(self, p, width):
        """标题最后一行只剩一两个汉字或一个英文单词时返回那一行。"""
        ea, latin = self._fonts(p)
        toks = [(t, wd, None) for t, wd, _ in           # 公式按一个短词估算
                metrics.tokens_of(visible(p["text"]), p["size"], ea, latin, p["bold"])]
        lines = metrics.wrap(toks, width * 72, 1)
        if len(lines) < 2:
            return None
        last = lines[-1][0].strip()
        n = len(metrics.CJK_RE.findall(last)) / 2 + len(re.findall(r"[A-Za-z0-9][A-Za-z0-9.,'’\-]*", last))
        return last if n <= 1 else None

    def _orphan(self, p, width):
        """正文、表格单元格的最后一行只剩一个汉字（「交付」折成「交 / 付」）时返回那一行。"""
        if p.get("math") or not metrics.CJK_RE.search(p["text"] or ""):
            return None
        ea, latin = self._fonts(p)
        plain = visible(p["text"])
        marL, _ = self._indent(p)
        toks = [(t, wd, None) for t, wd, _ in metrics.tokens_of(plain, p["size"], ea, latin, p["bold"])]
        lines = metrics.wrap(toks, (width - marL) * 72, 1)
        if len(lines) < 2:
            return None
        last = lines[-1][0].strip()
        core = re.sub(r"[\s，。、；：！？）」』”’,.;:!?)%]", "", last)
        if len(core) == 1 and metrics.CJK_RE.match(core):
            return last
        return last if re.fullmatch(r"[A-Za-z0-9]{1,2}", core) else None     # 「…DRA、/ E」：一两个字母或数字落单

    def text(self, slide, x, y, w, h, paras, name="body", anchor="t", fit=None):
        """放一个文本框。fit=True 时按内容高度缩小文本框（不缩字号）。返回 (形状, 实际高)。"""
        paras = list(paras) or [self.P("")]          # 没有段落的文本框是无效的 XML
        need = self.measure(paras, w)
        short_cover = (self.pages and self.pages[-1]["kind"] == "cover"
                       and len(re.findall(r"[A-Za-z0-9]+|[一-鿿]{2}", paras[0]["text"] or "")) <= 4)
        if name in ("title", "statement", "heading") and paras and not paras[0]["math"] and not short_cover:
            last = self._widow(paras[0], w)      # 封面上四个词以内的短标题用超大字号，折成两行是正常的
            if last:
                self.widows.append({"page": self.n, "element": name, "last_line": last})
        if not name.startswith(("title", "deco", "footer", "pagenum", "eyebrow")):
            for q in paras:                  # 正文最后一行只剩一个字：改写或调宽度
                last = self._orphan(q, w)
                if last:
                    self.widows.append({"page": self.n, "element": name, "last_line": last})
        for q in paras:                      # 公式不会折行：比文本框宽就记下来
            widths = []
            if q.get("math"):
                widths.append(omml(q["math"], size_pt=q["size"])[2] * q["size"] / 72)
            elif "$" in (q["text"] or ""):
                widths += [omml(val, display=False, size_pt=q["size"])[2] * q["size"] / 72
                           for kind, val, _ in segments(q["text"]) if kind == "m"]
            if widths and max(widths) > w * 1.1 + 0.05:
                self.log.append({"page": self.n, "element": name, "need_in": round(max(widths), 2),
                                 "have_in": round(w, 2), "dim": "w"})
        if fit:
            h = need
        self._record(name, need, h)
        shp = slide.shapes.add_textbox(_emu(x), _emu(y), _emu(w), _emu(h))
        shp.name = name
        tf = shp.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        for side in ("margin_left", "margin_right"):
            setattr(tf, side, 0)
        tf.margin_top = tf.margin_bottom = _emu(0.03)
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        body = tf._txBody
        for old in body.findall(qn("a:p")):
            body.remove(old)
        for p in paras:
            body.append(etree.fromstring(self._p_xml(p)))
        wrap_math_shape(shp._element)          # 有公式时按 PowerPoint 的结构包一层，WPS 才显示
        if name.startswith(("body", "point", "lead", "note", "boxtext", "cell", "where", "explain")):
            self.pages[-1]["words"] += sum(words(q["text"]) for q in paras)
        return shp, h

    def card(self, slide, x, y, w, h, fill=None, name="card"):
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, _emu(x), _emu(y), _emu(w), _emu(h))
        shp.name = name
        r = 0.2 if self.apple else 0.12               # 圆角半径（英寸）
        shp.adjustments[0] = min(0.5, r / max(min(w, h), 0.1))
        shp.fill.solid()
        if not fill and self.card_tone == "hue" and self._art_on and "card_tint" in self.c:
            fill = self.c["card_tint"][self._hi]
        shp.fill.fore_color.rgb = RGBColor.from_string(fill or self.c["tint"])
        shp.line.fill.background()
        shp.shadow.inherit = False
        shp.text_frame.text = ""
        return shp

    # ------------------------------------------------------------ 页面骨架
    def rule(self, slide, x, y, w, color=None, weight=0.75, name="deco-rule"):
        """一条细横线：栏目线、脚注线。不要放在标题下面当装饰。"""
        ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, _emu(x), _emu(y), _emu(x + w), _emu(y))
        ln.name = name
        ln.line.color.rgb = RGBColor.from_string(color or self.c["line"])
        ln.line.width = Pt(weight)
        style = ln._element.find(qn("p:style"))      # 去掉主题样式：否则会带上阴影，细线看起来像模糊的粗条
        if style is not None:
            ln._element.remove(style)
        return ln

    def frame(self, slide, x, y, w, h, color=None, weight=1.0, name="deco-frame"):
        """不填色的细线方框，用来框住推导的最终结果。"""
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _emu(x), _emu(y), _emu(w), _emu(h))
        shp.name = name
        shp.fill.background()
        shp.line.color.rgb = RGBColor.from_string(color or self.c["primary"])
        shp.line.width = Pt(weight)
        shp.shadow.inherit = False
        return shp

    # ------------------------------------------------------------ 装饰层（苹果风）
    @property
    def _art_on(self):
        return self.apple and "art" in self.c

    @property
    def hue(self):
        """当前章节的色相：(深色, 亮色, 极浅底色)。每章换一个，四个循环。"""
        arts = self.c.get("art") or [(self.c["accent"], self.c["accent"], self.c["tint"])]
        return arts[(self.part - 1) % len(arts)] if self.part > 0 else arts[0]

    @property
    def _accent(self):
        """强调色：苹果风跟着本章色相走（标签、==强调==、\\hl、表格重点行），其他风格用主题强调色。"""
        return self.hue[0] if self._art_on else self.c["accent"]

    @property
    def _hi(self):
        """当前章节色相的序号。"""
        n = len(self.c.get("art") or [0])
        return (self.part - 1) % n if self.part > 0 else 0

    def _paint(self, shp, stops=None, angle=45, line=None):
        """stops: [(位置 0–100, 颜色, 不透明度 0–100)]，一个就是纯色；line: (颜色, 不透明度, 线宽磅)。"""
        el = shp._element
        sp = el.spPr
        for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:ln", "a:effectLst"):
            for c in sp.findall(qn(tag)):
                sp.remove(c)
        st = el.find(qn("p:style"))
        if st is not None:
            el.remove(st)
        clr = lambda c, a: f'<a:srgbClr val="{_hex(c)}"><a:alpha val="{int(a * 1000)}"/></a:srgbClr>'
        if not stops:
            fill = "<a:noFill/>"
        elif len(stops) == 1:
            fill = f"<a:solidFill>{clr(stops[0][1], stops[0][2])}</a:solidFill>"
        else:
            gs = "".join(f'<a:gs pos="{int(p * 1000)}">{clr(c, a)}</a:gs>' for p, c, a in stops)
            fill = (f'<a:gradFill rotWithShape="1"><a:gsLst>{gs}</a:gsLst>'
                    f'<a:lin ang="{int(angle * 60000)}" scaled="0"/></a:gradFill>')
        ln = (f'<a:ln w="{int(line[2] * 12700)}"><a:solidFill>{clr(line[0], line[1])}</a:solidFill></a:ln>'
              if line else '<a:ln><a:noFill/></a:ln>')
        frag = etree.fromstring(f'<x xmlns:a="{NS_A}">{fill}{ln}<a:effectLst/></x>')
        anchor = sp.find(qn("a:prstGeom"))
        for c in reversed(list(frag)):
            anchor.addnext(c)

    def _scrim(self, slide, x, y, w, h, stops, angle=0):
        """照片上的半透明压暗层，让白字看得清。stops 同 _paint。"""
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _emu(x), _emu(y), _emu(w), _emu(h))
        shp.name = "deco-scrim"
        self._paint(shp, stops, angle)
        return shp

    def _band(self, slide, h):
        """标题区底带：本章色相的浅色，从左到右渐淡，下边缘清晰。"""
        if not self._art_on or "band" not in self.c:
            return
        c = self.c["band"][self._hi]
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, _emu(W), _emu(h))
        shp.name = "deco-band"
        self._paint(shp, [(0, c, 100), (70, c, 55), (100, c, 25)], angle=0)

    # ------------------------------------------------------------ 单位 logo
    @staticmethod
    def _logo_spec(logo):
        if not logo:
            return None
        spec = {"path": logo} if isinstance(logo, str) else dict(logo)
        spec.setdefault("white", None)
        spec.setdefault("pages", "all")
        if not os.path.exists(spec["path"]):
            raise FileNotFoundError(f"找不到 logo：{spec['path']}")
        return spec

    def _logo_file(self, white=False):
        """彩色版直接用；白色版没给时按 logo 的形状生成（单色或简单的 logo 放在深色照片上用）。"""
        if not white:
            return self.logo["path"]
        if self.logo.get("white"):
            return self.logo["white"]
        if not hasattr(self, "_white_logo"):
            from PIL import Image
            with Image.open(self.logo["path"]) as im:
                rgba = im.convert("RGBA")
            alpha = rgba.getchannel("A")
            if alpha.getextrema()[0] > 250:      # 没有透明底：把白底当成透明，越深的地方越不透明
                from PIL import ImageOps
                alpha = ImageOps.autocontrast(ImageOps.invert(rgba.convert("L")))
            wl = Image.new("RGBA", alpha.size, (255, 255, 255, 255))
            wl.putalpha(alpha)
            buf = io.BytesIO()
            wl.save(buf, "PNG")
            self._white_logo = buf.getvalue()
        return io.BytesIO(self._white_logo)

    def _place_logo(self, slide, x_right, y, h, white=False):
        """按高度放 logo，右边缘对齐 x_right。返回 logo 的宽度。"""
        if not hasattr(self, "_logo_aspect"):
            from PIL import Image
            with Image.open(self.logo["path"]) as im:
                self._logo_aspect = im.size[0] / im.size[1]
        w = h * self._logo_aspect
        pic = slide.shapes.add_picture(self._logo_file(white), _emu(x_right - w), _emu(y), _emu(w), _emu(h))
        pic.name = "logo"
        return w

    @property
    def _logo_on_pages(self):
        return bool(self.logo) and self.logo.get("pages", "all") == "all"

    # ------------------------------------------------------------ 学术外框、结论条、图上标注
    def _frame_spec(self, frame):
        fr = dict(frame or {})
        fr.setdefault("background", None)        # 内容页背景图：模板的标题栏、logo 都在图里
        fr.setdefault("cover_background", None)
        fr.setdefault("title_box", (ML, 0.0, CW, 0.72))
        fr.setdefault("title_color", "FFFFFF")
        fr.setdefault("title_size", None)         # 默认用字号表里的标题字号
        fr.setdefault("content_top", 0.98)
        fr.setdefault("bar", None if fr["background"] else self.c["accent"])   # 没有模板时画一条主色标题栏
        cov = dict(fr.get("cover") or {})
        cov.setdefault("title_box", None)
        cov.setdefault("title_color", self.c["primary"])
        cov.setdefault("align", "l")
        fr["cover"] = cov
        for k in ("background", "cover_background"):
            if fr[k] and not os.path.exists(fr[k]):
                raise FileNotFoundError(f"找不到模板背景图：{fr[k]}")
            if fr[k]:
                from PIL import Image
                with Image.open(fr[k]) as im:
                    iw, ih = im.size
                if abs(iw / ih - W / H) > 0.03:
                    raise ValueError(f"模板背景图 {os.path.basename(fr[k])} 是 {iw}×{ih}（宽高比 {iw / ih:.2f}），"
                                     f"引擎的页面是 16:9（{W / H:.2f}），直接用会被拉宽。"
                                     "模板是 4:3 时，先在 PowerPoint 里把模板改成 16:9（设计 → 幻灯片大小），再取背景图。")
        return fr

    def _bg_image(self, slide, path):
        """把图片设成这一页的背景（拉伸铺满），和模板里背景图的做法一样，不占形状层。"""
        _, rid = slide.part.get_or_add_image_part(path)
        csld = slide._element.find(qn("p:cSld"))
        old = csld.find(qn("p:bg"))
        if old is not None:
            csld.remove(old)
        csld.insert(0, etree.fromstring(
            f'<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{NS_A}" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:bgPr>'
            f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}"/><a:srcRect/><a:stretch><a:fillRect/>'
            f'</a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>'))

    @staticmethod
    def _tint_of(hexcol, k):
        """颜色往白色混 k（0–1），做浅底色。"""
        rgb = [int(hexcol[i:i + 2], 16) for i in (0, 2, 4)]
        return "%02X%02X%02X" % tuple(round(c + (255 - c) * k) for c in rgb)

    def _takeaway(self, slide, takeaway):
        """底部结论条：一句话说清这一页的结论。主色底白字；{"text": …, "tone": "warn"} 用红底（否定、警示的结论）。"""
        tone = takeaway.get("tone") if isinstance(takeaway, dict) else None
        text = takeaway["text"] if isinstance(takeaway, dict) else takeaway
        text = re.sub(r"!!(.+?)!!|==(.+?)==", lambda m: m.group(1) or m.group(2), text)   # 条上是白字，去掉彩色标记
        fill = self.c.get("vivid", "FF3B30") if tone in ("warn", "neg") else self._accent
        p = self.P(text, size=self.s["sub"] + 1, bold=True, color="FFFFFF", align="c")
        need = self.measure([p], CW - 0.6)
        top = CB - need - 0.2
        self.card(slide, ML, top, CW, need + 0.2, fill=fill, name="card-takeaway")
        self.text(slide, ML + 0.3, top + 0.1, CW - 0.6, need, [p], name="body-takeaway", anchor="m")
        self.cb = top - 0.16
        self.pages[-1]["takeaway"] = text

    def mark(self, slide, rect, marks):
        """在图片上标重点（原生形状，可以在 PowerPoint 里拖动修改）。rect=(x, y, w, h) 是图片在页面上的位置（英寸），
        每个标注的坐标是图片内的比例（0–1，左上角是 (0, 0)）：
          {"box": (x0, y0, x1, y1), "label": "文字", "at": "top" / "bottom" / "left" / "right"}   方框
          {"oval": (x0, y0, x1, y1), …}                                                             椭圆
          {"arrow": ((x0, y0), (x1, y1)), "label": "文字", "at": …}                                  箭头，文字写在箭尾
          {"text": (x, y), "label": "文字"}                                                         只写字
        颜色默认鲜艳红，可以给 "color"。"""
        x, y, w, h = rect
        X = lambda u: x + u * w
        Y = lambda v: y + v * h
        for m in marks:
            col = m.get("color", self.c.get("vivid", "FF3B30"))
            lab = m.get("label")
            if "box" in m or "oval" in m:
                x0, y0, x1, y1 = m.get("box") or m.get("oval")
                shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE if "box" in m else MSO_SHAPE.OVAL,
                                             _emu(X(x0)), _emu(Y(y0)), _emu((x1 - x0) * w), _emu((y1 - y0) * h))
                shp.name = "deco-mark"
                self._paint(shp, None, line=(col, 100, 2.25))
                if lab:
                    self._mark_label(slide, lab, col, (X(x0), Y(y0), X(x1), Y(y1)), m.get("at", "top"))
            elif "arrow" in m:
                (ax, ay), (bx, by) = m["arrow"]
                ln = self.rule(slide, X(ax), Y(ay), 0.01, color=col, weight=2.25, name="deco-mark")
                ln.begin_x, ln.begin_y, ln.end_x, ln.end_y = _emu(X(ax)), _emu(Y(ay)), _emu(X(bx)), _emu(Y(by))
                tail = etree.SubElement(ln.line._get_or_add_ln(), qn("a:tailEnd"))
                tail.set("type", "triangle")
                tail.set("w", "med")
                tail.set("len", "med")
                if lab:
                    at = m.get("at", "left" if bx >= ax else "right")
                    self._mark_label(slide, lab, col, (X(ax), Y(ay), X(ax), Y(ay)), at)
            elif "text" in m and lab:
                tx, ty = m["text"]
                self._mark_label(slide, lab, col, (X(tx), Y(ty), X(tx), Y(ty)), m.get("at", "center"))

    def _mark_label(self, slide, text, col, box, at):
        p = self.P(text, size=self.s["small"], bold=True, color=col)
        tw = min(metrics.text_width(re.sub(r"[*=!$]", "", text), p["size"], self.f["ea"], self.f["latin"], True) / 72
                 + 0.16, 3.8)
        th = self.measure([p], tw)
        l, t, r, b = box
        cx, cy = (l + r) / 2, (t + b) / 2
        pos = {"top": (cx - tw / 2, t - th - 0.04), "bottom": (cx - tw / 2, b + 0.04),
               "left": (l - tw - 0.06, cy - th / 2), "right": (r + 0.06, cy - th / 2),
               "center": (cx - tw / 2, cy - th / 2)}[at]
        shp, _ = self.text(slide, pos[0], pos[1], tw, th, [p], name="deco-marklabel")
        self._paint(shp, [(0, "FFFFFF", 82)])          # 半透明白底，压在图上也看得清

    # ------------------------------------------------------------ 照片和图标
    @staticmethod
    def _photo_spec(photo):
        """photo 可以是路径，也可以是 {"path", "credit", "focus": (x, y), "layout": "full" / "right"}。"""
        if not photo:
            return None
        spec = {"path": photo} if isinstance(photo, str) else dict(photo)
        spec.setdefault("focus", (0.5, 0.5))
        spec.setdefault("credit", None)
        spec.setdefault("layout", "full")
        if not os.path.exists(spec["path"]):
            raise FileNotFoundError(f"找不到照片：{spec['path']}")
        return spec

    def _picture(self, slide, path, x, y, w, h, focus=(0.5, 0.5), name="photo", radius=0.0):
        """照片铺满方框（裁掉多出的部分，不变形）；focus 是要保住的位置（0–1）。radius 给圆角半径（英寸）。"""
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
        pic = slide.shapes.add_picture(path, _emu(x), _emu(y), _emu(w), _emu(h))
        pic.name = name
        if iw / ih > w / h:          # 照片更宽：左右裁
            cut = 1 - (w / h) / (iw / ih)
            left = min(max(focus[0] - (1 - cut) / 2, 0), cut)
            pic.crop_left, pic.crop_right = left, cut - left
        else:                        # 照片更高：上下裁
            cut = 1 - (iw / ih) / (w / h)
            top = min(max(focus[1] - (1 - cut) / 2, 0), cut)
            pic.crop_top, pic.crop_bottom = top, cut - top
        if radius:
            geom = pic._element.spPr.find(qn("a:prstGeom"))
            geom.set("prst", "roundRect")
            av = geom.find(qn("a:avLst"))
            if av is None:
                av = etree.SubElement(geom, qn("a:avLst"))
            gd = etree.SubElement(av, qn("a:gd"))
            gd.set("name", "adj")
            gd.set("fmla", f"val {int(min(50000, radius / min(w, h) * 100000))}")
        return pic

    ON_PHOTO = "D2D2D7"          # 照片上的次要文字（副标题、署名）：比 dark_muted 亮，压暗后仍清楚

    def _credit(self, slide, text, dark=True, x=None, y=None, w=4.6, align="r"):
        """照片署名。默认不印在页面上，记下来写进讲稿备注（见 photo_credits）。"""
        if not text:
            return
        if text not in self._all_credits:
            self._all_credits.append(text)
        if self.photo_credits != "page":
            self._credit_notes.setdefault(self.n, []).append(text)
            return
        x = W - MR - w if x is None else x
        y = H - 0.42 if y is None else y
        self.text(slide, x, y, w, 0.3, [self.P(text, size=self.s["source"], align=align,
                  color=self.ON_PHOTO if dark else self.c["muted"])], name="caption-credit")

    def _photo_full(self, slide, spec, text_w=6.8):
        """整页照片：左边压暗放白字，底部压暗放署名。右侧照片基本保持原样。
        spec["shade"] 调整压暗程度（默认 1，照片很亮或很乱时给 1.15 左右）。"""
        self._picture(slide, spec["path"], 0, 0, W, H, spec["focus"], name="deco-photo")
        k = spec.get("shade", 1.0)
        self._scrim(slide, 0, 0, W, H, [(0, "000000", min(90, 82 * k)), (text_w / W * 100, "000000", min(85, 60 * k)),
                                        (100, "000000", 12 * k)], angle=0)
        self._scrim(slide, 0, H - 1.3, W, 1.3, [(0, "000000", 0), (55, "000000", min(85, 58 * k)),
                                                (100, "000000", min(92, 82 * k))], angle=90)
        self._credit(slide, spec["credit"])

    def _photo_right(self, slide, spec):
        """黑底页右侧放一张竖图（如人物肖像），左缘渐隐到黑色。返回照片左边的 x。"""
        from PIL import Image
        with Image.open(spec["path"]) as im:
            iw, ih = im.size
        pw = min(H * iw / ih, W * 0.5)
        x0 = W - pw
        self._picture(slide, spec["path"], x0, 0, pw, H, spec["focus"], name="deco-photo")
        bg = self.c.get("section_bg", "000000")
        self._scrim(slide, x0 - 0.01, 0, pw * 0.4, H, [(0, bg, 100), (100, bg, 0)], angle=0)
        self._credit(slide, spec["credit"])
        return x0

    def _icon(self, slide, icon, x, y, size, color=None, name="icon"):
        """放一个单色图标，着成本章色相（或给定颜色）。icon 是 skill 自带图标的名字或 PNG 路径。"""
        path = icon if os.path.isfile(icon) else os.path.join(ICON_DIR, icon + ".png")
        if not os.path.exists(path):
            have = ", ".join(sorted(f[:-4] for f in os.listdir(ICON_DIR) if f.endswith(".png")))
            raise FileNotFoundError(f"没有图标「{icon}」。自带的有：{have}")
        from PIL import Image
        with Image.open(path) as im:
            alpha = im.convert("RGBA").getchannel("A")
        solid = Image.new("RGBA", alpha.size, "#" + (color or self._accent))
        solid.putalpha(alpha)
        buf = io.BytesIO()
        solid.save(buf, "PNG")
        buf.seek(0)
        pic = slide.shapes.add_picture(buf, _emu(x), _emu(y), _emu(size), _emu(size))
        pic.name = name
        pic._element.nvPicPr.cNvPr.set("descr", "")      # 装饰性图标：替代文字留空，读屏软件跳过
        return pic

    icon = _icon            # 公开名字：d.icon(slide, "lightbulb-outline", x, y, size)

    def aside(self, images, caption=None, width=3.3, focus=None, credit=None):
        """给下一张内容页加右侧照片栏：照片上下排列，正文自动让出这一栏。
        images: 照片路径列表（或 {"path", "focus", "keep"}）；caption: 栏底的说明和署名。
        一栏放不下时先裁矮没标 keep 的照片；铭牌、图表这类不能裁的照片标 "keep": True。
        credit: 照片署名（「Photos: 作者 (许可); …」），按 photo_credits 写进讲稿备注或印在图说后面。"""
        self._pending_aside = dict(images=images if isinstance(images, (list, tuple)) else [images],
                                   caption=caption, width=width, credit=credit)

    def _draw_aside(self, slide, spec):
        from PIL import Image
        w = spec["width"]
        x = W - MR - w
        cap = spec["caption"]
        if spec.get("credit"):
            if self.photo_credits == "page":
                cap = f"{cap} {spec['credit']}" if cap else spec["credit"]
            else:
                self._credit(slide, spec["credit"])
        cp = self.P(cap, size=self.s["caption"], color=self.c["muted"]) if cap else None
        cap_h = self.measure([cp], w) if cp else 0
        items = [{"path": i} if isinstance(i, str) else dict(i) for i in spec["images"]]
        ratios = []
        for it in items:
            with Image.open(it["path"]) as im:
                ratios.append(im.size[1] / im.size[0])
        gap = 0.15
        avail = self.cb - self.cy - cap_h - (0.1 if cp else 0) - gap * (len(items) - 1)
        hs = [w * r for r in ratios]
        excess = sum(hs) - avail                 # 放不下时把照片裁矮一点（保持宽度）
        if excess > 0:                           # 先裁没标 keep 的，每张最多裁掉 45%；还不够再一起裁
            flex = [h if not it.get("keep") else 0 for it, h in zip(items, hs)]
            room = sum(f * 0.45 for f in flex)
            cut = min(excess, room)
            hs = [h - (cut * f / sum(flex) if sum(flex) else 0) for h, f in zip(hs, flex)]
            excess -= cut
            if excess > 0:
                k = avail / sum(hs)
                hs = [h * k for h in hs]
        y = self.cy
        for it, h in zip(items, hs):
            self._picture(slide, it["path"], x, y, w, h, it.get("focus", (0.5, 0.5)), radius=0.12)
            y += h + gap
        if cp:
            self.text(slide, x, y - gap + 0.1, w, cap_h, [cp], name="caption")
        self.cw = CW - w - 0.45

    def _runin(self, label, text, em=False):
        """论文式的段首标签：英文「Example. …」，中文「例题　…」。"""
        lab = f"=={label}" if em else f"**{label}"
        end = "==" if em else "**"
        if self.lang == "en":
            return f"{lab}{':' if em else '.'}{end} {text}"
        return f"{lab}{end}{self.L['gap']}{text}"

    def _title(self, slide, text):
        if self.framed:  # 学术外框：标题写在模板（或主色）标题栏里，一行写完
            fr = self.fspec
            x, y, w, h = fr["title_box"]
            if fr.get("bar"):
                bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, _emu(W), _emu(y + h))
                bar.name = "deco-titlebar"
                self._paint(bar, [(0, fr["bar"], 100)])
                if self._logo_on_pages:
                    lw = self._place_logo(slide, W - MR, y + (h - 0.42) / 2, 0.42, white=True)
                    w = min(w, W - MR - lw - 0.3 - x)
            p = self.P(text, size=fr.get("title_size") or self.s["title"], color=fr["title_color"], bold=True,
                       spacing=0.95, font="title")
            self.text(slide, x, y, w, h, [p], name="title", anchor="m")
            self.cy = fr["content_top"]
            return
        if self.apple:   # 标题上方一行强调色小标签，写当前章节
            eb = self.P(self.section_name or self.short, size=self.s["small"], bold=True,
                        color=self.hue[0] if self._art_on else self.c["accent"])
            p = self.P(text, size=self.s["title"], color=self.c["primary"], bold=True, spacing=0.92,
                       font="title", tight=True)
            th = self.measure([p], CW)
            banded = self._art_on and "band" in self.c
            if banded:      # 标题区浅色底带，正文从底带下面开始
                self._band(slide, 0.74 + th + 0.24)
            ew = CW
            if self._logo_on_pages:      # 单位 logo：右上角，和章节小标签同一行，不压标题
                ew = CW - self._place_logo(slide, W - MR, 0.36, 0.34) - 0.4
            self.text(slide, ML, 0.42, ew, 0.32, [eb], name="eyebrow")
            self.text(slide, ML, 0.74, CW, th, [p], name="title", anchor="t")
            # 正文从标题实际下边往下固定留白：单行标题不空一大截，双行标题也不挤
            self.cy = max(1.6, 0.74 + th + (0.5 if banded else 0.38))
            return
        p = self.P(text, size=self.s["title"], color=self.c["primary"], bold=True, spacing=0.95,
                   font="title")
        self.text(slide, ML, TITLE_Y, CW, TITLE_H, [p], name="title", anchor="t")

    def _footer(self, slide):
        if self._logo_on_pages and not self.apple:     # 论文风标题占满顶部，logo 放页脚、页码左边
            self._place_logo(slide, W - MR - 1.3, FOOT_Y + 0.02, 0.26)
        show_sec = self.section_name and (self.framed or not self.apple)
        left = self.short + (f"{self.L['sep']}{self.section_name}" if show_sec else "")
        self.text(slide, ML, FOOT_Y, 8.5, 0.3,
                  [self.P(left, size=self.s["footer"], color=self.c["muted"])], name="footer")
        shp = slide.shapes.add_textbox(_emu(W - MR - 1.2), _emu(FOOT_Y), _emu(1.2), _emu(0.3))
        shp.name = "pagenum"
        tf = shp.text_frame
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = _emu(0.03)
        body = tf._txBody
        for old in body.findall(qn("a:p")):
            body.remove(old)
        rpr = self._rpr(self.s["footer"], self.c["muted"], False, self.f["ea"], self.f["latin"], "1")
        body.append(etree.fromstring(
            f'<a:p xmlns:a="{NS_A}"><a:pPr algn="r"/><a:fld id="{{{str(uuid.uuid4()).upper()}}}" '
            f'type="slidenum">{rpr}<a:t>{self.n}</a:t></a:fld></a:p>'))

    def _content(self, kind, title, notes, takeaway=None):
        slide = self._new_slide(kind)
        self._title(slide, title)
        self._footer(slide)
        self._note(slide, notes)
        if takeaway:                     # 底部结论条：先画，正文区让出来
            self._takeaway(slide, takeaway)
        if self._pending_aside:          # aside() 给这一页加的右侧照片栏
            self._draw_aside(slide, self._pending_aside)
            self._pending_aside = None
        return slide

    def _note_icon(self, note):
        """提示条左边的图标：易错点用警示三角，其他用灯泡；note 里给 icon 时用给的。不开图标时为 None。"""
        if not (self.icons and self.apple):
            return None
        if isinstance(note, dict) and "icon" in note:
            return note["icon"]
        label = (note.get("label", "") if isinstance(note, dict) else "").lower()
        return "alert-outline" if re.search(r"mistake|wrong|pitfall|careful|错|注意|陷阱", label) else "lightbulb-outline"

    def _note_h(self, note, w=None):
        """提示条占的高度（含上下留白），没有提示时为 0。"""
        if not note:
            return 0.0
        w = w or self.cw
        label, txt = (self.L["note"], note) if isinstance(note, str) else \
            (note.get("label", self.L["note"]), note["text"])
        p = self.P(self._runin(label, txt, em=True), size=self.s["small"] + 1)
        if self.apple:
            tw = w - 0.5 - (0.5 if self._note_icon(note) else 0)
            return max(self.measure([p], tw), 0.36) + 0.3
        return self.measure([p], w) + 0.12

    def _note_at(self, slide, note, content_end):
        """内容画完后放提示：紧跟在内容下面，但不超过正文区下边。"""
        if note:
            nh = self._note_h(note)
            self._callout(slide, note, y_bottom=min(content_end + 0.35 + nh, self.cb))

    def _callout(self, slide, note, y_bottom=None, x=ML, w=None):
        """页面底部的提示（易错点 / 注意），像论文脚注：一小段细线，下面一行字。返回它的顶部 y。"""
        y_bottom = self.cb if y_bottom is None else y_bottom
        if not note:
            return y_bottom
        if isinstance(note, str):
            label, txt = self.L["note"], note
        else:
            label, txt = note.get("label", self.L["note"]), note["text"]
        w = w or self.cw
        p = self.P(self._runin(label, txt, em=True), size=self.s["small"] + 1)
        if self.apple:   # 苹果风：浅色圆角条，左边一个本章色相的图标
            icon = self._note_icon(note)
            ind = 0.5 if icon else 0
            need = max(self.measure([p], w - 0.5 - ind), 0.36)
            top = y_bottom - need - 0.3
            self.card(slide, x, top, w, need + 0.3, name="card-note")
            if icon:
                lh = metrics.line_height(p["size"], 1.0, self.f["latin"]) / 72
                self._icon(slide, icon, x + 0.25, top + 0.15 + 0.03 + (lh - 0.32) / 2, 0.32)
            self.text(slide, x + 0.25 + ind, top + 0.15, w - 0.5 - ind, need, [p], name="note")
            return top
        need = self.measure([p], w)
        top = y_bottom - need
        self.rule(slide, x, top - 0.12, 1.6, name="deco-footrule")
        self.text(slide, x, top, w, need, [p], name="note")
        return top - 0.12

    # ------------------------------------------------------------ 页型
    def cover(self, title, subtitle=None, author=None, affiliation=None, event=None, date=None,
              logo=None, photo=None, notes=None):
        """封面：标题偏上，作者信息在左下。logo 给图片路径时放在右下角。
        photo（苹果风）：整页照片，左侧压暗放白字；写法见 _photo_spec，credit 写在右下角。"""
        if self.framed:
            return self._cover_framed(title, subtitle, author, affiliation, event, date, notes)
        ph = self._photo_spec(photo) if self.apple else None
        slide = self._new_slide("cover", dark=bool(ph))
        self.author = author or ""
        x, w = ML + 0.3, self.cw - 0.6
        fg, mut, txt, acc = self.c["primary"], self.c["muted"], self.c["text"], self.c["accent"]
        if ph:
            self._photo_full(slide, ph)
            w = 6.6
            fg, txt = self.c["dark_text"], self.c["dark_text"]
            mut = self.ON_PHOTO
            acc = self.hue[1] if self._art_on else self.c.get("accent_on_dark", acc)
        tp = self.P(title, size=self.s["cover"], color=fg, bold=True, spacing=0.95,
                    font="title", tight=self.apple)
        th = self.measure([tp], w)
        y = 1.9 if th < 1.2 else 1.5
        if self.apple and event:        # 苹果风：标题上方一行强调色小标签
            self.text(slide, x, y - 0.5, w, 0.4,
                      [self.P(event, size=self.s["sub"], color=acc, bold=True)], name="eyebrow")
            event = None
        self.text(slide, x, y, w, th, [tp], name="title", fit=True)
        y += th + 0.25
        if subtitle:
            sp = self.Sub(subtitle, size=self.s["sub"] + 3, color=mut)
            self.text(slide, x, y, w, 0, [sp], name="subtitle", fit=True)
        info = [s for s in (author, affiliation) if s]
        tail = self.L["dot"].join(s for s in (event, date) if s)
        if tail:
            info.append(tail)
        if info:
            paras = [self.P(s, size=self.s["small"] + 2, color=txt if k == 0 else mut,
                            after=4, bold=(k == 0)) for k, s in enumerate(info)]
            iw = w if ph else w * 0.7
            ih = self.measure(paras, iw)
            self.text(slide, x, 6.6 - ih, iw, ih, paras, name="info")
        if logo:
            self._image(slide, logo, W - MR - 2.6, 5.7, 2.6, 0.9, name="logo")
        elif self.logo:                  # 单位 logo：右下角，底边和左下角的作者信息对齐；照片上用白色版
            self._place_logo(slide, W - MR - 0.3, 6.6 - 0.55, 0.55, white=bool(ph))
        self._note(slide, notes)
        return slide

    def _cover_framed(self, title, subtitle, author, affiliation, event, date, notes):
        """学术外框的封面：有模板封面背景时按模板的位置写字；没有时白底、顶部一条主色栏。"""
        slide = self._new_slide("cover")
        self.author = author or ""
        cov = self.fspec["cover"]
        bg = self.fspec.get("cover_background")
        align = cov.get("align", "l")
        if not bg:
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, _emu(W), _emu(0.72))
            bar.name = "deco-titlebar"
            self._paint(bar, [(0, self.fspec.get("bar") or self.c["accent"], 100)])
            if event:
                self.text(slide, ML, 0.0, CW - 3.0, 0.72, [self.P(event, size=self.s["sub"], bold=True, color="FFFFFF")],
                          name="eyebrow", anchor="m")
                event = None
            if self.logo:
                self._place_logo(slide, W - MR, 0.15, 0.42, white=True)
        x, y, w, h = cov.get("title_box") or (ML + 0.3, 1.9, CW - 0.6, 1.4)
        tp = self.P(title, size=self.s["cover"], color=cov["title_color"], bold=True, spacing=0.95, font="title",
                    align=align)
        th = self.measure([tp], w)
        self.text(slide, x, y, w, max(h, th), [tp], name="title", anchor="m")
        y2 = y + max(h, th) + 0.15
        if subtitle:
            sx, sy, sw = (cov["subtitle_box"][:3] if cov.get("subtitle_box") else (x, y2, w))
            _, sh = self.text(slide, sx, sy, sw, 0, [self.Sub(subtitle, size=self.s["sub"] + 2, color=self.c["muted"],
                                                              align=align)], name="subtitle", fit=True)
        info = [t for t in (author, affiliation) if t]
        tail = self.L["dot"].join(t for t in (event, date) if t)
        if tail:
            info.append(tail)
        if info:
            paras = [self.P(t, size=self.s["small"] + 1, color=self.c["text"] if k == 0 else self.c["muted"],
                            bold=(k == 0), after=3, align=align) for k, t in enumerate(info)]
            ix, iy, iw = cov["info_box"][:3] if cov.get("info_box") else (x, 5.6, w)
            ih = self.measure(paras, iw)
            self.text(slide, ix, iy, iw, ih, paras, name="info")
        self._note(slide, notes)
        return slide

    def _outline(self, slide, items, current):
        """items 的元素是 "章名" 或 ("章名", "一句说明")；说明用副标题样式（圆润斜体）。"""
        n = len(items)
        has_desc = any(isinstance(it, (list, tuple)) for it in items)
        row_h = min(1.15 if has_desc else 0.78, (self.cb - self.cy - 0.3) / max(n, 1))
        y = self.cy + 0.3
        for k, it in enumerate(items):
            name, desc = (it[0], it[1]) if isinstance(it, (list, tuple)) else (it, None)
            on = current is None or current == k + 1
            here = current == k + 1
            num = self.P(f"{k + 1}", size=self.s["body"] + 2, color=self.c["primary"] if here else self.c["muted"],
                         bold=here, align="r", font="title")
            paras = [self.P(name, size=self.s["body"] + 2, bold=here or has_desc, after=3 if desc else 0,
                            color=(self.c["primary"] if here else self.c["text"]) if on else self.c["line"])]
            if desc:
                paras.append(self.Sub(desc, size=self.s["small"],
                                      color=self.c["muted"] if on else self.c["line"]))
            self.text(slide, ML + 0.2, y, 0.5, row_h, [num], name="num", anchor="m")
            self.text(slide, ML + 1.0, y, self.cw - 1.2, row_h, paras, name="point", anchor="m")
            y += row_h

    def agenda(self, items, title=None, current=None, notes=None):
        """目录。items 的元素是 "章名" 或 ("章名", "一句说明")。
        论文风之后每个 section() 都会重现这页，并高亮当前章节（学术报告里的惯例）。"""
        self.outline = [it[0] if isinstance(it, (list, tuple)) else it for it in items]
        self._outline_items = list(items)
        slide = self._content("agenda", title or self.L["agenda"], notes)
        self._outline(slide, items, current)
        return slide

    def section(self, title, subtitle=None, slide=None, photo=None, notes=None, no=None):
        """章节过渡页。有目录时重现目录并高亮当前章节；没有目录时只放章节标题。
        之后各页页脚显示这个章节名。slide=False 时不出过渡页，只更新页脚
        （20 页以内的短报告建议这样，不然过渡页占比太高，像在凑页数）。
        photo（苹果风）：layout="full" 整页照片压暗；layout="right" 黑底右侧放竖图（如人物肖像）。"""
        self.section_name = title
        self.part += 1
        if slide is None:                # 学术外框默认不出章节过渡页（章节名写进页脚）
            slide = not self.framed
        if not slide:
            return None
        if self.framed:
            s = self._content("section", title, notes)
            if subtitle:
                self.text(s, ML, self.cy + 1.6, CW, 0, [self.Sub(subtitle, color=self.c["muted"], align="c")],
                          name="subtitle", fit=True)
            return s
        if self.apple:    # 苹果风：黑底章节页，强调色小标签 + 超大白字
            s = self._new_slide("section", dark=True)
            x, w = ML + 0.3, self.cw - 0.6
            ph = self._photo_spec(photo)
            if ph and ph["layout"] == "right":
                w = min(w, self._photo_right(s, ph) - x - 0.4)
            elif ph:
                self._photo_full(s, ph)
                w = 6.6
            lab = (f"Part {self.part}" if self.lang == "en" else f"第 {self.part} 部分")
            self.text(s, x, 2.55, w, 0.45, [self.P(lab, size=self.s["sub"] + 2, bold=True,
                      color=self.hue[1] if self._art_on else self.c.get("accent_on_dark", self.c["accent"]))],
                      name="eyebrow")
            tp = self.P(title, size=self.s["section"], color=self.c["dark_text"], bold=True, font="title",
                        tight=True, spacing=0.95)
            _, th = self.text(s, x, 3.05, w, 0, [tp], name="title", fit=True)
            if subtitle:
                self.text(s, x, 3.05 + th + 0.2, w, 0,
                          [self.Sub(subtitle, size=self.s["sub"] + 2,
                                    color=self.ON_PHOTO if ph else self.c["dark_muted"])],
                          name="subtitle", fit=True)
            self._note(s, notes)
            return s
        if self.outline and title in self.outline:
            slide = self._content("section", self.L["agenda"], notes)
            self._outline(slide, self._outline_items or self.outline, self.outline.index(title) + 1)
            return slide
        slide = self._new_slide("section")
        self._footer(slide)
        x, w = ML + 0.3, self.cw - 0.6
        tp = self.P(title, size=self.s["section"], color=self.c["primary"], bold=True, font="title")
        _, th = self.text(slide, x, 2.9, w, 0, [tp], name="title", fit=True)
        if subtitle:
            self.text(slide, x, 2.9 + th + 0.15, w, 0,
                      [self.Sub(subtitle, color=self.c["muted"])],
                      name="subtitle", fit=True)
        self._note(slide, notes)
        return slide

    def _point_paras(self, points, size=None, sub=None):
        size = size or self.s["body"]
        sub = sub or self.s["sub"]
        paras = []
        for pt in points:
            if isinstance(pt, (list, tuple)):
                head, kids = pt[0], pt[1]
            else:
                head, kids = pt, []
            paras.append(self.P(head, size=size, bullet="•", after=6 if kids else 14, spacing=1.05))
            for j, kid in enumerate(kids):
                paras.append(self.P(kid, size=sub, bullet="–", lvl=1, color=self.c["muted"],
                                    after=14 if j == len(kids) - 1 else 4, spacing=1.05))
        return paras

    def bullets(self, title, points, lead=None, note=None, columns=1, icons=None, labels=None, takeaway=None,
                notes=None):
        """要点页：结论式标题 + 3–5 条要点。points 里的元素可以是 "文字" 或 ("文字", ["子要点", …])。
        icons: 和 points 一样长的图标名列表，图标代替项目符号（如学习目标、各章要点）。
        labels: 配合 icons，每条上方一行彩色小标签（如对应的章节名），颜色按色相依次递进。"""
        slide = self._content("bullets", title, notes, takeaway)
        y = self.cy
        if lead:
            _, lh = self.text(slide, ML, y, self.cw, 0, [self.Sub(lead)],
                              name="lead", fit=True)
            y += lh + 0.25
        bottom = self.cb - (self._note_h(note) + 0.25 if note else 0)
        if icons and columns == 1:       # 每条一个图标；有小标签时图标对齐「标签 + 第一行」
            ind = 0.8
            blocks = []
            for k, pt in enumerate(points):
                col = self.c["art"][k % len(self.c["art"])][0] if self._art_on else self._accent
                paras = self._point_paras([pt])
                paras[0]["bullet"] = None
                paras[-1]["after"] = 0
                lab = labels[k] if labels and k < len(labels) else None
                if lab:                  # 小标签是这一条的「标题」，下面那句是说明：用副标题样式
                    paras[0].update(font="sub", italic=True, size=paras[0]["size"] + 1)
                    paras.insert(0, self.P(lab, size=self.s["small"], bold=True, color=col, after=3))
                blocks.append((paras, self.measure(paras, self.cw - ind), col, bool(lab)))
            free = bottom - y - sum(b[1] for b in blocks)
            gap = min(0.8, max(0.2, free / max(len(blocks) - 1, 1) * 0.75))
            self._record("body", sum(b[1] for b in blocks) + gap * (len(blocks) - 1), bottom - y)
            for k, (paras, h, col, has_lab) in enumerate(blocks):
                span = sum(metrics.line_height(p["size"], p["spacing"], self.f["latin"]) + p["after"]
                           for p in paras[:2 if has_lab else 1]) / 72
                isz = 0.52 if has_lab else 0.42
                self._icon(slide, icons[k], ML, y + 0.03 + (span - isz) / 2, isz, color=col)
                self.text(slide, ML + ind, y, self.cw - ind, h, paras, name=f"body-{k + 1}")
                y += h + gap
            self._note_at(slide, note, y - gap)
            return slide
        if columns == 1:
            cols = [(ML, self.cw, self._point_paras(points), "body")]
        else:
            half = -(-len(points) // 2)
            cw = (self.cw - 0.6) / 2
            cols = [(ML, cw, self._point_paras(points[:half]), "body-l"),
                    (ML + cw + 0.6, cw, self._point_paras(points[half:]), "body-r")]
        end = y
        for x, w, paras, name in cols:
            need = self.measure(paras, w)
            self._record(name, need, bottom - y)
            self.text(slide, x, y, w, need, paras, name=name)
            end = max(end, y + need)
        self._note_at(slide, note, end)
        return slide

    def _image(self, slide, path, x, y, w, h, name="figure", alt=None):
        """图片按比例放进方框（居中），返回实际位置 (x, y, w, h)。alt 是替代文字（读屏软件念的那句）。"""
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到图片：{path}")
        from PIL import Image
        with Image.open(path) as im:
            iw, ih = im.size
        r = min(w / iw, h / ih)
        pw, ph = iw * r, ih * r
        pic = slide.shapes.add_picture(path, _emu(x + (w - pw) / 2), _emu(y + (h - ph) / 2),
                                       _emu(pw), _emu(ph))
        pic.name = name
        if alt:
            pic._element.nvPicPr.cNvPr.set("descr", visible(alt, math="(formula)"))
        return x + (w - pw) / 2, y + (h - ph) / 2, pw, ph

    def figure(self, title, image, points=None, caption=None, source=None, layout="left",
               note=None, marks=None, takeaway=None, notes=None):
        """图文页：图在左、解读在右（layout="left"），或整页大图（layout="full"）。
        marks: 在图上标重点（坐标是图片内的比例 0–1），见 mark()。takeaway: 底部结论条。"""
        slide = self._content("figure", title, notes, takeaway)
        cap = None
        if caption or source:
            self.fig_no += 1
            cap = self.L["figure"].format(n=self.fig_no) + (caption or "")
            if source:
                cap += f" {self.L['source']}{source}" if self.lang == "en" else f"（来源：{source}）"
        bottom = self._callout(slide, note) - (0.2 if note else 0)
        cap_h = 0.42 if cap else 0
        fw = self.cw if (layout == "full" or not points) else self.cw * 0.58
        if self.apple:   # 苹果风：图放在浅灰卡片里（图要用透明底）
            self.card(slide, ML, self.cy, fw, bottom - self.cy - cap_h, name="card-figure")
            img = self._image(slide, image, ML + 0.35, self.cy + 0.3, fw - 0.7,
                              bottom - self.cy - cap_h - 0.6, alt=caption or title)
            ix, iw, iy, ih = ML, fw, self.cy, bottom - self.cy - cap_h - 0.08
        else:
            img = ix, iy, iw, ih = self._image(slide, image, ML, self.cy, fw, bottom - self.cy - cap_h,
                                               alt=caption or title)
        if marks:
            self.mark(slide, img, marks)
        if cap:
            self.text(slide, ix, iy + ih + 0.08, max(iw, 4.0), 0.34,
                      [self.P(cap, size=self.s["caption"], color=self.c["muted"])], name="caption")
        if fw < self.cw:
            tx = ML + fw + 0.5
            paras = self._point_paras(points, size=self.s["sub"], sub=self.s["small"])
            self.text(slide, tx, self.cy + 0.1, ML + self.cw - tx, bottom - self.cy - 0.1, paras, name="body",
                      anchor="m")
        return slide

    def _defs(self, slide, items, y, bottom):
        """符号说明：「where  符号  含义」两列对齐，像论文里那样。"""
        size = self.s["small"] + 1
        groups = [items] if len(items) <= 3 else [items[:-(-len(items) // 2)], items[-(-len(items) // 2):]]
        gw = self.cw / len(groups)
        y_end = y
        for g, grp in enumerate(groups):
            gx = ML + g * gw
            yy = y
            for k, (sym, mean) in enumerate(grp):
                sp = self.P(f"${sym}$", size=size, align="r")
                mp = self.P(mean, size=size)
                h = max(self.measure([sp], 1.3), self.measure([mp], gw - 2.6))
                if k == 0 and g == 0:
                    self.text(slide, gx, yy, 0.9, h, [self.P(self.L["where"], size=size,
                              color=self.c["muted"])], name="where-label", anchor="m")
                self.text(slide, gx + 0.9, yy, 1.3, h, [sp], name="where", anchor="m")
                self.text(slide, gx + 2.4, yy, gw - 2.6, h, [mp], name="where", anchor="m")
                yy += h + 0.06
            y_end = max(y_end, yy)
        self._record("where", y_end - y, bottom - y)
        return y_end

    def formula(self, title, formulas, lead=None, where=None, note=None, numbered=True, takeaway=None, notes=None):
        """公式页：公式居中，编号靠右（像论文）；下面是符号说明。

        formulas: ["LaTeX", …] 或 [{"tex": …, "label": "(1)"}, …]
        where:    [("LaTeX 符号", "含义"), …]
        公式里用 \\hl{…} 把正在讲的那一项标成强调色。
        """
        slide = self._content("formula", title, notes, takeaway)
        y = self.cy
        if lead:
            _, lh = self.text(slide, ML, y, self.cw, 0, [self.Sub(lead)],
                              name="lead", fit=True)
            y += lh + 0.3
        bottom = self.cb - (self._note_h(note) + 0.3 if note else 0)
        rows = []
        for f in formulas:
            f = {"tex": f} if isinstance(f, str) else dict(f)
            if numbered and "label" not in f:
                self.eq_no += 1
                f["label"] = f"({self.eq_no})"
            p = self.P(math=f["tex"], size=f.get("size", self.s["formula"]))
            rows.append((f, p, self.measure([p], self.cw - 2.0)))
        pad = 0.3 if self.apple else 0.0
        if self.apple:   # 苹果风：公式放在一张浅灰大圆角卡片里
            ch = sum(r[2] for r in rows) + 0.2 * (len(rows) - 1) + 2 * pad
            self.card(slide, ML, y, self.cw, ch, name="card-formula")
        y += pad
        for f, p, h in rows:
            self.text(slide, ML + 1.0, y, self.cw - 2.0, h, [p], name="formula", anchor="m")
            if f.get("label"):
                self.text(slide, ML + self.cw - 0.95, y, 0.7, h,
                          [self.P(f["label"], size=self.s["sub"], color=self.c["muted"], align="r")],
                          name="eqno", anchor="m")
            y += h + 0.2
        y_end = y - 0.2 + pad                      # 公式块（含卡片）的下边
        y = y_end + (0.25 if self.apple else 0.15)
        if where:
            y_end = self._defs(slide, where, y, bottom)
        else:   # 只要公式块不压到底部提示（或正文区下边）就算放得下
            self._record("formula", y_end - self.cy, (bottom + (0.3 if note else 0)) - self.cy)
        self._note_at(slide, note, y_end)
        return slide

    @staticmethod
    def _split_rel(tex):
        """在第一个顶层关系符（= ≈ ≤ ⇒ …）前把公式分成左右两半，用来按等号对齐。"""
        depth, i, n = 0, 0, len(tex)
        while i < n:
            c = tex[i]
            if c == "\\":
                m = re.match(r"\\(left|right|begin|end)\b", tex[i:])     # \begin{cases} … 里面的等号不算
                if m:
                    depth += 1 if m.group(1) in ("left", "begin") else -1
                    i += len(m.group(0))
                    continue
                m = re.match(r"\\(approx|leq?|geq?|Rightarrow|equiv|propto|ne|neq)(?![A-Za-z])", tex[i:])
                if m and depth == 0:
                    return tex[:i], tex[i:]
                m = re.match(r"\\[A-Za-z]+|\\.", tex[i:])
                i += len(m.group(0)) if m else 1
                continue
            if c == "{":
                depth += 1
            elif c == "}":
                depth -= 1
            elif c in "=<>" and depth == 0:
                return tex[:i], tex[i:]
            i += 1
        return "", tex

    def _steps(self, slide, steps, y, bottom, box_last=True, fsize=None, esize=None):
        """推导：按等号对齐；右侧灰色小字说明这一步；最后一步可以用细框框住。"""
        fsize = fsize or self.s["formula"] - 2
        esize = esize or self.s["small"] + 1
        fx, fw = ML + 0.2, self.cw * 0.64
        rows, lw = [], 0.3
        for st in steps:
            tex, exp = (st, "") if isinstance(st, str) else (st[0], st[1] if len(st) > 1 else "")
            lhs, rhs = self._split_rel(tex)
            if lhs.strip():
                lw = max(lw, omml(lhs, size_pt=fsize)[2] * fsize / 72 + 0.08)
            rows.append([lhs, rhs, exp])
        lw = min(lw, fw * 0.45)
        if any(r[2] for r in rows):      # 公式都不长时，把多出的宽度让给右侧说明，免得说明折成很多行
            need = lw + 0.04 + max(omml(r[1], size_pt=fsize)[2] for r in rows) * fsize / 72 * 1.12 + 0.3
            fw = min(fw, max(self.cw * 0.45, need))
        ex = fx + fw + 0.35
        ew = ML + self.cw - ex - 0.15
        built = []
        for lhs, rhs, exp in rows:
            lp = self.P(math=lhs, size=fsize, math_align="right") if lhs.strip() else None
            rp = self.P(math=rhs, size=fsize, math_align="left")
            ep = self.P(exp, size=esize, color=self.c["muted"], italic=True)
            h = max(self.measure([rp], fw - lw), self.measure([lp], lw) if lp else 0,
                    self.measure([ep], ew) if exp else 0, 0.5)
            rw = omml(rhs, size_pt=fsize)[2] * fsize / 72
            built.append((lp, rp, ep, exp, h, rw))
        gap = 0.1
        total = sum(b[4] for b in built) + gap * (len(built) - 1)
        self._record("steps", total, bottom - y)
        for k, (lp, rp, ep, exp, h, rw) in enumerate(built):
            if self.apple and box_last and k == len(built) - 1 and len(built) > 1:
                self.card(slide, ML, y - 0.08, self.cw, h + 0.16, name="card-result")
            if lp:
                self.text(slide, fx, y, lw, h, [lp], name="formula-l", anchor="m")
            self.text(slide, fx + lw + 0.04, y, fw - lw, h, [rp], name="formula", anchor="m")
            if exp:
                self.text(slide, ex, y, ew, h, [ep], name="explain", anchor="m")
            if box_last and k == len(built) - 1 and len(built) > 1 and not self.apple:
                left = fx + (lw - (omml(rows[k][0], size_pt=fsize)[2] * fsize / 72 if lp else 0)) - 0.15
                # 宽度估算可能偏窄 10% 左右，框宁可宽一点，也不能压住公式
                right = min(fx + lw + 0.04 + rw * 1.15 + 0.3, fx + fw + 0.15)
                self.frame(slide, left, y - 0.05, right - left, h + 0.1, name="deco-result")
            y += h + gap
        return y

    def derivation(self, title, steps, lead=None, note=None, box_last=True, takeaway=None, notes=None):
        """推导页：各步按等号对齐，右侧是这一步做了什么，最后一步（结果）用细框框住。

        steps: [("LaTeX", "说明"), …]；续行以 = 开头即可。
        """
        slide = self._content("derivation", title, notes, takeaway)
        y = self.cy
        if lead:
            _, lh = self.text(slide, ML, y, self.cw, 0, [self.Sub(lead)],
                              name="lead", fit=True)
            y += lh + 0.25
        bottom = self.cb - (self._note_h(note) + 0.25 if note else 0)
        end = self._steps(slide, steps, y + 0.05, bottom, box_last=box_last)
        self._note_at(slide, note, end)
        return slide

    def example(self, title, problem, steps, answer=None, takeaway=None, notes=None):
        """例题页（讲课用）：题目 → 分步解答（按等号对齐）→ 答案。"""
        slide = self._content("example", title, notes, takeaway)
        pp = self.P(self._runin(self.L["example"], problem), size=self.s["sub"])
        ap = self.P(self._runin(self.L["answer"], answer, em=True), size=self.s["sub"]) if answer else None
        if self.apple:   # 苹果风：题目放浅灰卡片，答案放浅蓝卡片
            ph = self.measure([pp], self.cw - 0.5)
            self.card(slide, ML, self.cy, self.cw, ph + 0.3, name="card-problem")
            self.text(slide, ML + 0.25, self.cy + 0.15, self.cw - 0.5, ph, [pp], name="boxtext")
            y = self.cy + ph + 0.3 + 0.3
            ah = self.measure([ap], self.cw - 0.5) if ap else 0
            bottom = self.cb - (ah + 0.6 if ap else 0)
            y = self._steps(slide, steps, y, bottom, box_last=False,
                            fsize=self.s["formula"] - 4, esize=self.s["small"])
            if ap:
                top = min(y + 0.15, self.cb - ah - 0.3)
                ans_fill = (self.c["band"][self._hi] if self.card_tone == "hue" and self._art_on and "band" in self.c
                            else self.c["accent_tint"])
                self.card(slide, ML, top, self.cw, ah + 0.3, fill=ans_fill, name="card-answer")
                self.text(slide, ML + 0.25, top + 0.15, self.cw - 0.5, ah, [ap], name="boxtext")
            return slide
        _, ph = self.text(slide, ML, self.cy, self.cw, 0, [pp], name="lead", fit=True)
        y = self.cy + ph + 0.3
        ah = self.measure([ap], self.cw) if ap else 0
        bottom = self.cb - (ah + 0.3 if ap else 0)
        y = self._steps(slide, steps, y, bottom, box_last=False,
                        fsize=self.s["formula"] - 4, esize=self.s["small"])
        if ap:
            self.text(slide, ML, min(y + 0.2, self.cb - ah), self.cw, ah, [ap], name="body-answer")
        return slide

    def compare(self, title, columns, conclusion=None, takeaway=None, notes=None):
        """对比页：2–3 列，栏目名下面一条细线，不用卡片。columns: [{"heading": …, "points": […]}, …]"""
        slide = self._content("compare", title, notes, takeaway)
        k = len(columns)
        if self.apple:   # 苹果风：每栏一张浅灰卡片（Bento）
            gap, pad = 0.15, 0.35
            cw = (self.cw - gap * (k - 1)) / k
            top = self.cy + 0.05
            built = []
            for col in columns:
                hp = self.P(col["heading"], size=self.s["sub"] + 3, bold=True, color=self.c["primary"], tight=True)
                paras = self._point_paras(col.get("points", []), size=self.s["sub"], sub=self.s["small"])
                built.append((hp, paras, self.measure([hp], cw - 2 * pad), self.measure(paras, cw - 2 * pad)))
            ch = max(b[2] + b[3] for b in built) + 2 * pad + 0.15
            for j, (hp, paras, hh, bh) in enumerate(built):
                x = ML + j * (cw + gap)
                self.card(slide, x, top, cw, ch, name="card-col")
                self.text(slide, x + pad, top + pad, cw - 2 * pad, hh, [hp], name="heading")
                self.text(slide, x + pad, top + pad + hh + 0.15, cw - 2 * pad, bh, paras, name="body")
            bottom_of_cols = top + ch - 0.1
            if conclusion:
                cp = self.P(conclusion, size=self.s["sub"], color=self.c["text"])
                c_h = self.measure([cp], self.cw)
                self.text(slide, ML, bottom_of_cols + 0.4, self.cw, c_h, [cp], name="body-conclusion")
                bottom_of_cols += 0.4 + c_h
            self._record("compare", bottom_of_cols - self.cy, self.cb - self.cy)
            return slide
        gap = 0.7
        cw = (self.cw - gap * (k - 1)) / k
        top = self.cy + 0.1
        bottom_of_cols = top
        for j, col in enumerate(columns):
            x = ML + j * (cw + gap)
            hp = self.P(col["heading"], size=self.s["sub"] + 2, bold=True, color=self.c["primary"])
            _, hh = self.text(slide, x, top, cw, 0, [hp], name="heading", fit=True)
            self.rule(slide, x, top + hh + 0.08, cw, name="deco-colrule")
            paras = self._point_paras(col.get("points", []), size=self.s["sub"], sub=self.s["small"])
            bh = self.measure(paras, cw)
            self.text(slide, x, top + hh + 0.25, cw, bh, paras, name="body")
            bottom_of_cols = max(bottom_of_cols, top + hh + 0.25 + bh)
        if conclusion:
            cp = self.P(conclusion, size=self.s["sub"], color=self.c["text"])
            ch = self.measure([cp], self.cw)
            self.text(slide, ML, bottom_of_cols + 0.35, self.cw, ch, [cp], name="body-conclusion")
            self._record("compare", bottom_of_cols + 0.35 + ch - self.cy, self.cb - self.cy)
        else:
            self._record("compare", bottom_of_cols - self.cy, self.cb - self.cy)
        return slide

    def process(self, title, stages, lead=None, conclusion=None, source=None, layout="h", loop=None,
                loop_label=None, takeaway=None, notes=None):
        """流程图页：几个阶段依次相连。每个阶段 = 「Step n」小标签 + 阶段名 + 一张放要点的卡片，
        阶段之间用箭头连接，底部一条结论横幅和来源。整页只用本章色相，彩色只留给判断标签和回路。

        stages: [{"title": "Flat start", "points": ["…", {"label": "Stop", "text": "…", "tone": "pos"}]}, …]
          要点可以是普通字符串，也可以带一个彩色标签：tone 为 pos（绿）/ warn（橙）/ neg（红），
          省略 tone 时用本章色相。适合「保留 / 修正 / 未解决」「Stop」这类判断。
        layout: "h" 横排（3–5 个阶段，每条要点要短）；"v" 竖排（阶段多或要点长）。
        loop: (2, 4) 表示第 2–4 步是循环：画一条从第 4 步回到第 2 步的回路箭头，loop_label 写在回路上
          （默认 Repeat / 重复）。算法迭代一定要画出来，光在文字里写「回到第 2 步」看不出是循环。
        """
        slide = self._content("process", title, notes, takeaway)
        tones = {"pos": "248A3D", "warn": "B25000", "neg": "D70015"}     # 苹果系统色的深色版，做文字够深
        col = self.hue[0] if self._art_on else self.c["accent"]
        band = self.c["band"][self._hi] if self._art_on and "band" in self.c else self.c["accent_tint"]
        tint = (self.c["card_tint"][self._hi] if self._art_on and self.card_tone == "hue" and "card_tint" in self.c
                else None)
        n = len(stages)
        y = self.cy
        if lead:
            _, lh = self.text(slide, ML, y, self.cw, 0, [self.Sub(lead)], name="lead", fit=True)
            y += lh + 0.25
        psize = self.s["small"]

        def paras_of(st):
            out = []
            for pt in st.get("points", []):
                if isinstance(pt, dict):
                    out.append(self.P(pt["text"], size=psize, after=8, spacing=1.05,
                                      label=(pt["label"], tones.get(pt.get("tone"), col))))
                else:
                    out.append(self.P(pt, size=psize, bullet="•", after=8, spacing=1.05))
            if out:
                out[-1]["after"] = 0
            return out

        step = (lambda j: f"Step {j + 1}") if self.lang == "en" else (lambda j: f"第 {j + 1} 步")
        pill_h, pad = 0.34, 0.25
        line_col = "AEAEB2"

        def pill(j, x, y0):
            tp = self.P(step(j), size=self.s["caption"], bold=True, color=col, align="c")
            pw = metrics.text_width(step(j), self.s["caption"], self.f["ea"], self.f["latin"], True) / 72 + 0.4
            self.card(slide, x, y0, pw, pill_h, fill=band, name="card-pill")
            self.text(slide, x, y0, pw, pill_h, [tp], name="num-step", anchor="m")

        def arrow(x, y0, w, h, down=False):
            shp = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, _emu(x), _emu(y0), _emu(w), _emu(h))
            shp.name = "deco-arrow"
            if down:
                shp.rotation = 90
            self._paint(shp, [(0, line_col, 100)])

        def seg(x1, y1, x2, y2, head=False):
            """回路的一段折线；head=True 时终点带箭头。"""
            ln = self.rule(slide, x1, y1, 0.01, color=col, weight=1.75, name="deco-loop")
            ln.begin_x, ln.begin_y, ln.end_x, ln.end_y = _emu(x1), _emu(y1), _emu(x2), _emu(y2)
            if head:
                lnx = ln.line._get_or_add_ln()
                tail = etree.SubElement(lnx, qn("a:tailEnd"))
                tail.set("type", "triangle")
                tail.set("w", "med")
                tail.set("len", "med")

        lab_txt = loop_label or ("Repeat" if self.lang == "en" else "重复")
        lab_p = self.P(lab_txt, size=self.s["small"], bold=True, color=col, align="c")
        lab_w = metrics.text_width(lab_txt, self.s["small"], self.f["ea"], self.f["latin"], True) / 72 + 0.3
        lab_h = metrics.line_height(self.s["small"], 1.0, self.f["latin"]) / 72 + 0.08
        bg = self.c.get("bg", "FFFFFF")

        def loop_tag(cx, cy, rotate=False):
            """回路上的说明字，底色和页面一样，看起来像把线断开写字。
            竖线上的字：西文整体转 90°；中文不转，一个字一行竖排，读起来才是正的。"""
            nonlocal lab_p
            w, h = lab_w, lab_h
            if rotate and metrics.CJK_RE.search(lab_txt):
                lab_p = dict(lab_p, text="\n".join(lab_txt))
                w, h = lab_h, len(lab_txt) * (lab_h - 0.06) + 0.12
                rotate = False
            shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, _emu(cx - w / 2), _emu(cy - h / 2), _emu(w), _emu(h))
            shp.name = "deco-looplabel"
            self._paint(shp, [(0, bg, 100)])
            if rotate:
                shp.rotation = 270
            tf = shp.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            body = tf._txBody
            for old in body.findall(qn("a:p")):
                body.remove(old)
            body.append(etree.fromstring(self._p_xml(lab_p)))

        if layout == "v":                # 竖排：左栏「Step n」+ 阶段名，右边一张横向的长卡片
            lw, vpad = 3.0, 0.16
            bx, bw = ML + lw + 0.3, self.cw - lw - 0.3 - (0.7 if loop else 0)
            rows = []
            for j, st in enumerate(stages):
                tp = self.P(st["title"], size=self.s["sub"] + 1, bold=True, color=self.c["primary"], tight=True)
                ps = paras_of(st)
                for q in ps:
                    q["after"] = min(q["after"], 4)
                th = self.measure([tp], lw - 0.1)
                bh = self.measure(ps, bw - 2 * pad) if ps else 0
                rows.append((tp, ps, th, bh, max(pill_h + 0.06 + th, bh + 2 * vpad)))
            gap = 0.3
            mids = []
            for j, (tp, ps, th, bh, rh) in enumerate(rows):
                pill(j, ML, y)
                self.text(slide, ML, y + pill_h + 0.06, lw - 0.1, th, [tp], name="heading")
                self.card(slide, bx, y, bw, rh, fill=tint, name="card-stage")
                if ps:
                    self.text(slide, bx + pad, y + (rh - bh) / 2, bw - 2 * pad, bh, ps, name="point")
                if j < n - 1:            # 箭头放在两张卡片之间的缝里，指向下一步
                    arrow(bx + bw / 2 - 0.12, y + rh + (gap - 0.22) / 2, 0.22, 0.22, down=True)
                mids.append(y + rh / 2)
                y += rh + gap
            y -= gap
            if loop:                     # 回路画在卡片右边：从最后一步出来，向上回到第一步
                a, b = loop[0] - 1, loop[1] - 1
                xr, xo = bx + bw + 0.04, bx + bw + 0.42
                seg(xr, mids[b], xo, mids[b])
                seg(xo, mids[b], xo, mids[a])
                seg(xo, mids[a], xr, mids[a], head=True)
                loop_tag(xo, (mids[a] + mids[b]) / 2, rotate=True)
        else:
            ga = 0.5
            cw = (self.cw - ga * (n - 1)) / n
            tps = [self.P(st["title"], size=self.s["sub"] + 1, bold=True, color=self.c["primary"], tight=True)
                   for st in stages]
            th = max(self.measure([tp], cw) for tp in tps)
            pss = [paras_of(st) for st in stages]
            bh = max((self.measure(ps, cw - 2 * pad) if ps else 0) for ps in pss)
            ch = max(bh + 2 * pad, 1.0)
            ycard = y + pill_h + 0.12 + th + 0.15
            for j in range(n):
                x = ML + j * (cw + ga)
                pill(j, x, y)
                self.text(slide, x, y + pill_h + 0.12, cw, th, [tps[j]], name="heading")
                self.card(slide, x, ycard, cw, ch, fill=tint, name="card-stage")
                if pss[j]:
                    self.text(slide, x + pad, ycard + pad, cw - 2 * pad, ch - 2 * pad, pss[j], name="point")
                if j < n - 1:
                    arrow(x + cw + (ga - 0.24) / 2, ycard + ch / 2 - 0.16, 0.24, 0.32)
            y = ycard + ch
            if loop:                     # 回路画在卡片下面：从最后一步下来，向左，再向上回到第一步
                a, b = loop[0] - 1, loop[1] - 1
                xa, xb = ML + a * (cw + ga) + cw / 2, ML + b * (cw + ga) + cw / 2
                yl = y + 0.3
                seg(xb, y + 0.03, xb, yl)
                seg(xb, yl, xa, yl)
                seg(xa, yl, xa, y + 0.04, head=True)
                loop_tag((xa + xb) / 2, yl)
                y = yl + lab_h / 2
        if conclusion:
            cp = self.P(conclusion, size=self.s["sub"], bold=True, color=col)
            chh = self.measure([cp], self.cw - 0.5)
            y += 0.25 if loop and layout != "v" else 0.3
            self.card(slide, ML, y, self.cw, chh + 0.3, fill=band, name="card-banner")
            self.text(slide, ML + 0.25, y + 0.15, self.cw - 0.5, chh, [cp], name="body-conclusion")
            y += chh + 0.3
        if source:
            self.text(slide, ML, y + 0.1, self.cw, 0.3,
                      [self.P(f"{self.L['source']}{source}", size=self.s["source"], color=self.c["muted"])],
                      name="source")
            y += 0.4
        self._record("process", y - self.cy, self.cb - self.cy)
        return slide

    def table(self, title, header, rows, highlight=None, note=None, source=None, col_widths=None,
              size=None, lead=None, image=None, caption=None, marks=None, align=None, takeaway=None, notes=None):
        """表格页。highlight 给要强调的行号（从 0 起），该行加粗并用主色。
        marks: 单元格重点 {(行, 列): "key" / "fill" / "bold"}，行号从 0 起不含表头：key 鲜艳红加粗，
        fill 浅红底加粗（这一格是本页结论的依据），bold 只加粗。takeaway: 底部结论条。
        align: 每列对齐，如 "llcc"；默认第一列和长文字列左对齐，短的数字和词居中。
        size 不给时自动选：行少时字号往上加（最大到正文字号），表格不会只占半页、下面一片空白。

        image 给图片路径时，图放在表格下方（苹果风放在卡片里），占用表格和提示之间的空间。
        """
        slide = self._content("table", title, notes, takeaway)
        highlight = set(highlight or [])
        marks = marks or {}
        top = self.cy
        if lead:
            _, lh = self.text(slide, ML, top, self.cw, 0, [self.Sub(lead)], name="lead", fit=True)
            top += lh + 0.25
        bottom = self.cb - (self._note_h(note) + 0.25 if note else 0)
        if source:
            bottom -= 0.42
        avail = bottom - top
        lo = self.s["small"] + (1 if self.mode == "talk" else 0)
        pad = 0.1
        if size is None and not image:      # 行少就把字放大，最大到正文字号
            hi = min(self.s["body"], self.s["sub"] + 1)
            size = lo
            for cand in range(int(hi), int(lo), -1):
                lay = self._grid_layout(self.cw, header, rows, col_widths, cand, highlight, marks, align, pad)
                if sum(lay["heights"]) <= avail * 0.88:
                    size = cand
                    break
        size = size or lo
        lay = self._grid_layout(self.cw, header, rows, col_widths, size, highlight, marks, align, pad)
        total = sum(lay["heights"])
        extra = 0.0
        if not image and total < avail * 0.85:     # 还有富余时行距稍放宽，最多每行 0.12 英寸
            extra = min(0.12, (avail * 0.85 - total) / len(lay["heights"]))
        _, total = self._grid(slide, ML, top, self.cw, header, rows, size=size, highlight=highlight, marks=marks,
                              pad=pad, extra=extra, lay=lay)
        self._record("table", total, avail)
        if source:      # 来源紧跟在表格下面
            self.text(slide, ML, top + total + 0.1, self.cw, 0.32,
                      [self.P(f"{self.L['source']}{source}", size=self.s["source"], color=self.c["muted"])],
                      name="source")
        end = top + total + (0.42 if source else 0)
        if image:       # 表格下方放图：占满表格和底部提示之间的空间
            y0 = end + 0.2
            cap_h = 0.38 if caption else 0
            avail = bottom + (0.42 if source else 0) - y0 - cap_h
            if self.apple and not self.framed:
                self.card(slide, ML, y0, self.cw, avail, name="card-figure")
                self._image(slide, image, ML + 0.3, y0 + 0.2, self.cw - 0.6, avail - 0.4)
            else:
                self._image(slide, image, ML, y0, self.cw, avail)
            if caption:
                self.fig_no += 1
                cap = self.L["figure"].format(n=self.fig_no) + caption
                self.text(slide, ML, y0 + avail + 0.06, self.cw, 0.32,
                          [self.P(cap, size=self.s["caption"], color=self.c["muted"])], name="caption")
            self._record("table+image", 1.2, avail)      # 图至少要 1.2 英寸高才看得清
            end = y0 + avail + cap_h
        self._note_at(slide, note, end)
        self.pages[-1]["fill"] = round((end - self.cy) / max(self.cb - self.cy, 0.1), 2)
        return slide

    def chart(self, title, categories, series, kind="line", y_title=None, x_title=None,
              takeaway=None, source=None, labels=False, log_y=False, points=None, highlight=None,
              number_format="General", y_range=None, caption=None, notes=None):
        """原生图表页。series: {"名称": [数值…]}；kind: line / bar / barh / scatter。

        scatter 时 categories 忽略，series 的值写成 [(x, y), …]。points 是右侧的解读要点
        （旧写法 takeaway=[…] 列表也当作 points）。takeaway 给一句话时是底部结论条。
        highlight: 要标出的数据点 [(系列序号, 点序号), …]，涂成鲜艳红并在旁边标出数值。
        number_format: 数值格式，Python 写法（".2f"、".1%"、",.0f"），数据标签和 highlight 都用它。
        y_range=(下限, 上限) 固定纵轴范围；log_y=True 时纵轴用以 10 为底的对数坐标（收敛曲线、频率响应）。
        caption: 图下的灰色说明，写清每条线、每个点是什么，样本量和检验方法（研究汇报每张图都要有）。
        """
        if isinstance(takeaway, (list, tuple)):
            points, takeaway = list(takeaway), None
        slide = self._content("chart", title, notes, takeaway)
        bottom = self.cb
        if source:
            self.text(slide, ML, self.cb - 0.32, self.cw, 0.32,
                      [self.P(f"{self.L['source']}{source}", size=self.s["source"], color=self.c["muted"])],
                      name="source")
            bottom -= 0.42
        cw = self.cw * 0.64 if points else self.cw
        if caption:
            cap = self.P(caption, size=self.s["caption"] + 1, color=self.c["muted"])
            cap_h = self.measure([cap], cw)
            bottom -= cap_h + 0.06
            self.text(slide, ML, bottom + 0.06, cw, cap_h, [cap], name="caption")
        self._chart(slide, ML, self.cy, cw, bottom - self.cy, categories, series, kind=kind, y_title=y_title,
                    x_title=x_title, labels=labels, log_y=log_y, highlight=highlight, number_format=number_format,
                    y_range=y_range)
        if points:
            tx = ML + cw + 0.4
            paras = self._point_paras(points, size=self.s["sub"], sub=self.s["small"])
            self.text(slide, tx, self.cy, ML + self.cw - tx, bottom - self.cy, paras, name="body", anchor="m")
        return slide

    def _chart(self, slide, x, y, w, h, categories, series, kind="line", y_title=None, x_title=None, labels=False,
               log_y=False, highlight=None, number_format="General", y_range=None):
        """在 (x, y, w, h) 画一个原生图表，返回 chart 对象。"""
        if kind not in ("line", "bar", "barh", "scatter"):
            raise ValueError(f"kind={kind!r} 不认识，可以用 line、bar、barh、scatter")
        if kind == "scatter" and labels:
            raise ValueError("散点图不能整体加数据标签（labels=True）；要标出某个点用 highlight=[(系列序号, 点序号)]")
        if kind == "scatter":
            data = XyChartData()
            for name, pts in series.items():
                s = data.add_series(name)
                for px, py in pts:               # 不能叫 x、y：那是图表在页面上的位置
                    s.add_data_point(px, py)
            ctype = XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS
        else:
            data = CategoryChartData()
            data.categories = categories
            for name, vals in series.items():
                data.add_series(name, vals)
            ctype = {"line": XL_CHART_TYPE.LINE_MARKERS, "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
                     "barh": XL_CHART_TYPE.BAR_CLUSTERED}[kind]
        gf = slide.shapes.add_chart(ctype, _emu(x), _emu(y), _emu(w), _emu(h), data)
        gf.name = "chart"
        ch = gf.chart
        ch.font.size = Pt(self.s["caption"] + 1)
        ch.font.name = self.f["latin"]
        ch.font.color.rgb = RGBColor.from_string(self.c["muted"])
        # 线图直接在线尾标名字，不用图例；但几条线的终点挨得太近时标签会叠在一起，退回图例
        direct = False
        if kind == "line" and len(series) > 1:
            allv = [v for vals in series.values() for v in vals if v is not None]
            ends = sorted(vals[-1] for vals in series.values() if vals and vals[-1] is not None)
            span = (max(allv) - min(allv)) or 1 if allv else 1
            # 有的线最后一个点是空的就不在线尾标名字（标签没地方放），用图例
            direct = len(ends) == len(series) and min(b - a for a, b in zip(ends, ends[1:])) > 0.08 * span
            # 要高亮的点正好是某条线的最后一个点时，线名和数值抢同一个标签：这时用图例
            vals = list(series.values())
            if any(pi == len(vals[si]) - 1 for si, pi in highlight or []):
                direct = False
        room = 0
        if direct:           # 线尾的名字写在绘图区右边，先量最长的名字有多宽；超过图宽三成就不值得让，用图例
            room = max(metrics.text_width(str(n), self.s["caption"] + 1, self.f["ea"], self.f["latin"], True)
                       for n in series) / 72 + 0.22
            direct = room <= 0.3 * w
        ch.has_legend = len(series) > 1 and not direct
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.TOP
            ch.legend.include_in_layout = False
        palette = ([self.c["art"][(self._hi + j) % len(self.c["art"])][0] for j in range(len(self.c["art"]))]
                   if self._art_on else self.c["chart"])      # 苹果风：从本章色相开始依次取，不用暖色
        for k, s in enumerate(ch.plots[0].series):
            col = RGBColor.from_string(palette[k % len(palette)])
            if kind in ("bar", "barh"):
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = col
            else:
                s.format.line.color.rgb = col
                s.format.line.width = Pt(2.25)
                s.smooth = False
                if kind == "line":
                    s.marker.size = 6
                    s.marker.format.fill.solid()
                    s.marker.format.fill.fore_color.rgb = col
                    s.marker.format.line.color.rgb = col
                if direct:
                    name = list(series.keys())[k]
                    dl = s.points[len(list(series.values())[k]) - 1].data_label
                    dl.has_text_frame = True
                    dl.text_frame.text = name
                    dl.text_frame.word_wrap = False           # 名字长也不折成两行
                    dl.position = XL_LABEL_POSITION.RIGHT
                    r = dl.text_frame.paragraphs[0].runs[0]
                    r.font.size = Pt(self.s["caption"] + 1)
                    r.font.bold = True
                    r.font.color.rgb = col
        if kind in ("bar", "barh"):
            ch.plots[0].gap_width = 80
        if labels:
            ch.plots[0].has_data_labels = True
            ch.plots[0].data_labels.font.size = Pt(self.s["caption"])
        va, ca = ch.value_axis, ch.category_axis
        if log_y:
            sc = va._element.find(qn("c:scaling"))
            lb = etree.SubElement(sc, qn("c:logBase"))
            lb.set("val", "10")
            sc.remove(lb)
            sc.insert(0, lb)
            va.tick_labels.number_format = "0E+0"
            va.tick_labels.number_format_is_linked = False
            from pptx.enum.chart import XL_AXIS_CROSSES
            va.crosses = XL_AXIS_CROSSES.MINIMUM      # 横轴放在最底下（对数轴默认穿过 10⁰）
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = RGBColor.from_string(self.c["line"])
        va.major_gridlines.format.line.width = Pt(0.5)
        va.format.line.fill.background()
        ca.format.line.color.rgb = RGBColor.from_string(self.c["line"])
        if kind != "scatter":
            ca.has_major_gridlines = False
        for ax, t in ((va, y_title), (ca, x_title)):
            if t:
                ax.has_title = True
                ax.axis_title.text_frame.text = t
                r = ax.axis_title.text_frame.paragraphs[0].runs[0]
                r.font.size = Pt(self.s["caption"])
                r.font.bold = False
                r.font.color.rgb = RGBColor.from_string(self.c["muted"])
        # 图表里的中文也用正文中文字体
        for rpr in ch._chartSpace.iter(qn("a:defRPr"), qn("a:rPr")):
            if rpr.find(qn("a:ea")) is None:
                ea = etree.SubElement(rpr, qn("a:ea"))
                ea.set("typeface", self.f["ea"])
                lat = rpr.find(qn("a:latin"))
                if lat is not None:
                    lat.addnext(ea)
        if highlight:        # 关键数据点：鲜艳红，旁边标数值
            vivid = RGBColor.from_string(self.c.get("vivid", "FF3B30"))
            vals = list(series.values())
            for si, pi in highlight:
                ser = ch.plots[0].series[si]
                pt = ser.points[pi]
                if kind in ("bar", "barh"):
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = vivid
                else:
                    pt.marker.size = 9
                    pt.marker.format.fill.solid()
                    pt.marker.format.fill.fore_color.rgb = vivid
                    pt.marker.format.line.color.rgb = vivid
                v = vals[si][pi]
                v = v[1] if isinstance(v, (tuple, list)) else v
                dl = pt.data_label
                dl.has_text_frame = True
                dl.text_frame.text = format(v, "") if number_format == "General" else format(v, number_format)
                dl.position = XL_LABEL_POSITION.OUTSIDE_END if kind in ("bar", "barh") else XL_LABEL_POSITION.ABOVE
                r = dl.text_frame.paragraphs[0].runs[0]
                r.font.size = Pt(self.s["caption"] + 2)
                r.font.bold = True
                r.font.color.rgb = vivid
        if y_range:          # 纵轴范围（例如相关系数取 -0.2 到 1）
            if y_range[0] is not None:
                va.minimum_scale = y_range[0]
            if y_range[1] is not None:
                va.maximum_scale = y_range[1]
        if kind in ("bar", "barh") and any(v is not None and v < 0 for vals in series.values() for v in vals):
            from pptx.enum.chart import XL_TICK_LABEL_POSITION
            ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW     # 有负值时类别名放到最下面，不压在负的柱子上
        if labels and number_format != "General":
            ch.plots[0].data_labels.number_format = _excel_fmt(number_format)
            ch.plots[0].data_labels.number_format_is_linked = False
        if direct:
            self._plot_room(ch, w, h, room, bool(y_title), bool(x_title))
        return ch

    def _plot_room(self, ch, w, h, right, y_title, x_title):
        """把绘图区（连同坐标轴刻度）收窄，在右边空出 right 英寸给线尾的名字。

        不让出位置的话，绘图区会一直铺到图的右边缘，PowerPoint 只好把名字往左挤，正好压在最后一个数据点上。
        坐标轴标题不算在绘图区里，由 PowerPoint 自己摆在图的左边和下边，这里按字号给它们留位置。
        """
        pad = 0.12 + self.s["caption"] / 72 * 1.3
        left, bottom, top = (pad if y_title else 0.08), (pad if x_title else 0.08), 0.10
        pa = ch._chartSpace.chart.plotArea
        lay = pa.find(qn("c:layout"))
        if lay is None:
            lay = etree.Element(qn("c:layout"))
            pa.insert(0, lay)
        for old in list(lay):
            lay.remove(old)
        ml = etree.SubElement(lay, qn("c:manualLayout"))
        for tag, val in (("layoutTarget", "outer"), ("xMode", "edge"), ("yMode", "edge"),
                         ("x", left / w), ("y", top / h), ("w", (w - left - right) / w), ("h", (h - top - bottom) / h)):
            etree.SubElement(ml, qn("c:" + tag)).set("val", val if isinstance(val, str) else "%.4f" % val)

    def statement(self, text, support=None, notes=None):
        """核心结论页：整页只说一句话。"""
        slide = self._new_slide("statement")
        self._footer(slide)
        self._note(slide, notes)
        x, w = ML + 0.4, self.cw - 0.8
        tp = self.P(text, size=self.s["section"], bold=True, color=self.c["primary"], spacing=1.0,
                    font="title")
        th = self.measure([tp], w)
        sp = [self.Sub(s, color=self.c["muted"], after=6) for s in (support or [])]
        sh = self.measure(sp, w) if sp else 0
        y = (H - th - sh - 0.4) / 2
        self.text(slide, x, y, w, th, [tp], name="statement")
        if sp:
            self.text(slide, x, y + th + 0.4, w, sh, sp, name="body")
        return slide

    def summary(self, points, title=None, contact=None, icons=None, notes=None):
        """结论页：2–4 条带编号的结论。答疑时一直停在这页，所以不要在后面加「谢谢」页。
        icons（苹果风）：每张卡片右上角一个图标，和编号同色。"""
        self.section_name = ""          # 结论页不属于最后一章
        self.part = 0                   # 装饰回到第一个色相
        slide = self._content("summary", title or self.L["conclusions"], notes)
        bottom = self.cb
        if contact:
            cp = self.P(contact, size=self.s["small"], color=self.c["muted"])
            ch = self.measure([cp], self.cw)
            self.text(slide, ML, self.cb - ch, self.cw, ch, [cp], name="contact")
            bottom = self.cb - ch - 0.3
        if self.apple and 2 <= len(points) <= 6:   # 苹果风：Bento 卡片，每张一个大号编号
            cols = 2 if len(points) in (2, 4) else 3        # 3、5、6 条用三列，不留空格子
            rows = -(-len(points) // cols)
            gap = 0.15
            cw = (self.cw - gap * (cols - 1)) / cols
            chh = (bottom - self.cy - gap * (rows - 1)) / rows
            y0 = self.cy
            if rows == 1:                # 只有一行时卡片按内容定高，在正文区里上下居中，不拉成细长条
                need = max(self.measure([self.P(pt, size=self.s["sub"] + 1)], cw - 0.7) for pt in points) + 1.4
                if need < chh:
                    y0, chh = self.cy + (chh - need) / 2, need
            for k, pt in enumerate(points):
                r, c = divmod(k, cols)
                x, y = ML + c * (cw + gap), y0 + r * (chh + gap)
                self.card(slide, x, y, cw, chh, name="card-sum")
                col = self.c["art"][k % len(self.c["art"])][0] if self._art_on else self.c["accent"]
                self.text(slide, x + 0.35, y + 0.25, 1.2, 0.8,
                          [self.P(str(k + 1), size=40, bold=True, tight=True, color=col)], name="num")
                if icons and k < len(icons) and icons[k]:
                    self._icon(slide, icons[k], x + cw - 0.35 - 0.55, y + 0.35, 0.55, color=col)
                self.text(slide, x + 0.35, y + 1.05, cw - 0.7, chh - 1.3,
                          [self.P(pt, size=self.s["sub"] + 1, color=self.c["text"])], name="body")
            return slide
        paras = [self.P(p, size=self.s["body"], bullet="num", after=16, spacing=1.05) for p in points]
        self.text(slide, ML, self.cy + 0.1, self.cw, bottom - self.cy - 0.1, paras, name="body")
        return slide

    def closing(self, title, subtitle=None, lines=None, photo=None, notes=None):
        """结尾页：苹果风是黑底页（可整页放照片，左侧压暗），论文风是白底大字。

        适合复习讲义、课件：写清这份材料讲到哪里、接下来是什么。会议报告仍以结论页收尾，不要加。
        """
        dark = self.style == "apple"
        s = self._new_slide("cover" if self.framed else "closing", dark=dark)
        x, w = ML + 0.3, self.cw - 0.6
        ph = self._photo_spec(photo) if self.apple else None
        if ph:
            self._photo_full(s, ph)
            w = 6.6
        fg = self.c["dark_text"] if dark else self.c["primary"]
        mut = (self.ON_PHOTO if ph else self.c["dark_muted"]) if dark else self.c["muted"]
        self.text(s, x, 2.2, w, 0.45, [self.P(self.short, size=self.s["sub"] + 2, bold=True,
                  color=self.c["art"][0][1] if self._art_on else self.c["accent"])], name="eyebrow")
        tp = self.P(title, size=self.s["section"], color=fg, bold=True, font="title", tight=self.apple,
                    spacing=0.95)
        _, th = self.text(s, x, 2.7, w, 0, [tp], name="title", fit=True)
        y = 2.7 + th + 0.25
        if subtitle:
            _, sh = self.text(s, x, y, w, 0, [self.Sub(subtitle, size=self.s["sub"] + 2, color=mut)],
                              name="subtitle", fit=True)
            y += sh + 0.3
        if lines:
            paras = [self.P(t, size=self.s["small"] + 1, color=mut, after=6) for t in lines]
            self.text(s, x, y, w, 0, paras, name="body", fit=True)
        if self.logo:                    # 和封面一样放在右下角，深色页用白色版
            self._place_logo(s, W - MR - 0.3, 6.6 - 0.5, 0.5, white=dark)
        self._note(s, notes)
        return s

    def image_credits(self, title=None, notes=None):
        """图片来源页：列出全套照片的署名，放在参考文献后面。photo_credits="slide" 时 save() 自动加。"""
        if not self._all_credits:
            return None
        slide = self._content("credits", title or self.L["credits"], notes)
        paras = [self.P(c, size=self.s["caption"] + 1, after=6, color=self.c["text"]) for c in self._all_credits]
        self.text(slide, ML, self.cy, self.cw, self.cb - self.cy, paras, name="refs")
        return slide

    def references(self, items, title=None, notes=None):
        """参考文献页，悬挂缩进。items 按所在领域的格式写好（IEEE、APA、GB/T 7714…）。"""
        self.section_name = ""
        self.part = 0
        slide = self._content("references", title or self.L["references"], notes)
        size = self.s["caption"] + 1
        paras = [self.P(f"[{k + 1}]{self.L['gap']}{it}", size=size, bullet="hang", after=8,
                        color=self.c["text"]) for k, it in enumerate(items)]
        self.text(slide, ML, self.cy, self.cw, self.cb - self.cy, paras, name="refs")
        return slide

    # ------------------------------------------------------------ 保存
    def save(self, path):
        path = os.path.abspath(path)
        self._close_page()
        first = not getattr(self, "_finished", False)        # 收尾的事只做一次，再保存一遍也不会重复
        self._finished = True
        if first and self.photo_credits == "slide" and self._all_credits:
            self.image_credits()
        for page, lines in (self._credit_notes.items() if first else ()):      # 照片署名写进那一页的讲稿备注
            tf = self.prs.slides[page - 1].notes_slide.notes_text_frame
            tf.text = (tf.text + "\n\n" if tf.text.strip() else "") + "\n".join(lines)
        self._set_theme_fonts()        # 备注母版的主题是写讲稿时才生成的，保存前再填一次字体
        total = self.n
        for slide in self.prs.slides:          # 页码写成「6 / 16」
            for shp in slide.shapes:
                if shp.name == "pagenum":
                    p = shp.text_frame._txBody.find(qn("a:p"))
                    fld = p.find(qn("a:fld"))
                    for old in p.findall(qn("a:r")):          # 上一次保存时写的「 / 总页数」
                        p.remove(old)
                    r = etree.fromstring(f'<a:r xmlns:a="{NS_A}">'
                                         f'{self._rpr(self.s["footer"], self.c["muted"], False, self.f["ea"], self.f["latin"], "1")}'
                                         f'<a:t> / {total}</a:t></a:r>')
                    fld.addnext(r)
        cp = self.prs.core_properties
        cp.title, cp.author, cp.last_modified_by = self.title, self.author, self.author
        cp.created = cp.modified = datetime.datetime.now().replace(microsecond=0)
        cp.revision, cp.comments = 1, "Made with scholar-slides"
        self.prs.save(path)
        budget = WORD_BUDGET[self.mode]
        report = {"file": path, "mode": self.mode, "lang": self.lang, "style": self.style, "word_budget": budget,
                  "pages": [], "overflow": self.log, "widows": self.widows}
        for k, pg in enumerate(self.pages, 1):
            report["pages"].append({"page": k, "kind": pg["kind"], "words": round(pg["words"]),
                                    "over_budget": pg["words"] > budget, "takeaway": pg.get("takeaway"),
                                    "fill": pg.get("fill"), "col_fill": pg.get("col_fill")})
        report["font_fallback"] = sorted(metrics.MISSING)
        side = os.path.splitext(path)[0] + ".layout.json"
        with open(side, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=1)
        _say(f"已生成 {path}（{self.n} 页）")
        if metrics.MISSING:
            _say("  ℹ 没找到这些字体的文件，字宽按近似值估算（偏保守）：" + "、".join(sorted(metrics.MISSING)) +
                 "。放不放得下更要看渲染图；装上 Office 的字体，或同宽的 Liberation、Carlito、Caladea 会更准")
        for o in self.log:
            if o.get("dim") == "w":
                _say(f"  ⚠ 第 {o['page']} 页 {o['element']} 里的公式太宽：约 {o['need_in']} 英寸，文本框只有 {o['have_in']} 英寸")
            else:
                _say(f"  ⚠ 第 {o['page']} 页 {o['element']} 放不下：需要 {o['need_in']} 英寸，只有 {o['have_in']} 英寸")
        for o in self.widows:
            fix = "改写一下标题" if o["element"] in ("title", "statement", "heading") else "改写这句或调一下宽度"
            _say(f"  ⚠ 第 {o['page']} 页 {o['element']} 最后一行只剩「{o['last_line']}」，{fix}")
        for pg in report["pages"]:
            if pg["over_budget"]:
                _say(f"  ⚠ 第 {pg['page']} 页正文约 {pg['words']} 词，超过每页 {budget} 词的上限")
        return path


__all__ = ["Deck", "TexError"]
