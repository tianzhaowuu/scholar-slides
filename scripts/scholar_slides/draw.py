"""画课件插图的小工具：电路、单线图、相量图、函数曲线。输出透明底 PNG，放进苹果风的卡片里。

    from scholar_slides.draw import Canvas
    c = Canvas(1800, 1100, theme="apple", hue=0)        # hue：第几章的色相（0 蓝、1 青绿、2 靛蓝、3 天蓝）
    c.bus((400, 500), 220, label="Bus 1")
    c.impedance((400, 500), (1300, 500), "Z = j0.1 pu")
    c.math((400, 380), r"V_1 = 1.0", anchor="c")
    c.save("figures/two_bus.png")

颜色：c.S 本章深色，c.L 本章亮色，c.ink 正文色，c.mute 灰色，c.hue(k) 第 k 个色相（深色）。
math() 接受一个很小的写法：字母是斜体，数字和符号是正体，_x / _{..} 下标，^x / ^{..} 上标，
\\bar{V} 上加横线，\\rm{…} 正体文字（单词、单位）。希腊字母直接写 Unicode（δ θ φ ω）。单位和说明文字用 text()。
不用 matplotlib，只要 Pillow。

字号要按图最后在页面上的尺寸算：画布宽 W 像素、在页面上占 w 英寸时，n 像素的字约等于
n × w / W × 72 磅。正文级标注要 ≥ 11 磅：1900 像素宽的图放到 4.6 英寸宽时，字至少 60 像素。
"""
from __future__ import annotations

import functools
import math as _m
import os

from PIL import Image, ImageDraw, ImageFont

from . import metrics
from .themes import THEMES

# 字体候选：前面的找不到就用后面的（Office 自带 → macOS / Windows 系统字体 → Linux 常见的开源字体）
_SANS = {False: ("arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"),
         True: ("arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf")}
_CJK = {False: ("msyh.ttc", "PingFang.ttc", "Hiragino Sans GB.ttc", "STHeiti Light.ttc", "NotoSansCJK-Regular.ttc",
                "NotoSansCJKsc-Regular.otf", "wqy-microhei.ttc", "simhei.ttf"),
        True: ("msyhbd.ttc", "PingFang.ttc", "Hiragino Sans GB.ttc", "STHeiti Medium.ttc", "NotoSansCJK-Bold.ttc",
               "NotoSansCJKsc-Bold.otf", "wqy-microhei.ttc", "simhei.ttf")}
_MATH_ITALIC = ("Cambriai.ttf", "timesi.ttf", "Times New Roman Italic.ttf", "LiberationSerif-Italic.ttf",
                "DejaVuSerif-Italic.ttf")
_MATH_ROMAN = ("Cambria.ttc", "times.ttf", "Times New Roman.ttf", "LiberationSerif-Regular.ttf", "DejaVuSerif.ttf")


@functools.lru_cache(maxsize=None)
def _font(names, size):
    """按候选顺序找第一个装了的字体。都没有时用 Pillow 自带的字体（没有汉字）。"""
    for name in ((names,) if isinstance(names, str) else names):
        path = metrics._find(name)
        if path:
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size)       # Pillow 10.1 起可以指定字号
    except TypeError:
        return ImageFont.load_default()


def _has_cjk(s):
    return bool(metrics.CJK_RE.search(s or ""))


def _rgb(hexs, alpha=255):
    return tuple(int(hexs[i:i + 2], 16) for i in (0, 2, 4)) + (alpha,)


class Canvas:
    def __init__(self, w, h, theme="apple", hue=0):
        c = THEMES[theme]
        arts = c.get("art") or [(c["accent"], c["accent"], c["tint"])]
        self._arts = arts
        self.S = _rgb(arts[hue % len(arts)][0])
        self.L = _rgb(arts[hue % len(arts)][1])
        self.ink = _rgb(c["text"])
        self.mute = _rgb(c["muted"])
        self.grid = _rgb(c["line"])
        self.paper = (0, 0, 0, 0)
        self.im = Image.new("RGBA", (w, h), self.paper)
        self.d = ImageDraw.Draw(self.im)

    def hue(self, k, light=False):
        return _rgb(self._arts[k % len(self._arts)][1 if light else 0])

    # ------------------------------------------------------------ 文字
    def text(self, xy, s, size=40, color=None, bold=False, anchor="ls"):
        """普通文字：西文用 Arial，有汉字时整句用微软雅黑（没有就用系统自带的黑体）。
        anchor 用 Pillow 的写法：l/m/r + a/m/s/d，默认左对齐、基线。"""
        f = _font((_CJK if _has_cjk(s) else _SANS)[bool(bold)], size)
        self.d.text(xy, s, font=f, fill=color or self.ink, anchor=anchor)

    def _parse(self, spec):
        out, i = [], 0

        def group(j):
            if j < len(spec) and spec[j] == "{":
                k, depth = j + 1, 1
                while k < len(spec) and depth:
                    depth += {"{": 1, "}": -1}.get(spec[k], 0)
                    k += 1
                return spec[j + 1:k - 1], k
            return (spec[j], j + 1) if j < len(spec) else ("", j)

        while i < len(spec):
            ch = spec[i]
            if spec.startswith("\\rm", i):          # \rm{…}：正体文字（单词、单位）
                g, i = group(i + 3)
                out.append(("r", g))
                continue
            if spec.startswith("\\bar", i):
                g, i = group(i + 4)
                out.append(("bar", self._parse(g)))
                continue
            if ch in "_^":
                g, i = group(i + 1)
                out.append(("sub" if ch == "_" else "sup", self._parse(g)))
                continue
            kind = "i" if (ch.isalpha() and ch not in "°") else "r"
            if out and out[-1][0] == kind and isinstance(out[-1][1], str):
                out[-1] = (kind, out[-1][1] + ch)
            else:
                out.append((kind, ch))
            i += 1
        return out

    def _fonts(self, size):
        return _font(_MATH_ITALIC, size), _font(_MATH_ROMAN, size)

    def _pick(self, kind, txt, size):
        """式子里的一段用哪个字体：有汉字的（\\rm{节点}）用中文字体，字母斜体，其他正体。"""
        if _has_cjk(txt):
            return _font(_CJK[False], size)
        fi, fr = self._fonts(size)
        return fi if kind == "i" else fr

    def _measure(self, items, size):
        w = 0.0
        for kind, val in items:
            if kind in ("i", "r"):
                txt = val.replace("-", "−") if kind == "r" else val
                w += self.d.textlength(" " + txt + " " if txt in "=+−" else txt, font=self._pick(kind, txt, size))
            elif kind in ("sub", "sup"):
                w += self._measure(val, int(size * 0.65))
            elif kind == "bar":
                w += self._measure(val, size)
        return w

    def _render(self, x, y, items, size, color):
        for kind, val in items:
            if kind in ("i", "r"):
                txt = val.replace("-", "−") if kind == "r" else val
                if txt in "=+−" and kind == "r":
                    txt = " " + txt + " "
                f = self._pick(kind, txt, size)
                self.d.text((x, y), txt, font=f, fill=color, anchor="ls")
                x += self.d.textlength(txt, font=f)
            elif kind == "sub":
                x = self._render(x + size * 0.02, y + size * 0.22, val, int(size * 0.65), color)
            elif kind == "sup":
                x = self._render(x + size * 0.02, y - size * 0.42, val, int(size * 0.65), color)
            elif kind == "bar":
                w = self._measure(val, size)
                bx = x + size * 0.08
                self.d.line([(bx, y - size * 0.78), (x + w + size * 0.04, y - size * 0.78)], fill=color,
                            width=max(2, size // 18))
                x = self._render(x, y, val, size, color)
        return x

    def math(self, xy, spec, size=56, color=None, anchor="l"):
        """数学式标注。xy 是基线位置；anchor 为 l / c / r。"""
        items = self._parse(spec)
        w = self._measure(items, size)
        x = xy[0] - {"l": 0, "c": w / 2, "r": w}[anchor]
        self._render(x, xy[1], items, size, color or self.ink)
        return w

    # ------------------------------------------------------------ 图形元素
    def line(self, pts, color=None, width=6, dash=None):
        color = color or self.ink
        if not dash:
            self.d.line(pts, fill=color, width=width, joint="curve")
            return
        for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
            L = _m.hypot(x1 - x0, y1 - y0)
            n = max(1, int(L // (dash * 2)))
            for k in range(n):
                a, b = k * 2 * dash / L, min(1, (k * 2 + 1) * dash / L)
                self.d.line([(x0 + (x1 - x0) * a, y0 + (y1 - y0) * a), (x0 + (x1 - x0) * b, y0 + (y1 - y0) * b)],
                            fill=color, width=width)

    def arrow(self, p0, p1, color=None, width=8, head=34):
        color = color or self.ink
        ang = _m.atan2(p1[1] - p0[1], p1[0] - p0[0])
        base = (p1[0] - head * 0.8 * _m.cos(ang), p1[1] - head * 0.8 * _m.sin(ang))
        self.d.line([p0, base], fill=color, width=width)
        left = (p1[0] - head * _m.cos(ang - 0.42), p1[1] - head * _m.sin(ang - 0.42))
        right = (p1[0] - head * _m.cos(ang + 0.42), p1[1] - head * _m.sin(ang + 0.42))
        self.d.polygon([p1, left, right], fill=color)

    def circle(self, c, r, outline=None, width=6, fill=None):
        self.d.ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], outline=outline, width=width, fill=fill)

    def dot(self, c, r=12, color=None):
        self.circle(c, r, outline=None, fill=color or self.S)

    def arc(self, c, r, a0, a1, color=None, width=4):
        """角度标注弧，角度按数学习惯（逆时针为正，单位度）。"""
        self.d.arc([c[0] - r, c[1] - r, c[0] + r, c[1] + r], start=-a1, end=-a0, fill=color or self.mute,
                   width=width)

    def bus(self, c, length=240, color=None, width=18, vertical=False, label=None, label_pos="above"):
        """母线：一根粗短线。"""
        color = color or self.ink
        x, y = c
        if vertical:
            self.d.line([(x, y - length / 2), (x, y + length / 2)], fill=color, width=width)
        else:
            self.d.line([(x - length / 2, y), (x + length / 2, y)], fill=color, width=width)
        if label:
            dy = -46 if label_pos == "above" else 72
            self.text((x, y + dy), label, size=40, bold=True, color=self.ink, anchor="ms")

    def impedance(self, p0, p1, label=None, color=None, width=6, box=(150, 56), label_side=-1):
        """线路：一条线，中间一个圆角方框表示阻抗，label 写在方框旁边。"""
        color = color or self.ink
        self.d.line([p0, p1], fill=color, width=width)
        mx, my = (p0[0] + p1[0]) / 2, (p0[1] + p1[1]) / 2
        ang = _m.atan2(p1[1] - p0[1], p1[0] - p0[0])
        bw, bh = box
        pts = []
        for sx, sy in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
            px, py = sx * bw / 2, sy * bh / 2
            pts.append((mx + px * _m.cos(ang) - py * _m.sin(ang), my + px * _m.sin(ang) + py * _m.cos(ang)))
        self.d.polygon(pts, fill=(255, 255, 255, 255), outline=color, width=width)
        if label:
            nx, ny = -_m.sin(ang) * label_side, _m.cos(ang) * label_side
            off = bh / 2 + 34
            self.math((mx + nx * off, my + ny * off + 18), label, size=48, anchor="c", color=self.ink)

    def generator(self, c, r=64, color=None, width=6):
        color = color or self.S
        self.circle(c, r, outline=color, width=width)
        pts = [(c[0] - r * 0.55 + k * r * 1.1 / 40, c[1] - r * 0.3 * _m.sin(k / 40 * 2 * _m.pi)) for k in range(41)]
        self.d.line(pts, fill=color, width=width - 1, joint="curve")

    def load(self, top, length=170, color=None, width=8):
        self.arrow(top, (top[0], top[1] + length), color=color or self.S, width=width, head=40)

    # ------------------------------------------------------------ 坐标图
    def axes(self, box, xlim, ylim, xticks=(), yticks=(), xlabel=None, ylabel=None, tick_fmt="{:g}",
             grid=True):
        """box=(左, 上, 右, 下) 像素；返回一个把数据坐标变成像素的函数。"""
        x0, y0, x1, y1 = box
        fx = lambda v: x0 + (v - xlim[0]) / (xlim[1] - xlim[0]) * (x1 - x0)
        fy = lambda v: y1 - (v - ylim[0]) / (ylim[1] - ylim[0]) * (y1 - y0)
        if grid:
            for t in yticks:
                self.d.line([(x0, fy(t)), (x1, fy(t))], fill=self.grid, width=2)
        self.d.line([(x0, y1), (x1 + 20, y1)], fill=self.mute, width=4)
        self.d.line([(x0, y1), (x0, y0 - 20)], fill=self.mute, width=4)
        for t in xticks:
            self.d.line([(fx(t), y1), (fx(t), y1 + 12)], fill=self.mute, width=3)
            self.text((fx(t), y1 + 64), tick_fmt.format(t), size=48, color=self.mute, anchor="ms")
        for t in yticks:
            self.text((x0 - 22, fy(t) + 16), tick_fmt.format(t), size=48, color=self.mute, anchor="rs")
        if xlabel:
            self.text(((x0 + x1) / 2, y1 + 140), xlabel, size=50, color=self.mute, anchor="ms")
        if ylabel:
            self.math((x0 - 10, y0 - 50), ylabel, size=56, color=self.mute, anchor="c")
        return lambda x, y: (fx(x), fy(y))

    def curve(self, to_px, pts, color=None, width=8, dash=None):
        self.line([to_px(x, y) for x, y in pts], color=color or self.S, width=width, dash=dash)

    # ------------------------------------------------------------ 输出
    def save(self, path, pad=24):
        """裁掉四周透明空白后保存。"""
        bbox = self.im.getchannel("A").getbbox()
        im = self.im
        if bbox:
            im = im.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad),
                          min(im.width, bbox[2] + pad), min(im.height, bbox[3] + pad)))
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        im.save(path)
        return path
