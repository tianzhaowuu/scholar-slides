"""按真实字体的字宽估算文字排版：一行能放多少字、折几行、占多高。

字体文件优先用 Mac 版 Office 自带的那一份（微软雅黑、Arial、宋体…），
这样估算和 PowerPoint 实际排版用的是同一套字宽。找不到字体时退回近似值
（汉字 1em、西文约 0.55em）。
"""
from __future__ import annotations

import functools
import os
import re

FONT_DIRS = [
    "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts",   # macOS：Office 自带的字体
    "/Library/Fonts",
    os.path.expanduser("~/Library/Fonts"),
    "/System/Library/Fonts",
    "/System/Library/Fonts/Supplemental",
    "C:/Windows/Fonts",                                                     # Windows
    os.path.expandvars("%LOCALAPPDATA%/Microsoft/Windows/Fonts"),
]
# Linux 的字体放在子文件夹里（如 /usr/share/fonts/truetype/msttcorefonts），要往下找
FONT_TREES = ["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
              os.path.expanduser("~/.local/share/fonts")]
if os.environ.get("SCHOLAR_SLIDES_NO_FONTS"):      # 测试用：假装一个字体都没装，字宽走近似值（没装 Office 的 Linux 就是这样）
    FONT_DIRS, FONT_TREES = [], []
# (字体名, 是否粗体) → (文件名, ttc 序号)
FONT_FILES = {
    ("微软雅黑", False): ("msyh.ttc", 0), ("微软雅黑", True): ("msyhbd.ttc", 0),
    ("Microsoft YaHei", False): ("msyh.ttc", 0), ("Microsoft YaHei", True): ("msyhbd.ttc", 0),
    ("宋体", False): ("Simsun.ttc", 0), ("宋体", True): ("Simsun.ttc", 0),
    ("黑体", False): ("SimHei.ttf", None), ("黑体", True): ("SimHei.ttf", None),
    ("楷体", False): ("Kaiti.ttf", None), ("楷体", True): ("Kaiti.ttf", None),
    ("Arial", False): ("arial.ttf", None), ("Arial", True): ("arialbd.ttf", None),
    ("Times New Roman", False): ("times.ttf", None), ("Times New Roman", True): ("timesbd.ttf", None),
    ("Calibri", False): ("calibri.ttf", None), ("Calibri", True): ("calibrib.ttf", None),
    ("Cambria", False): ("Cambria.ttc", 0), ("Cambria", True): ("Cambriab.ttf", None),
    ("Cambria Math", False): ("Cambria.ttc", 1), ("Cambria Math", True): ("Cambria.ttc", 1),
    ("等线", False): ("Deng.ttf", None), ("等线", True): ("Dengb.ttf", None),
    ("DengXian", False): ("Deng.ttf", None), ("DengXian", True): ("Dengb.ttf", None),
    ("Century Gothic", False): ("Century Gothic.ttf", None), ("Century Gothic", True): ("Century Gothic Bold.ttf", None),
    ("Gill Sans MT", False): ("Gill Sans MT.ttf", None), ("Gill Sans MT", True): ("Gill Sans MT Bold.ttf", None),
}
# 没装 Office 时的替代字体，(常规, 粗体)。Liberation Sans / Serif、Carlito、Caladea 的字宽和 Arial、Times New Roman、
# Calibri、Cambria 一一对应（LibreOffice 也是拿它们顶替），所以估出来的折行和原字体一样。再往后是系统自带的近似字体。
SUBSTITUTES = {
    "Arial": [("Arial.ttf", "Arial Bold.ttf"), ("LiberationSans-Regular.ttf", "LiberationSans-Bold.ttf"),
              ("Helvetica.ttc", "Helvetica.ttc"), ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf")],
    "Times New Roman": [("Times New Roman.ttf", "Times New Roman Bold.ttf"),
                        ("LiberationSerif-Regular.ttf", "LiberationSerif-Bold.ttf"),
                        ("DejaVuSerif.ttf", "DejaVuSerif-Bold.ttf")],
    "Calibri": [("Carlito-Regular.ttf", "Carlito-Bold.ttf")],
    "Cambria": [("Caladea-Regular.ttf", "Caladea-Bold.ttf")],
}
MISSING = set()        # 连替代字体都没找到、只能按近似字宽估算的字体名
SUBSTITUTED = {}       # 字体名 → 实际用来量字宽的替代字体文件

# 中文字体在 PowerPoint 里的单倍行高（em）。微软雅黑的上下伸部很大，单倍行距约 1.32 倍字号
LINE_EM = {"微软雅黑": 1.32, "Microsoft YaHei": 1.32, "宋体": 1.14, "黑体": 1.14, "楷体": 1.14,
           "Arial": 1.15, "Calibri": 1.22, "Times New Roman": 1.11, "Cambria": 1.17,
           "等线": 1.05, "DengXian": 1.05, "Century Gothic": 1.23, "Gill Sans MT": 1.16}

# 只算真正的中日韩字符和全角标点；弯引号、破折号按西文处理（英文稿里它们用西文字体排）
CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]")
NO_START = set("，。、；：！？）》」』】〕〉”’%‰·…—～,.;:!?)]}°′″")
NO_END = set("（《「『【〔〈“‘([{")


@functools.lru_cache(maxsize=1)
def _tree_index():
    """Linux 字体目录里所有字体文件：小写文件名 → 路径。"""
    idx = {}
    for root in FONT_TREES:
        for dirpath, _, files in os.walk(root):
            for f in files:
                idx.setdefault(f.lower(), os.path.join(dirpath, f))
    return idx


def _find(fname):
    for d in FONT_DIRS:
        p = os.path.join(d, fname)
        if os.path.exists(p):
            return p
        if os.path.isdir(d):  # 大小写不敏感地再找一次
            low = fname.lower()
            for f in os.listdir(d):
                if f.lower() == low:
                    return os.path.join(d, f)
    return _tree_index().get(fname.lower())


@functools.lru_cache(maxsize=None)
def _font(name, bold):
    spec = FONT_FILES.get((name, bold))
    if not spec:
        return None
    cands = [(spec[0], spec[1], False)] + [(pair[1 if bold else 0], None, True) for pair in SUBSTITUTES.get(name, [])]
    for fname, index, substitute in cands:
        path = _find(fname)
        if not path:
            continue
        try:
            from fontTools.ttLib import TTCollection, TTFont
            f = TTCollection(path).fonts[index or 0] if path.lower().endswith(".ttc") else TTFont(path, lazy=True)
            cmap = f.getBestCmap()
            hmtx = dict(f["hmtx"].metrics)
            upm = f["head"].unitsPerEm
            if hasattr(f, "close"):
                f.close()
            if substitute:
                SUBSTITUTED[name] = os.path.basename(path)
            return cmap, hmtx, upm
        except Exception:
            continue
    if not CJK_RE.match(name[:1]):       # 中文字体每个字都是一个字宽，不用字体文件也算得准
        MISSING.add(name)
    return None


@functools.lru_cache(maxsize=200000)
def char_em(ch, ea, latin, bold):
    """一个字符的宽度，单位 em。"""
    is_cjk = bool(CJK_RE.match(ch))
    for name in ((ea, latin) if is_cjk else (latin, ea)):
        f = _font(name, bold)
        if f:
            cmap, hmtx, upm = f
            g = cmap.get(ord(ch))
            if g and g in hmtx:
                return hmtx[g][0] / upm
    if is_cjk:
        return 1.0
    if ch == " ":
        return 0.28
    return 0.6 if ch.isupper() else 0.52


def text_width(text, size, ea="微软雅黑", latin="Arial", bold=False):
    """文字宽度，单位磅。"""
    return sum(char_em(c, ea, latin, bold) for c in text) * size


def line_height(size, spacing=1.0, font="微软雅黑"):
    """单行高度，单位磅。spacing 是 PowerPoint 的「多倍行距」。

    PowerPoint 按这一行实际用到的字体定行高：纯英文的行用西文字体的行高，
    有汉字的行用中文字体的（微软雅黑比 Arial 高约 15%）。
    """
    return size * LINE_EM.get(font, 1.2) * spacing


def tokens_of(text, size, ea, latin, bold, extra=None):
    """把文字切成不可再分的小块：每个汉字一块，每个西文单词一块，空格单独一块。

    返回 [(文字, 宽磅, 高磅, 能否作行首)]。extra 用于插入公式等已知尺寸的块。
    """
    out = []
    for m in re.finditer(r"[A-Za-z0-9_\-.%/+='’]+| +|.", text, flags=re.S):
        s = m.group(0)
        out.append((s, text_width(s, size, ea, latin, bold), None))
    return out


def wrap(tokens, width, base_h):
    """贪心折行。tokens: [(文字, 宽, 高或None)]。返回 [(行文字, 行宽, 行高)]。

    遵守避头尾：句号、逗号、右括号等不放在行首，左括号、左引号不放在行尾。
    """
    lines, cur, cw, ch = [], [], 0.0, base_h
    # 一个词比整行还宽（长标识符、网址）：PowerPoint 会在行尾把它硬拆开，这里也拆，行数才算得对
    pieces = []
    for s, w, h in tokens:
        if h is None and width > 0 and w > width and len(s) > 1 and not s.isspace():
            n = int(-(-w // width))
            step = -(-len(s) // n)
            pieces.extend((s[k:k + step], w * len(s[k:k + step]) / len(s), None) for k in range(0, len(s), step))
        else:
            pieces.append((s, w, h))
    tokens = pieces

    def flush():
        nonlocal cur, cw, ch
        while cur and cur[-1][0].isspace():
            cw -= cur[-1][1]
            cur.pop()
        lines.append(("".join(t[0] for t in cur), cw, ch))
        cur, cw, ch = [], 0.0, base_h

    for tok in tokens:
        s, w, h = tok
        if s == "\n":
            flush()
            continue
        if cur and cw + w > width + 0.01 and not s.isspace():
            # 避头尾：行首不能是这些标点 → 把上一个字一起带到下一行
            carry = []
            if s[:1] in NO_START and len(cur) > 1:
                carry.append(cur.pop())
                cw -= carry[-1][1]
            while cur and cur[-1][0][-1:] in NO_END and len(cur) > 1:
                carry.insert(0, cur.pop())
                cw -= carry[0][1]
            flush()
            for c in carry:
                cur.append(c)
                cw += c[1]
                ch = max(ch, c[2] or base_h)
        if not cur and s.isspace():
            continue
        cur.append(tok)
        cw += w
        ch = max(ch, h or base_h)
    if cur or not lines:
        flush()
    return lines
