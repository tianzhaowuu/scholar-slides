"""LaTeX（常用子集）→ Office 原生公式 OMML。

生成的公式在 PowerPoint 和 WPS 里都是可编辑的公式对象，不是图片。
不依赖第三方库。支持的写法见 references/formulas.md，大致包括：

    分式 \\frac \\dfrac \\tfrac \\binom    上下标 ^ _    根式 \\sqrt \\sqrt[n]
    求和积分 \\sum \\prod \\int \\iint \\oint（带上下限）  极限 \\lim \\max \\min
    函数 \\sin \\cos \\ln \\exp …    括号 \\left( \\right) 以及成对的 ( )
    矩阵 matrix pmatrix bmatrix vmatrix  分段 cases  多行 aligned
    重音 \\hat \\bar \\vec \\dot \\ddot \\tilde \\overline \\underline
    字体 \\mathrm \\mathbf \\boldsymbol \\text{中文} \\operatorname
    堆叠 \\overset \\underset \\stackrel    希腊字母、关系符、箭头、空格

对外接口：
    omml(tex, display=True, size_pt=24, color="222222") -> (xml字符串, 线性文本, 宽em, 高em)
"""
from __future__ import annotations

import re
from xml.sax.saxutils import escape

NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

# ---------------------------------------------------------------- 符号表
GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ",
    "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
UPRIGHT_GREEK = set("ΓΔΘΛΞΠΣΥΦΨΩ")

SYMBOLS = {
    # 运算与关系
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "star": "⋆",
    "circ": "∘", "bullet": "∙", "oplus": "⊕", "otimes": "⊗",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈",
    "equiv": "≡", "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "cup": "∪",
    "cap": "∩", "forall": "∀", "exists": "∃", "neg": "¬", "land": "∧", "lor": "∨",
    "parallel": "∥", "perp": "⊥", "mid": "∣",
    # 箭头
    "to": "→", "rightarrow": "→", "leftarrow": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "implies": "⇒", "iff": "⇔",
    "mapsto": "↦", "uparrow": "↑", "downarrow": "↓", "longrightarrow": "⟶",
    # 其他
    "infty": "∞", "partial": "∂", "nabla": "∇", "angle": "∠", "degree": "°", "prime": "′",
    "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "therefore": "∴",
    "because": "∵", "emptyset": "∅", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ", "Im": "ℑ",
    "triangle": "△", "square": "□", "checkmark": "✓",
    "{": "{", "}": "}", "%": "%", "$": "$", "&": "&", "#": "#", "_": "_", "|": "‖",
    "lbrace": "{", "rbrace": "}", "langle": "⟨", "rangle": "⟩", "lvert": "|", "rvert": "|",
    "lVert": "‖", "rVert": "‖", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "vert": "|", "Vert": "‖",
}
# \mathbb、\mathcal、\mathfrak：换成 Unicode 里对应的数学字母（ℝ、ℒ、𝔤），Cambria Math 里都有
_ALPHABETS = {
    "bb": (0x1D538, 0x1D552, {"C": "ℂ", "H": "ℍ", "N": "ℕ", "P": "ℙ", "Q": "ℚ", "R": "ℝ", "Z": "ℤ"}),
    "cal": (0x1D49C, 0x1D4B6, {"B": "ℬ", "E": "ℰ", "F": "ℱ", "H": "ℋ", "I": "ℐ", "L": "ℒ", "M": "ℳ", "R": "ℛ",
                               "e": "ℯ", "g": "ℊ", "o": "ℴ"}),
    "frak": (0x1D504, 0x1D51E, {"C": "ℭ", "H": "ℌ", "I": "ℑ", "R": "ℜ", "Z": "ℨ"}),
}
SPACES = {",": " ", ":": " ", ";": " ", "!": "", " ": " ",
          "quad": " ", "qquad": "  ", "enspace": " "}
FUNCS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh",
         "cosh", "tanh", "ln", "log", "lg", "exp", "det", "dim", "ker", "deg", "arg", "sgn",
         "Pr", "gcd", "tr", "rank"}
LIMFUNCS = {"lim", "max", "min", "sup", "inf", "limsup", "liminf", "argmax", "argmin"}
NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭",
        "oint": "∮", "bigcup": "⋃", "bigcap": "⋂"}
ACCENTS = {"hat": "̂", "widehat": "̂", "tilde": "̃", "widetilde": "̃",
           "vec": "⃗", "dot": "̇", "ddot": "̈", "bar": "\u0304",
           "check": "̌", "breve": "̆", "acute": "́", "grave": "̀"}
DELIMS = {"(": "(", ")": ")", "[": "[", "]": "]", "|": "|", ".": "", "\\{": "{", "\\}": "}",
          "\\lbrace": "{", "\\rbrace": "}", "\\langle": "⟨", "\\rangle": "⟩", "\\|": "‖",
          "\\lvert": "|", "\\rvert": "|", "\\lVert": "‖", "\\rVert": "‖", "\\lfloor": "⌊",
          "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉", "<": "⟨", ">": "⟩",
          "\\vert": "|", "\\Vert": "‖", "/": "/"}
MATRIX_ENVS = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"),
               "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"),
               "smallmatrix": ("", "")}
# 运算符：决定 \sum、\sin 的作用范围到哪里为止
STOP_CHARS = set("+-−=<>≤≥≠≈±∓×⋅÷→←⇒⇔↔∝≡∼≃≅≪≫∈⊂⊆,;")

CJK_RE = re.compile(r"[　-〿㐀-鿿＀-￯]")


class TexError(ValueError):
    pass


# ---------------------------------------------------------------- 词法
def tokenize(s: str):
    toks, i, n = [], 0, len(s)
    while i < n:
        c = s[i]
        if c == "\\":
            if i + 1 < n and not s[i + 1].isalpha():
                toks.append(("cmd", s[i + 1]))
                i += 2
            else:
                j = i + 1
                while j < n and s[j].isalpha():
                    j += 1
                toks.append(("cmd", s[i + 1:j]))
                i = j
        elif c in "{}^_&":
            toks.append((c, c))
            i += 1
        elif c.isspace():
            if not toks or toks[-1][0] != "sp":
                toks.append(("sp", " "))
            i += 1
        else:
            toks.append(("char", c))
            i += 1
    return toks


# ---------------------------------------------------------------- 语法树
# 节点用 dict 表示：{"t": 类型, ...}
def run(text, sty="i"):
    return {"t": "run", "text": text, "sty": sty}


class Parser:
    def __init__(self, tex):
        self.toks = tokenize(tex)
        self.i = 0

    def _skip(self):
        while self.i < len(self.toks) and self.toks[self.i][0] == "sp":
            self.i += 1

    def peek(self, k=0):
        self._skip()
        j, seen = self.i, 0
        while j < len(self.toks):
            if self.toks[j][0] != "sp":
                if seen == k:
                    return self.toks[j]
                seen += 1
            j += 1
        return (None, None)

    def take(self):
        t = self.peek()
        self._skip()
        self.i += 1
        return t

    def expect(self, kind):
        t = self.take()
        if t[0] != kind:
            raise TexError(f"这里应该是 {kind}，实际是 {t[1]!r}")
        return t

    # 读一个参数：{...} 或单个记号
    def arg(self):
        k, v = self.peek()
        if k == "{":
            self.take()
            nodes = self.expr(stop={"}"})
            self.expect("}")
            return nodes
        if k is None:
            raise TexError("参数缺失")
        if k == "char" and v.isdigit():  # \frac12 只取一位数字
            self.take()
            return [run(v, "p")]
        return [self.atom()]

    def raw_arg(self):
        """读 {...} 里的原始文字（用于 \\text、\\begin 的环境名），保留空格。"""
        self.expect("{")
        depth, out = 1, []
        while True:
            if self.i >= len(self.toks):
                raise TexError("花括号不配对")
            k, v = self.toks[self.i]
            self.i += 1
            if k is None:
                raise TexError("花括号不配对")
            if k == "{":
                depth += 1
            elif k == "}":
                depth -= 1
                if depth == 0:
                    break
            out.append(("\\" + v) if k == "cmd" and v.isalpha() else v)
        return out

    def opt_arg(self):
        if self.peek() == ("char", "["):
            self.take()
            nodes = self.expr(stop={"]"})
            self.take()
            return nodes
        return None

    def expr(self, stop=frozenset()):
        nodes = []
        while True:
            k, v = self.peek()
            if k is None:
                break
            if k in stop or (k == "char" and v in stop):
                break
            if k == "cmd" and v in ("right", "end"):
                break
            if k == "}":
                break
            if k == "char" and v == "-" and unary_context(nodes):
                # 负号（不是减号）：和后面的数放进一个 box，PowerPoint 就不会在它两边加运算符空格
                self.take()
                body = [run("−", "p")]
                nk = self.peek()
                if nk[0] not in (None, "}", "&") and nk != ("cmd", "right") and nk != ("cmd", "\\"):
                    nxt = self.scripted()
                    if nxt["t"] == "run" and re.fullmatch(r"[0-9.]+", nxt["text"]):
                        # 负数：「−10」写成一段普通文字，前后都不加运算符间距
                        nodes.append(run("−" + nxt["text"], "nor"))
                        continue
                    body.append(nxt)
                nodes.append({"t": "box", "body": body})
                continue
            nodes.append(self.scripted())
        return absorb(nodes)

    def scripted(self):
        base = self.atom()
        sub = sup = None
        while self.peek()[0] in ("^", "_") or self.peek() == ("char", "'"):
            k, _ = self.take()
            if k == "char":  # 撇号 → 上标 ′
                sup = (sup or []) + [run("′", "p")]
            elif k == "^":
                sup = self.arg()
            else:
                sub = self.arg()
        if sub is None and sup is None:
            return base
        if base["t"] in ("nary", "limfunc"):
            base["sub"], base["sup"] = sub, sup
            return base
        if base["t"] == "func" and base.get("body") is None:   # \cos^{-1} x、\log_{10} x
            base["fsub"], base["fsup"] = sub, sup
            return base
        return {"t": "script", "base": [base], "sub": sub, "sup": sup}

    def atom(self):
        k, v = self.take()
        if k == "{":
            nodes = self.expr(stop={"}"})
            self.expect("}")
            return {"t": "group", "body": nodes}
        if k == "char":
            if v.isdigit() or (v == "." and self.peek()[0] == "char" and self.peek()[1].isdigit()):
                num = v
                while self.peek()[0] == "char" and (self.peek()[1].isdigit() or
                                                    (self.peek()[1] == "." and self.peek(1)[0] == "char"
                                                     and self.peek(1)[1].isdigit())):
                    num += self.take()[1]
                return run(num, "p")
            if v == "(":
                return self.paren()
            if v == "-":
                return run("−", "p")
            if v == "*":
                return run("∗", "p")
            if v == "~":
                return run(" ", "p")
            if CJK_RE.match(v):
                return run(v, "nor")
            if v.isalpha():
                return run(v, "i")
            return run(v, "p")
        if k == "cmd":
            return self.command(v)
        if k in ("^", "_"):
            raise TexError(f"{v} 前面缺少底数")
        if k == "&":
            return {"t": "align"}
        raise TexError(f"无法识别 {v!r}")

    def paren(self):
        """把成对的 ( ) 做成会随内容伸缩的括号；不配对就原样输出。"""
        save = self.i
        try:
            body = self.expr(stop={")"})
            if self.peek() == ("char", ")"):
                self.take()
                return {"t": "delim", "open": "(", "close": ")", "body": body}
        except TexError:
            pass
        self.i = save
        return run("(", "p")

    def command(self, name):
        if name in GREEK:
            ch = GREEK[name]
            return run(ch, "p" if ch in UPRIGHT_GREEK else "i")
        if name in SPACES:
            return run(SPACES[name], "p")
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            return {"t": "frac", "num": self.arg(), "den": self.arg(), "bar": True}
        if name == "binom":
            n, k2 = self.arg(), self.arg()
            return {"t": "delim", "open": "(", "close": ")",
                    "body": [{"t": "frac", "num": n, "den": k2, "bar": False}]}
        if name == "sqrt":
            deg = self.opt_arg()
            return {"t": "rad", "deg": deg, "body": self.arg()}
        if name in NARY:
            return {"t": "nary", "chr": NARY[name], "sub": None, "sup": None, "body": None,
                    "lim_under": name not in ("int", "iint", "iiint", "oint")}
        if name in ("limits", "nolimits", "displaystyle", "textstyle", "left.", "big", "Big",
                    "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr"):
            return {"t": "group", "body": []}
        if name in LIMFUNCS:
            return {"t": "limfunc", "name": name, "sub": None, "sup": None, "body": None}
        if name in FUNCS:
            return {"t": "func", "name": name, "body": None}
        if name == "operatorname":
            txt = "".join(self.raw_arg())
            return {"t": "func", "name": txt, "body": None}
        if name in ACCENTS:
            return {"t": "acc", "chr": ACCENTS[name], "body": self.arg()}
        if name in ("overline", "underline"):
            return {"t": "bar", "pos": "top" if name == "overline" else "bot", "body": self.arg()}
        if name in ("overset", "stackrel", "underset"):
            top, base = self.arg(), self.arg()
            return {"t": "lim", "pos": "bot" if name == "underset" else "top",
                    "lim": top, "body": base}
        if name in ("text", "textrm", "mbox", "textnormal"):
            return run("".join(self.raw_arg()).replace("\\", ""), "nor")
        if name in ("hl", "highlight"):
            return recolor(self.arg(), "accent")
        if name in ("key", "vivid"):          # 重点：鲜艳色（主题里的 vivid），和正文里的 !!…!! 一致
            return recolor(self.arg(), "vivid")
        if name in ("textcolor", "color"):
            col = "".join(self.raw_arg()).strip().lstrip("#")
            return recolor(self.arg(), col)
        if name in ("mathrm", "rm", "mathup"):
            return restyle(self.arg(), "p")
        if name in ("mathbf", "bf", "textbf"):
            return restyle(self.arg(), "b")
        if name in ("boldsymbol", "bm"):
            return restyle(self.arg(), "bi")
        if name in ("mathit", "textit"):
            return restyle(self.arg(), "i")
        if name in ("mathbb", "mathcal", "mathscr", "mathfrak"):
            return alphabet(self.arg(), {"mathbb": "bb", "mathfrak": "frak"}.get(name, "cal"))
        if name in ("mathsf", "mathtt"):         # 没有对应的字体，按正体排
            return restyle(self.arg(), "p")
        if name == "left":
            return self.left()
        if name == "begin":
            env = "".join(self.raw_arg())
            if env == "array":                   # \begin{array}{cc}：列格式读掉，不印出来
                self.raw_arg()
            return self.env(env)
        if name in ("\\",):
            return {"t": "newline"}
        if name in SYMBOLS:
            return run(SYMBOLS[name], "p")
        raise TexError(f"不支持的命令 \\{name}")

    @staticmethod
    def _delim(k, v, side):
        key = v if k == "char" else "\\" + str(v)
        if key not in DELIMS:
            raise TexError(f"\\{side} 后面的定界符 {key} 不支持；可以用 ( ) [ ] | . \\{{ \\}} \\langle \\rangle "
                           "\\vert \\Vert \\lfloor \\rfloor \\lceil \\rceil")
        return DELIMS[key]

    def left(self):
        open_ = self._delim(*self.take(), "left")
        body = self.expr()
        if self.peek() != ("cmd", "right"):
            raise TexError("\\left 没有对应的 \\right")
        self.take()
        close = self._delim(*self.take(), "right")
        return {"t": "delim", "open": open_, "close": close, "body": body}

    def env(self, env):
        rows, row, cell = [], [], []
        while True:
            k, v = self.peek()
            if k is None:
                raise TexError(f"\\begin{{{env}}} 没有结束")
            if k == "cmd" and v == "end":
                self.take()
                self.raw_arg()
                break
            if k == "&":
                self.take()
                row.append(absorb(cell))
                cell = []
                continue
            if k == "cmd" and v == "\\":
                self.take()
                row.append(absorb(cell))
                rows.append(row)
                row, cell = [], []
                continue
            cell.append(self.scripted())
        if cell or row:
            row.append(absorb(cell))
            rows.append(row)
        if env in MATRIX_ENVS:
            o, c = MATRIX_ENVS[env]
            m = {"t": "matrix", "rows": rows}
            return {"t": "delim", "open": o, "close": c, "body": [m]} if o or c else m
        if env in ("cases", "dcases"):
            lines = [join_cells(r, " ") for r in rows]
            return {"t": "delim", "open": "{", "close": "", "body": [{"t": "eqarr", "rows": lines}]}
        if env == "array":
            return {"t": "matrix", "rows": rows}
        if env in ("aligned", "align", "align*", "gathered", "split"):
            lines = [join_cells(r, "") for r in rows]
            return {"t": "eqarr", "rows": lines}
        raise TexError(f"不支持的环境 {env}")


def join_cells(cells, sep):
    out = []
    for j, c in enumerate(cells):
        if j and sep:
            out.append(run(sep, "p"))
        out.extend(c)
    return out


def recolor(nodes, color):
    """\\hl{…}、\\textcolor{色}{…}：把一段公式里的字全部换成指定颜色。"""
    def walk(n):
        n.setdefault("color", color)         # 文字和结构（括号、分数线、根号）都记下颜色；里层先着的色不被外层盖掉
        for key in ("body", "base", "num", "den", "sub", "sup", "deg", "lim", "fsub", "fsup"):
            if isinstance(n.get(key), list):
                for c in n[key]:
                    walk(c)
        for key in ("rows",):
            for r in n.get(key) or []:
                for cell in (r if r and isinstance(r[0], list) else [r]):
                    for c in cell:
                        walk(c)
    for n in nodes:
        walk(n)
    return {"t": "group", "body": nodes}


def alphabet(nodes, kind):
    """\\mathbb{R} → ℝ、\\mathcal{L} → ℒ、\\mathfrak{g} → 𝔤。"""
    upper, lower, special = _ALPHABETS[kind]

    def conv(ch):
        if ch in special:
            return special[ch]
        if "A" <= ch <= "Z":
            return chr(upper + ord(ch) - 65)
        if "a" <= ch <= "z":
            return chr(lower + ord(ch) - 97)
        if kind == "bb" and ch.isdigit():
            return chr(0x1D7D8 + int(ch))
        return ch

    def walk(n):
        if n["t"] == "run" and n["sty"] != "nor":
            n["text"], n["sty"] = "".join(conv(c) for c in n["text"]), "p"
        for key in ("body", "base", "num", "den", "sub", "sup", "deg", "lim"):
            if isinstance(n.get(key), list):
                for c in n[key]:
                    walk(c)
    for n in nodes:
        walk(n)
    return {"t": "group", "body": nodes}


def restyle(nodes, sty):
    def walk(n):
        if n["t"] == "run" and n["sty"] != "nor":
            n["sty"] = sty
        for key in ("body", "base", "num", "den", "sub", "sup", "deg", "lim"):
            if isinstance(n.get(key), list):
                for c in n[key]:
                    walk(c)
    for n in nodes:
        walk(n)
    return {"t": "group", "body": nodes}


def unary_context(nodes):
    """前面没有东西，或者前面是运算符、关系符、∠、左括号时，- 是负号。"""
    if not nodes:
        return True
    last = nodes[-1]
    if last["t"] in ("align", "newline"):
        return True
    return last["t"] == "run" and last["text"][-1:] in (STOP_CHARS | {"∠", "(", "[", "{"})


def is_stop(n):
    return (n["t"] == "run" and n["text"] in STOP_CHARS) or n["t"] in ("align", "newline") or \
        (n["t"] == "run" and n["text"] in (" ", "  "))


def absorb(nodes):
    """让 \\sum、\\int、\\sin 等吃掉右边的运算对象。"""
    out, i = [], 0
    while i < len(nodes):
        n = nodes[i]
        i += 1
        if n["t"] in ("nary", "func", "limfunc") and n.get("body") is None:
            body = []
            if n["t"] == "func":
                # 函数只吃紧跟的一个对象（θ、(ωt)、x^2），多个字母连写时吃到运算符为止
                while i < len(nodes) and not is_stop(nodes[i]) and \
                        nodes[i]["t"] not in ("func", "nary", "limfunc"):
                    body.append(nodes[i])
                    i += 1
                    if body[-1]["t"] in ("delim", "group", "frac"):
                        break
            else:
                while i < len(nodes) and not is_stop(nodes[i]):
                    body.append(nodes[i])
                    i += 1
                body = absorb(body)
            n["body"] = body
        out.append(n)
    return out


# ---------------------------------------------------------------- 输出 OMML
class Emitter:
    def __init__(self, size_pt, color, ea_font="微软雅黑", palette=None):
        self.sz = int(round(size_pt * 100))
        self.level = 0          # 现在写到第几级上下标里了（0 是正文一级）
        self.color = color
        self.ea = ea_font
        self.palette = palette or {}

    def _col(self, c):
        if not c:
            return self.color
        if c in self.palette:
            return self.palette[c]
        if re.fullmatch(r"[0-9A-Fa-f]{6}", c):
            return c.upper()
        return {"red": "C0392B", "blue": "1F5FA8", "green": "2E7D32", "orange": "D9822B",
                "gray": "777777", "grey": "777777", "accent": "C0392B", "vivid": "FF3B30"}.get(c, self.color)

    def r(self, text, sty, color=None):
        if not text:
            return ""
        mrpr = {"p": '<m:rPr><m:sty m:val="p"/></m:rPr>', "b": '<m:rPr><m:sty m:val="b"/></m:rPr>',
                "bi": '<m:rPr><m:sty m:val="bi"/></m:rPr>', "nor": '<m:rPr><m:nor/></m:rPr>',
                "i": ""}[sty]
        ital = "1" if sty in ("i", "bi") else "0"
        bold = "1" if sty in ("b", "bi") else "0"
        lang = "zh-CN" if CJK_RE.search(text) else "en-US"
        # 公式字符在上下标里由 PowerPoint 自动缩小；普通文字（\\text{…}、汉字、负数）不会，要自己把字号写小，
        # 不然 P_{\\text{max}}、x^{-1} 的上下标和正文一样大。比例取 Cambria Math 的 73% 和 60%。
        sz = self.sz if sty != "nor" or not self.level else int(self.sz * (0.73 if self.level == 1 else 0.6))
        arpr = (f'<a:rPr lang="{lang}" sz="{sz}" b="{bold}" i="{ital}">'
                f'<a:solidFill><a:srgbClr val="{self._col(color)}"/></a:solidFill>'
                f'<a:latin typeface="Cambria Math"/><a:ea typeface="{self.ea}"/>'
                f'<a:cs typeface="Cambria Math"/></a:rPr>')
        return f"<m:r>{mrpr}{arpr}<m:t xml:space=\"preserve\">{escape(text)}</m:t></m:r>"

    def seq(self, nodes):
        if not nodes:
            return ""
        out, buf, bsty, bcol = [], "", None, None
        for n in nodes:
            if n["t"] == "run" and (bsty is None or (n["sty"] == bsty and n.get("color") == bcol)):
                buf += n["text"]
                bsty, bcol = n["sty"], n.get("color")
                continue
            if buf:
                out.append(self.r(buf, bsty, bcol))
                buf, bsty, bcol = "", None, None
            if n["t"] == "run":
                buf, bsty, bcol = n["text"], n["sty"], n.get("color")
            else:
                out.append(self.node(n))
        if buf:
            out.append(self.r(buf, bsty, bcol))
        return "".join(out)

    def e(self, nodes, tag="m:e"):
        small = tag in ("m:sub", "m:sup", "m:lim", "m:deg")       # 上下标、极限下面的字、根指数：小一级
        self.level += small
        out = f"<{tag}>{self.seq(nodes or [])}</{tag}>"
        self.level -= small
        return out

    def ctrl(self, n):
        """结构本身的字符属性（括号、分数线、根号、求和号的颜色和字号）。不写的话 PowerPoint 会借相邻文字的颜色：
        \\hl 过的矩阵括号不变色，后面没着色的矩阵括号反而变了色。"""
        return (f'<m:ctrlPr><a:rPr lang="en-US" sz="{self.sz}" b="0" i="1">'
                f'<a:solidFill><a:srgbClr val="{self._col(n.get("color"))}"/></a:solidFill>'
                f'<a:latin typeface="Cambria Math"/><a:ea typeface="{self.ea}"/>'
                f'<a:cs typeface="Cambria Math"/></a:rPr></m:ctrlPr>')

    def node(self, n):
        t = n["t"]
        if t == "group":
            return self.seq(n["body"])
        c = self.ctrl(n)
        if t == "box":
            return f"<m:box><m:boxPr>{c}</m:boxPr><m:e>{self.seq(n['body'])}</m:e></m:box>"
        if t == "frac":
            typ = "" if n["bar"] else '<m:type m:val="noBar"/>'
            return f"<m:f><m:fPr>{typ}{c}</m:fPr>{self.e(n['num'], 'm:num')}{self.e(n['den'], 'm:den')}</m:f>"
        if t == "script":
            b = self.e(n["base"])
            if n["sub"] is not None and n["sup"] is not None:
                return (f"<m:sSubSup><m:sSubSupPr>{c}</m:sSubSupPr>{b}{self.e(n['sub'], 'm:sub')}"
                        f"{self.e(n['sup'], 'm:sup')}</m:sSubSup>")
            if n["sup"] is not None:
                return f"<m:sSup><m:sSupPr>{c}</m:sSupPr>{b}{self.e(n['sup'], 'm:sup')}</m:sSup>"
            return f"<m:sSub><m:sSubPr>{c}</m:sSubPr>{b}{self.e(n['sub'], 'm:sub')}</m:sSub>"
        if t == "rad":
            if n["deg"]:
                return f"<m:rad><m:radPr>{c}</m:radPr>{self.e(n['deg'], 'm:deg')}{self.e(n['body'])}</m:rad>"
            return f'<m:rad><m:radPr><m:degHide m:val="1"/>{c}</m:radPr><m:deg/>{self.e(n["body"])}</m:rad>'
        if t == "delim":
            return (f'<m:d><m:dPr><m:begChr m:val="{escape(n["open"])}"/>'
                    f'<m:endChr m:val="{escape(n["close"])}"/>{c}</m:dPr>{self.e(n["body"])}</m:d>')
        if t == "nary":
            pr = f'<m:chr m:val="{n["chr"]}"/>'
            pr += f'<m:limLoc m:val="{"undOvr" if n["lim_under"] else "subSup"}"/>'
            if n["sub"] is None:
                pr += '<m:subHide m:val="1"/>'
            if n["sup"] is None:
                pr += '<m:supHide m:val="1"/>'
            return (f"<m:nary><m:naryPr>{pr}{c}</m:naryPr>{self.e(n['sub'], 'm:sub')}"
                    f"{self.e(n['sup'], 'm:sup')}{self.e(n['body'])}</m:nary>")
        if t in ("func", "limfunc") and not n.get("body") and n.get("sub") is None \
                and n.get("fsub") is None and n.get("fsup") is None:
            return self.r(n["name"], "p", n.get("color"))        # V_{\max}：只是正体的 max，不是函数
        if t == "func":
            name = self.r(n["name"], "p", n.get("color"))
            fsub, fsup = n.get("fsub"), n.get("fsup")
            if fsub is not None and fsup is not None:
                name = (f"<m:sSubSup><m:sSubSupPr>{c}</m:sSubSupPr><m:e>{name}</m:e>{self.e(fsub, 'm:sub')}"
                        f"{self.e(fsup, 'm:sup')}</m:sSubSup>")
            elif fsup is not None:
                name = f"<m:sSup><m:sSupPr>{c}</m:sSupPr><m:e>{name}</m:e>{self.e(fsup, 'm:sup')}</m:sSup>"
            elif fsub is not None:
                name = f"<m:sSub><m:sSubPr>{c}</m:sSubPr><m:e>{name}</m:e>{self.e(fsub, 'm:sub')}</m:sSub>"
            return f"<m:func><m:funcPr>{c}</m:funcPr><m:fName>{name}</m:fName>{self.e(n['body'])}</m:func>"
        if t == "limfunc":
            name = self.r(n["name"], "p", n.get("color"))
            if n["sub"] is not None:
                name = f"<m:limLow><m:limLowPr>{c}</m:limLowPr><m:e>{name}</m:e>{self.e(n['sub'], 'm:lim')}</m:limLow>"
            return f"<m:func><m:funcPr>{c}</m:funcPr><m:fName>{name}</m:fName>{self.e(n['body'])}</m:func>"
        if t == "acc":
            if n["chr"] == "̅":
                return f'<m:bar><m:barPr><m:pos m:val="top"/>{c}</m:barPr>{self.e(n["body"])}</m:bar>'
            return f'<m:acc><m:accPr><m:chr m:val="{n["chr"]}"/>{c}</m:accPr>{self.e(n["body"])}</m:acc>'
        if t == "bar":
            return f'<m:bar><m:barPr><m:pos m:val="{n["pos"]}"/>{c}</m:barPr>{self.e(n["body"])}</m:bar>'
        if t == "lim":
            tag = "m:limUpp" if n["pos"] == "top" else "m:limLow"
            return f"<{tag}><{tag}Pr>{c}</{tag}Pr>{self.e(n['body'])}{self.e(n['lim'], 'm:lim')}</{tag}>"
        if t == "matrix":
            cols = max(len(r) for r in n["rows"])
            pr = (f'<m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="{cols}"/>'
                  f'<m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs>{c}</m:mPr>')
            rows = "".join("<m:mr>" + "".join(self.e(c) for c in (r + [[]] * (cols - len(r)))) + "</m:mr>"
                           for r in n["rows"])
            return f"<m:m>{pr}{rows}</m:m>"
        if t == "eqarr":
            return f"<m:eqArr><m:eqArrPr>{c}</m:eqArrPr>" + "".join(self.e(r) for r in n["rows"]) + "</m:eqArr>"
        if t in ("align", "newline"):
            return ""
        raise TexError(f"内部错误：未知节点 {t}")


# ---------------------------------------------------------------- 线性文本与尺寸估算
def linear(nodes):
    out = []
    for n in nodes or []:
        t = n["t"]
        if t == "run":
            out.append(n["text"])
        elif t in ("group", "box"):
            out.append(linear(n["body"]))
        elif t == "frac":
            out.append(f"({linear(n['num'])})/({linear(n['den'])})")
        elif t == "script":
            s = linear(n["base"])
            if n["sub"] is not None:
                s += "_" + linear(n["sub"])
            if n["sup"] is not None:
                s += "^" + linear(n["sup"])
            out.append(s)
        elif t == "rad":
            out.append("√(" + linear(n["body"]) + ")")
        elif t == "delim":
            out.append(n["open"] + linear(n["body"]) + n["close"])
        elif t == "nary":
            s = n["chr"]
            if n["sub"] is not None:
                s += "_" + linear(n["sub"])
            if n["sup"] is not None:
                s += "^" + linear(n["sup"])
            out.append(s + " " + linear(n["body"]))
        elif t in ("func", "limfunc"):
            s = n["name"] + ("_" + linear(n["fsub"]) if n.get("fsub") is not None else "") + \
                ("^" + linear(n["fsup"]) if n.get("fsup") is not None else "")
            if n.get("sub") is not None:
                s += "_" + linear(n["sub"])
            out.append(s + " " + linear(n["body"]))
        elif t in ("acc", "bar"):
            out.append(linear(n["body"]))
        elif t == "lim":
            out.append(linear(n["body"]))
        elif t == "matrix":
            out.append("[" + "; ".join(", ".join(linear(c) for c in r) for r in n["rows"]) + "]")
        elif t == "eqarr":
            out.append("; ".join(linear(r) for r in n["rows"]))
    return "".join(out)


def char_w(ch):
    if CJK_RE.match(ch):
        return 1.0
    if ch in " ":
        return 1.0
    if ch in "    ":
        return 0.25
    if ch in "=+−<>≤≥≠≈±×⋅→⇒∝≡":
        return 0.95  # 含两侧间距
    if ch in "ilj.,;:′|()[]":
        return 0.33
    if ch.isupper() or ch in "mwMW∑∏∫":
        return 0.72
    return 0.55


def size(nodes, scale=1.0):
    """估算一串节点的墨迹尺寸 (宽, 基线以上, 基线以下)，单位 em。

    常数用 PowerPoint 实际渲染校准过（见 references/formulas.md 末尾），整体略偏保守。
    """
    w, up, dn = 0.0, RUN_UP * scale, RUN_DN * scale
    for n in nodes or []:
        nw, nu, nd = node_size(n, scale)
        w += nw
        up, dn = max(up, nu), max(dn, nd)
    return w, up, dn


RUN_UP, RUN_DN = 0.7, 0.2


def _tot(t):
    return t[1] + t[2]


def node_size(n, s, depth=0):
    t = n["t"]
    if t == "run":
        return sum(char_w(c) for c in n["text"]) * s, RUN_UP * s, RUN_DN * s
    if t in ("group", "box"):
        return size(n["body"], s)
    if t == "frac":
        inner = s * 0.85 if any(c["t"] == "frac" for c in (n["num"] or []) + (n["den"] or [])) else s
        a = size(n["num"], inner if inner != s else s)
        b = size(n["den"], inner if inner != s else s)
        return max(a[0], b[0]) + 0.25 * s, _tot(a) + 0.37 * s, _tot(b) - 0.12 * s
    if t == "script":
        bw, bu, bd = size(n["base"], s)
        w, u, d = bw, bu, bd
        if n["sup"] is not None:
            sp = size(n["sup"], s * 0.7)
            u = max(u, 0.3 * s + _tot(sp))
            w = bw + sp[0]
        if n["sub"] is not None:
            sb = size(n["sub"], s * 0.7)
            d = max(d, 0.1 * s + _tot(sb) * 0.6)
            w = max(w, bw + sb[0])
        return w + 0.05 * s, u, d
    if t == "rad":
        bw, bu, bd = size(n["body"], s)
        return bw + 0.7 * s, bu + 0.15 * s, bd + 0.05 * s
    if t == "delim":
        bw, bu, bd = size(n["body"], s)
        grow = 0.15 * s if any(c["t"] in ("frac", "matrix", "nary") for c in n["body"]) else 0.05 * s
        return bw + 0.6 * s, max(bu, RUN_UP * s) + grow, max(bd, RUN_DN * s) + grow
    if t == "nary":
        bw, bu, bd = size(n["body"], s)
        lw = 0.0
        lims = {}
        for key in ("sup", "sub"):
            if n[key] is not None:
                lims[key] = size(n[key], s * 0.7)
                lw = max(lw, lims[key][0])
        if n["lim_under"]:          # ∑ ∏：上下限在符号正上/正下方
            u, d = 1.15 * s, 0.65 * s
            if "sup" in lims:
                u += _tot(lims["sup"]) + 0.15 * s
            if "sub" in lims:
                d += _tot(lims["sub"]) + 0.15 * s
            opw = max(1.0 * s, lw)
        else:                       # ∫：上下限在右上/右下角，符号本身很高
            u, d = 1.4 * s, 0.8 * s
            if "sup" in lims:
                u += 0.2 * s
            if "sub" in lims:
                d += 0.15 * s
            opw = 0.6 * s + lw
        return opw + bw + 0.2 * s, max(u, bu), max(d, bd)
    if t in ("func", "limfunc"):
        nw = sum(char_w(c) for c in n["name"]) * s * 0.95 + 0.15 * s
        bw, bu, bd = size(n["body"], s)
        d = bd
        if n.get("fsup") is not None:
            sw, su, sd = size(n["fsup"], s * 0.7)
            nw += sw
            bu = max(bu, 0.3 * s + su + sd)
        if n.get("sub") is not None:
            kw, ku, kd = size(n["sub"], s * 0.7)
            nw = max(nw, kw)
            d = max(d, 0.3 * s + ku + kd)
        return nw + bw, bu, d
    if t in ("acc", "bar"):
        bw, bu, bd = size(n["body"], s)
        return bw, bu + 0.2 * s, bd + (0.1 * s if n.get("pos") == "bot" else 0)
    if t == "lim":
        bw, bu, bd = size(n["body"], s)
        lw, lu, ld = size(n["lim"], s * 0.7)
        if n["pos"] == "top":
            return max(bw, lw), bu + lu + ld + 0.1 * s, bd
        return max(bw, lw), bu, bd + lu + ld + 0.1 * s
    if t == "matrix":
        rows = n["rows"]
        cols = max(len(r) for r in rows)
        colw = [0.0] * cols
        h = 0.0
        for r in rows:
            rh = RUN_UP + RUN_DN
            for j, c in enumerate(r):
                cw, cu, cd = size(c, s)
                colw[j] = max(colw[j], cw)
                rh = max(rh * s, cu + cd)
            h += rh + 0.1 * s
        return sum(colw) + 0.8 * s * (cols - 1) + 0.2 * s, h / 2 + 0.25 * s, h / 2 - 0.25 * s
    if t == "eqarr":
        w, h = 0.0, 0.0
        for r in n["rows"]:
            rw, ru, rd = size(r, s)
            w = max(w, rw)
            h += max(ru + rd, 1.2 * s) + 0.55 * s
        return w, h / 2 + 0.25 * s, h / 2 - 0.25 * s
    return 0.0, RUN_UP * s, RUN_DN * s


def box_height_em(nodes):
    """放下这个公式需要的文本行高（em）：墨迹高度加上下余量，至少一行。"""
    w, up, dn = size(nodes)
    return max(1.32, up + dn + 0.3)


# ---------------------------------------------------------------- 对外接口
def parse(tex: str):
    p = Parser(tex)
    nodes = p.expr()
    if p.peek()[0] is not None:
        raise TexError(f"多余的 {p.peek()[1]!r}")
    return nodes


def omml(tex: str, display=True, size_pt=24.0, color="222222", align="center", ea_font="微软雅黑",
         palette=None):
    """返回 (a14:m 公式的 XML 字符串, 线性文本, 宽 em, 高 em)。

    XML 直接放进 <a:p> 里文字 run 的位置。放了公式的形状还要用 wrap_math_shape() 包一层
    mc:AlternateContent（和 PowerPoint 自己保存的结构一样），否则 WPS 不显示公式。
    """
    nodes = parse(tex)
    em = Emitter(size_pt, color, ea_font, palette)
    body = em.seq(nodes)
    if display:
        jc = {"center": "centerGroup", "left": "left", "right": "right"}[align]
        math = (f'<m:oMathPara><m:oMathParaPr><m:jc m:val="{jc}"/></m:oMathParaPr>'
                f"<m:oMath>{body}</m:oMath></m:oMathPara>")
    else:   # 行内公式整体不折行（否则 PowerPoint 会在运算符处断开）
        math = (f'<m:oMath><m:box><m:boxPr><m:noBreak m:val="on"/></m:boxPr>'
                f"<m:e>{body}</m:e></m:box></m:oMath>")
    lin = linear(nodes)
    xml = f'<a14:m xmlns:a14="{NS_A14}" xmlns:m="{NS_M}" xmlns:a="{NS_A}">{math}</a14:m>'
    w, _, _ = size(nodes)
    return xml, lin, w, box_height_em(nodes)


# ---------------------------------------------------------------- 包装成 PowerPoint 的公式结构
def omml_text(el):
    """从 OMML 元素还原一段线性文字，给不认识公式的软件当备用显示。"""
    M = "{%s}" % NS_M
    tag = el.tag
    kids = lambda name: [c for c in el if c.tag == M + name]
    one = lambda name: "".join(omml_text(c) for c in kids(name))
    if tag == M + "t":
        return el.text or ""
    if tag == M + "f":
        return f"({one('num')})/({one('den')})"
    if tag in (M + "sSup",):
        return f"{one('e')}^{one('sup')}"
    if tag in (M + "sSub",):
        return f"{one('e')}_{one('sub')}"
    if tag in (M + "sSubSup",):
        return f"{one('e')}_{one('sub')}^{one('sup')}"
    if tag == M + "rad":
        return f"√({one('e')})"
    if tag == M + "d":
        pr = el.find(M + "dPr")
        beg = end = None
        if pr is not None:
            b, e = pr.find(M + "begChr"), pr.find(M + "endChr")
            beg = b.get(M + "val") if b is not None else None
            end = e.get(M + "val") if e is not None else None
        return f"{'(' if beg is None else beg}{one('e')}{')' if end is None else end}"
    if tag.endswith("Pr"):
        return ""
    return "".join(omml_text(c) for c in el)


def wrap_math_shape(el):
    """把含 a14:m 公式的 p:sp 或 p:graphicFrame 包进 mc:AlternateContent。

    Choice 里是原形状（PowerPoint、WPS 显示原生公式），Fallback 里是同一个形状、公式换成线性文字。
    这是 PowerPoint 自己保存公式时用的结构；把 AlternateContent 放在段落里面，WPS 不显示公式。
    """
    import copy
    from lxml import etree
    A14 = "{%s}" % NS_A14
    A = "{%s}" % NS_A
    if el.find(".//" + A14 + "m") is None:
        return el
    parent = el.getparent()
    idx = parent.index(el)
    fb = copy.deepcopy(el)
    for m in list(fb.iter(A14 + "m")):
        rpr = m.find(".//" + A + "rPr")
        r = etree.Element(A + "r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        etree.SubElement(r, A + "t").text = omml_text(m)
        m.getparent().replace(m, r)
    ac = etree.Element("{%s}AlternateContent" % NS_MC, nsmap={"mc": NS_MC})
    ch = etree.SubElement(ac, "{%s}Choice" % NS_MC, nsmap={"a14": NS_A14})
    ch.set("Requires", "a14")
    fbk = etree.SubElement(ac, "{%s}Fallback" % NS_MC)
    parent.remove(el)
    ch.append(el)
    fbk.append(fb)
    parent.insert(idx, ac)
    return ac


if __name__ == "__main__":
    import sys
    for t in sys.argv[1:] or [r"\dot{I}=\frac{\dot{U}}{R+j\omega L}", r"\sum_{i=1}^{n} x_i^2"]:
        x, lin, w, h = omml(t)
        print(t, "→", lin, f"宽≈{w:.1f}em 高≈{h:.2f}em")
