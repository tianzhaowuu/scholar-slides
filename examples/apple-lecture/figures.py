"""示例课件里自己画的图，用 skill 的画图工具 scholar_slides.draw.Canvas。

    python3 figures.py        # 生成 figures/*.png（build.py 也会自动调用）

Canvas(宽, 高, 主题, hue=章节序号) 自动取主题配色和这一章的色相；画完 save() 会裁掉空白、存成透明底 PNG。
图里的字按最后在页面上的大小算，正文级标注至少 11 磅。
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts"))
from scholar_slides.draw import Canvas  # noqa: E402


def newton_tangent(path, theme="apple", hue=2):
    """牛顿法沿切线走到零点：f(x) = x² − 2，从 x⁽⁰⁾ = 2 出发。"""
    c = Canvas(1900, 1250, theme, hue=hue)
    px = c.axes((220, 120, 1760, 1000), (0.8, 2.2), (-1.4, 2.6), xticks=(1.0, 1.5, 2.0),
                yticks=(-1, 0, 1, 2), xlabel="x", ylabel="f(x)")
    f = lambda x: x * x - 2
    c.curve(px, [(0.8 + k * 1.4 / 200, f(0.8 + k * 1.4 / 200)) for k in range(201)], color=c.S, width=8)
    c.line([px(0.8, 0), px(2.2, 0)], color=c.mute, width=3)
    x0, x1 = 2.0, 1.5
    x2 = x1 - f(x1) / (2 * x1)
    T = c.hue((hue + 3) % 4)
    c.line([px(x0, f(x0)), px(x1, 0)], color=T, width=5, dash=18)
    c.line([px(x1, 0), px(x1, f(x1))], color=c.mute, width=3, dash=10)
    c.line([px(x1, f(x1)), px(x2, 0)], color=T, width=5, dash=18)
    for x, y in ((x0, f(x0)), (x1, f(x1))):
        c.dot(px(x, y), 14, c.S)
    for x in (x0, x1, x2):
        c.dot(px(x, 0), 11, T)
    c.math((px(x0, 0)[0], px(x0, 0)[1] + 90), "x^{(0)}", size=64, anchor="c", color=T)
    c.math((px(x1, 0)[0] + 50, px(x1, 0)[1] + 90), "x^{(1)}", size=64, anchor="c", color=T)
    c.math((px(x2, 0)[0] - 190, px(x2, 0)[1] - 36), "x^{(2)} ≈ √2", size=64, anchor="c", color=T)
    c.text((px(1.68, -0.8)[0], px(1.68, -0.8)[1]), "dashed: tangent", size=56, color=T, anchor="ls")
    c.save(path)


def two_bus(path, theme="apple", hue=2):
    """两母线例子的单线图：平衡母线 + PQ 负荷母线。"""
    c = Canvas(2300, 1050, theme, hue=hue)
    b1, b2 = (420, 430), (1480, 430)
    c.impedance(b1, b2, r"Z = j0.1\rm{ pu}", label_side=-1, box=(170, 64))
    c.bus(b1, 260, color=c.ink)
    c.bus(b2, 260, color=c.ink)
    c.text((b1[0], b1[1] - 150), "Bus 1 · slack", size=58, bold=True, anchor="ms")
    c.math((b1[0], b1[1] - 70), "V_1 = 1.0,  δ_1 = 0", size=58, anchor="c", color=c.mute)
    c.text((b2[0], b2[1] - 150), "Bus 2 · PQ", size=58, bold=True, anchor="ms")
    c.math((b2[0], b2[1] - 70), r"\rm{unknown: }δ_2, V_2", size=58, anchor="c", color=c.S)
    c.line([b1, (b1[0], b1[1] + 190)], width=6)
    c.generator((b1[0], b1[1] + 260), 70, color=c.S)
    c.load((b2[0], b2[1] + 10), 220, color=c.S)
    c.text((b2[0] + 40, b2[1] + 150), "200 MW + j100 Mvar", size=54, anchor="ls")
    c.math((b2[0] + 40, b2[1] + 220), r"P_2 = -2.0,  Q_2 = -1.0\rm{ pu}", size=56, color=c.mute)
    c.text(((b1[0] + b2[0]) / 2, b1[1] + 120), "100 MVA base", size=48, color=c.mute, anchor="ms")
    c.save(path)


def build_all(theme="apple"):
    out = os.path.join(HERE, "figures")
    os.makedirs(out, exist_ok=True)
    newton_tangent(os.path.join(out, "newton_tangent.png"), theme)
    two_bus(os.path.join(out, "two_bus.png"), theme)


if __name__ == "__main__":
    build_all()
    print("figures ok")
