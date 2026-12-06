"""苹果风完整示例：一节 18 页的「电力系统潮流」复习课（英文）。

    python3 fetch_assets.py     # 可选：下载照片（约 6 MB）；不下载也能生成，只是没有照片
    python3 build.py            # 生成 apple-lecture.pptx（--theme apple-dark 出深色版）
    python3 ../../scripts/check.py apple-lecture.pptx
    python3 ../../scripts/render.py apple-lecture.pptx

用到的功能：整页照片（封面、章节页、结尾页）、左文右图的肖像章节页、侧栏照片、单色图标、单位 logo
（这里是生成的占位图，换成自己单位的官方 logo）、流程图（带回路）、原生图表（对数轴）、公式和推导、
例题、重点标记（!!…!! 鲜艳红、**…** 加粗、*…* 斜体）、圆润斜体的副标题和引导句、讲稿备注。
"""
import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts"))
from scholar_slides import Deck, metrics  # noqa: E402

import figures  # noqa: E402

ASSETS = os.path.join(HERE, "assets")
PHOTOS = os.path.join(ASSETS, "photos")
FIG = os.path.join(HERE, "figures")
_cred_path = os.path.join(ASSETS, "credits.json")
CREDITS = json.load(open(_cred_path, encoding="utf-8")) if os.path.exists(_cred_path) else {}
P1, P2, P3 = ("Complex power", "Power flow equations", "Newton–Raphson")
ICONS = ["lightning-bolt-outline", "transmission-tower", "refresh"]


def photo(slot, label="Photo", **kw):
    """assets/photos 里的照片；没下载时返回 None，页面就不放照片。"""
    path = os.path.join(PHOTOS, slot + ".jpg")
    if not os.path.exists(path):
        return None
    credit = CREDITS.get(slot, {}).get("credit")
    return dict(path=path, credit=f"{label}: {credit}" if credit else None, **kw)


def aside(d, slots, caption):
    """给下一页加右侧照片栏；照片不全就不加。"""
    paths = [os.path.join(PHOTOS, s + ".jpg") for s in slots]
    if not all(os.path.exists(p) for p in paths):
        return
    names = [f"{CREDITS[s]['author']} ({CREDITS[s]['license']})" for s in slots if s in CREDITS]
    d.aside(paths, caption=caption, credit=("Photos: " + "; ".join(names) + ".") if names else None)


def placeholder_logo(path):
    """占位 logo：圆形标志 + YOUR INSTITUTE。实际使用时换成自己单位的官方 logo（透明底 PNG）。"""
    from PIL import Image, ImageDraw, ImageFont
    blue = (0, 82, 150, 255)
    im = Image.new("RGBA", (1300, 360), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((10, 30, 310, 330), outline=blue, width=26)
    d.polygon([(95, 250), (160, 95), (225, 250)], outline=blue, width=22)
    bold = next((p for p in map(metrics._find, ("arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf",
                                                "DejaVuSans-Bold.ttf")) if p), None)
    try:
        f = ImageFont.truetype(bold, 118) if bold else ImageFont.load_default(118)
    except TypeError:                         # Pillow older than 10.1: the built-in font has one size
        f = ImageFont.load_default()
    d.text((370, 52), "YOUR", font=f, fill=blue)
    d.text((370, 190), "INSTITUTE", font=f, fill=blue)
    im.crop(im.getbbox()).save(path)


def build(theme="apple"):
    os.makedirs(ASSETS, exist_ok=True)
    logo = os.path.join(ASSETS, "logo-placeholder.png")
    if not os.path.exists(logo):
        placeholder_logo(logo)
    figures.build_all(theme)
    d = Deck("Power Flow Analysis", short="Example deck · Power flow", lang="en", theme=theme, mode="read",
             logo=logo)

    d.cover("Power Flow Analysis",
            subtitle="Complex power, bus types and the Newton–Raphson method",
            author="Your Name", affiliation="Your Institute",
            event="Example deck · scholar-slides", date="2026",
            photo=photo("cover", focus=(0.5, 0.45)))

    d.bullets("What you should be able to do after this lesson",
              ["Compute $P$, $Q$, $S$ and the power factor of a load, and size a capacitor that corrects it",
               "Classify buses as PQ, PV or slack, and write the power balance at each bus",
               "Carry out one Newton–Raphson power flow step by hand"],
              icons=ICONS, labels=[f"Part {k} · {t}" for k, t in enumerate((P1, P2, P3), 1)],
              notes="Three parts, one objective each. Keep this page up while explaining the plan.")

    # ---------------------------------------------------------------- Part 1
    d.section(P1, subtitle="Phasors, complex power and power factor",
              photo=photo("part1", focus=(0.6, 0.38), shade=1.12))
    d.formula("Complex power carries P and Q in one number",
              [r"\bar{S}=\bar{V}\hl{\bar{I}^{*}}=VI\angle(\varphi_v-\varphi_i)=P+jQ",
               r"S=|\bar{S}|=VI=\sqrt{P^2+Q^2},\qquad \text{p.f.}=\cos\varphi=\frac{P}{S}"],
              lead="With rms phasors $\\bar{V}$ and $\\bar{I}$, one complex number gives both kinds of power:",
              where=[(r"\varphi=\varphi_v-\varphi_i", "power factor angle"),
                     (r"P,\ Q", "real power [W] and reactive power [var]")],
              numbered=False,
              note={"label": "Common mistake",
                    "text": "!!conjugate the current, not the voltage!!. $\\bar{V}^{*}\\bar{I}$ gives the wrong sign of $Q$."},
              notes="The conjugate is on the current. Write the definition on the board before any example.")
    aside(d, ["motor"], "Induction motors are the typical lagging load that capacitors correct.")
    d.bullets("Motor loads absorb reactive power that does no work",
              ["Most industrial loads are induction motors: their current *lags* the voltage, so they absorb $Q>0$",
               "Reactive power raises the current, and with it the line losses $I^2R$, without adding useful power",
               "A parallel capacitor supplies $Q$ locally, so the source only delivers **what the load really uses**"],
              notes="Motivation for the next example: why anyone pays for capacitors.")
    d.example("A 42.13 kvar capacitor lifts the power factor to 0.95",
              "A source delivers 100 kW to a load at power factor 0.8 lagging. Find the reactive power of a parallel "
              "capacitor that raises the source power factor to 0.95 lagging.",
              [(r"\varphi_L=\cos^{-1}0.8=36.87\degree,\quad Q_L=P\tan\varphi_L=75\ \mathrm{kvar}",
                "load before correction"),
               (r"\varphi_S=\cos^{-1}0.95=18.19\degree,\quad Q_S=P\tan\varphi_S=32.87\ \mathrm{kvar}",
                "what the source still supplies"),
               (r"Q_C=Q_L-Q_S=P\left(\tan\varphi_L-\tan\varphi_S\right)", "the capacitor supplies the difference"),
               (r"=100\times(0.75-0.3287)=42.13\ \mathrm{kvar}", "")],
              answer="!!$Q_C=42.13$ kvar!!. The apparent power drawn from the source drops from 125 kVA to **105.3 kVA**.",
              notes="P stays at 100 kW; only Q changes. Ask what happens to the current.")

    # ---------------------------------------------------------------- Part 2
    d.section(P2, subtitle="Bus types and the power balance at each bus",
              photo=photo("part2", focus=(0.5, 0.4), shade=1.15))
    aside(d, ["gen_hall", "switchyard"],
          "Top: a generator hall; generator buses are PV buses. Bottom: a switchyard with no generation, a PQ bus.")
    d.table("Each bus fixes two of its four variables",
            ["Bus type", "Given", "Computed", "Typically"],
            [["Load (PQ)", "$P_k$, $Q_k$", "$V_k$, $\\delta_k$", "load buses, most of the network"],
             ["Voltage-controlled (PV)", "$P_k$, $V_k$", "$Q_k$, $\\delta_k$", "generator buses"],
             ["Slack (swing)", "$V_k$, $\\delta_k$", "$P_k$, $Q_k$", "one generator, $V=1.0$, $\\delta=0\\degree$"]],
            lead="Bus $k$ has $V_k$, $\\delta_k$, $P_k=P_{Gk}-P_{Lk}$ and $Q_k=Q_{Gk}-Q_{Lk}$. "
                 "A pure load bus therefore has !!negative!! $P_k$ and $Q_k$.",
            note={"label": "Why a slack bus",
                  "text": "losses are **unknown until the case is solved**, so one generator must cover the "
                          "difference, and the angles need a reference."},
            notes="Every bus has four numbers; two are given, two are unknown.")
    d.formula("Real and imaginary parts give two equations per bus",
              [{"tex": r"P_k=V_k\sum_{n=1}^{N}V_n\left[G_{kn}\cos(\delta_k-\delta_n)+B_{kn}\sin(\delta_k-\delta_n)\right]",
                "size": 20},
               {"tex": r"Q_k=V_k\sum_{n=1}^{N}V_n\left[G_{kn}\sin(\delta_k-\delta_n)-B_{kn}\cos(\delta_k-\delta_n)\right]",
                "size": 20}],
              where=[(r"G_{kn},\ B_{kn}", "real and imaginary parts of the admittance-matrix entry $Y_{kn}$")],
              numbered=False,
              note={"label": "Used next",
                    "text": "Newton–Raphson solves **one $P$ equation per non-slack bus** and "
                            "**one $Q$ equation per PQ bus**."},
              notes="These are the equations the next part solves.")

    # ---------------------------------------------------------------- Part 3
    d.section(P3, subtitle="Solving the power flow equations",
              photo=photo("part3", label="Portrait", focus=(0.5, 0.3), layout="right"))
    d.figure("Each Newton step follows a tangent line",
             os.path.join(FIG, "newton_tangent.png"),
             points=["At $x^{(0)}=2$ the tangent of $f(x)=x^2-2$ meets zero at $x^{(1)}=1.5$",
                     "From $x^{(1)}$ the next tangent gives $x^{(2)}=1.4167$, already close to $\\sqrt{2}=1.4142$",
                     "Each step **replaces the curve by its tangent**: the equation is *linearised* at the current guess"],
             caption="Two Newton steps on $f(x)=x^2-2$.", source="drawn for this example",
             notes="The scalar case first; the power flow version only replaces the derivative by the Jacobian.")
    d.process("Newton–Raphson repeats three steps until it converges",
              [{"title": "Initialise",
                "points": ["Flat start: $\\delta=0$ off the slack bus, $V=1$ pu at PQ buses",
                           "Fixed: $V$ at PV buses, $V$ and $\\delta$ at the slack"]},
               {"title": "Compute mismatches",
                "points": ["Evaluate $\\mathbf{f}(\\mathbf{x})$, the $P$ and $Q$ balance errors",
                           {"label": "Stop", "text": "when every mismatch is below $\\varepsilon$", "tone": "pos"}]},
               {"title": "Build the Jacobian",
                "points": ["$\\mathbf{J}$: derivatives of $\\mathbf{f}$ at the current $\\mathbf{x}$",
                           "Recomputed at every iteration"]},
               {"title": "Update",
                "points": ["Solve $\\mathbf{J}\\,\\Delta\\mathbf{x}=-\\mathbf{f}$",
                           "Set $\\mathbf{x}\\leftarrow\\mathbf{x}+\\Delta\\mathbf{x}$"]}],
              loop=(2, 4), loop_label="Next iteration",
              conclusion="In the two-bus example, three passes take the mismatch from 2.0 pu to about 0.0001 pu.",
              source="after T. Overbye, ECEN 615 notes",
              notes="Step 1 runs once; steps 2–4 form the loop, and the test in step 2 ends it.")
    d.figure("The two-bus example: a slack bus and a load",
             os.path.join(FIG, "two_bus.png"),
             points=["Bus 1 is the slack: $V_1=1.0$ and $\\delta_1=0$ are fixed",
                     "Bus 2 is a PQ bus with a 200 MW, 100 Mvar load, so $P_2=-2.0$ and $Q_2=-1.0$ pu",
                     "That leaves **two unknowns**, $\\delta_2$ and $V_2$"],
             caption="Two-bus system, 100 MVA base.", source="after T. Overbye, ECEN 615 notes",
             notes="Small enough to do by hand, big enough to show every step.")
    d.example("One Newton step takes the guess to (−0.2, 0.9)",
              r"With $P_2(\mathbf{x})=10V_2\sin\delta_2+2.0$ and $Q_2(\mathbf{x})=-10V_2\cos\delta_2+10V_2^2+1.0$, "
              r"start from the flat start $\mathbf{x}^{(0)}=[\delta_2,\ V_2]^{T}=[0,\ 1]^{T}$ and compute $\mathbf{x}^{(1)}$.",
              [(r"\mathbf{f}\left(\mathbf{x}^{(0)}\right)=\begin{bmatrix}2.0\\ 1.0\end{bmatrix}",
                "mismatches at the starting point"),
               (r"\mathbf{J}\left(\mathbf{x}^{(0)}\right)=\begin{bmatrix}10 & 0\\ 0 & 10\end{bmatrix}",
                "$\\cos0=1$, $\\sin0=0$"),
               (r"\mathbf{x}^{(1)}=\begin{bmatrix}0\\ 1\end{bmatrix}-\begin{bmatrix}10 & 0\\ 0 & 10\end{bmatrix}^{-1}"
                r"\begin{bmatrix}2.0\\ 1.0\end{bmatrix}=\begin{bmatrix}-0.2\\ 0.9\end{bmatrix}", "Newton update")],
              answer=r"!!$\delta_2^{(1)}=-0.2$ rad, $V_2^{(1)}=0.9$ pu!!. The mismatches fall from $[2.0,\ 1.0]$ "
                     r"to $[0.212,\ 0.279]$.",
              notes="Repeat the same step from the new point; the next page shows where it goes.")
    d.chart("On a log scale the mismatch falls faster at every step",
            ["0", "1", "2", "3"],
            {"ΔP₂": [2.0, 0.212, 0.0145, 0.0000906], "ΔQ₂": [1.0, 0.279, 0.0190, 0.0001175]},
            kind="line", log_y=True, x_title="Iteration", y_title="Mismatch (pu)",
            takeaway=["On a log axis, linear convergence would be a straight line; this curve bends down",
                      "The number of correct digits roughly doubles each step: !!quadratic convergence!!",
                      "Three iterations take the mismatch from about 1 pu to $10^{-4}$ pu"],
            source="after T. Overbye, ECEN 615 notes",
            notes="Quadratic convergence is why Newton–Raphson is the default power flow method.")

    # ---------------------------------------------------------------- 收尾
    d.summary(["$\\bar{S}=\\bar{V}\\bar{I}^{*}=P+jQ$. A parallel capacitor of $Q_C=P(\\tan\\varphi_L-\\tan\\varphi_S)$ "
               "corrects the power factor",
               "Each bus fixes two of $P$, $Q$, $V$, $\\delta$; the slack bus covers the unknown losses",
               "Newton–Raphson solves the nonlinear power balance by repeated linearisation, in a few "
               "iterations from a flat start"],
              title="Summary", icons=ICONS)
    d.references(["J. D. Glover, T. J. Overbye and M. S. Sarma, *Power System Analysis & Design*. Cengage Learning.",
                  "T. J. Overbye, ECEN 615 lecture notes, Texas A&M University (two-bus Newton–Raphson example)."])
    d.closing("End of the lesson", subtitle="Example deck built with scholar-slides",
              lines=["Next step: redo the two-bus iterations by hand, then check them with a power flow program"],
              photo=photo("closing", focus=(0.6, 0.5)))
    return d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--theme", default="apple", help="apple / apple-dark")
    ap.add_argument("-o", "--out", default="apple-lecture.pptx")
    a = ap.parse_args()
    if not os.path.isdir(PHOTOS):
        print("Note: assets/photos/ not found. Run fetch_assets.py first to add the photos; building without them.")
    build(a.theme).save(os.path.join(HERE, a.out))


if __name__ == "__main__":
    main()
