"""The three-bus diagram used by this example and by zh-demo, drawn with the skill's own scholar_slides.draw.Canvas.

    python3 figures.py        # writes figures/three-bus.png (build.py calls this automatically)

Labels sit outside the lines so nothing overlaps. Font sizes follow the skill's rule (labels at least 11 pt
at the size the figure has on the slide): 68 px on a canvas about 2,900 px wide is 11 pt when shown 6.5 inches wide.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "scripts"))
from scholar_slides.draw import Canvas  # noqa: E402

LABELS = {
    "en": (("Bus 1", "Slack: V and θ given"), ("Bus 2", "PV: P and V given"), ("Bus 3", "PQ: P and Q given")),
    "zh": (("母线 1", "平衡节点：给定 V、θ"), ("母线 2", "PV 节点：给定 P、V"), ("母线 3", "PQ 节点：给定 P、Q")),
}


def three_bus(path, theme="navy", lang="en"):
    """Two generators and one load on a three-bus ring."""
    c = Canvas(3200, 1500, theme)
    b1, b2, b3 = (1000, 520), (2200, 520), (1600, 1180)
    for a, b in ((b1, b2), (b1, b3), (b2, b3)):            # lines end on the bus bars
        c.line([a, b], color=c.mute, width=7)
    for b in (b1, b2, b3):
        c.bus(b, 420, color=c.ink, width=22)
    for b in (b1, b2):                                      # generators above their buses
        c.line([b, (b[0], b[1] - 150)], color=c.S, width=7)
        c.generator((b[0], b[1] - 230), 80, color=c.S)
    c.load((b3[0], b3[1] + 10), 190, color=c.S)
    (n1, t1), (n2, t2), (n3, t3) = LABELS[lang]
    c.text((b1[0] - 240, b1[1] - 60), n1, size=84, bold=True, anchor="rs")
    c.text((b1[0] - 240, b1[1] + 40), t1, size=68, color=c.mute, anchor="rs")
    c.text((b2[0] + 240, b2[1] - 60), n2, size=84, bold=True, anchor="ls")
    c.text((b2[0] + 240, b2[1] + 40), t2, size=68, color=c.mute, anchor="ls")
    c.text((b3[0] + 250, b3[1] + 90), n3, size=84, bold=True, anchor="ls")
    c.text((b3[0] + 250, b3[1] + 190), t3, size=68, color=c.mute, anchor="ls")
    return c.save(path)


if __name__ == "__main__":
    print(three_bus(os.path.join(HERE, "figures", "three-bus.png")))
