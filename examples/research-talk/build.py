"""Research talk example: academic frame style, dense pages, a takeaway bar on every slide, marked evidence.

    python3 build.py      # writes research-talk.pptx next to this file

The study is SIMULATED: every number on the slides is computed below from a seeded random generator,
so the example is honest about where its numbers come from. It shows the free-layout API
(page / split / heading / grid / bars / forest / plot / para) next to the fixed page types.
"""
import math
import os
import random
import sys

SKILL = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from scholar_slides import Deck  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))

# ------------------------------------------------------------------ simulated study
SEED = 6
rng = random.Random(SEED)
SECTIONS = ["A", "B", "C", "D", "E", "F"]
EFFECT = {"A": 6.0, "B": 5.0, "C": 7.0, "D": -1.0, "E": 5.5, "F": 4.5}      # D changed instructor mid-term
N = {"A": (38, 36), "B": (42, 40), "C": (31, 33), "D": (35, 37), "E": (40, 41), "F": (29, 30)}


def simulate(sec):
    out = {}
    for arm, n, eff in (("flip", N[sec][0], EFFECT[sec]), ("lect", N[sec][1], 0.0)):
        students = []
        for _ in range(n):
            gpa = min(4.0, max(1.5, rng.gauss(3.0, 0.45)))
            attend = min(1.0, max(0.3, rng.gauss(0.86, 0.1)))
            score = 40 + 9 * gpa + eff * (0.6 + 0.4 * attend) + rng.gauss(0, 8)
            weeks = [55 + 9 * gpa / 3 + (eff * min(w, 6) / 6 if w >= 3 else 0) + rng.gauss(0, 6) for w in range(1, 11)]
            students.append(dict(gpa=gpa, attend=attend, score=min(score, 100), weeks=weeks))
        out[arm] = students
    return out


DATA = {s: simulate(s) for s in SECTIONS}


def mean(xs):
    return sum(xs) / len(xs)


def var(xs):
    m = mean(xs)
    return sum((x - m) ** 2 for x in xs) / (len(xs) - 1)


def diff_ci(a, b):
    """Mean difference a − b with a normal-approximation 95% CI."""
    d = mean(a) - mean(b)
    se = math.sqrt(var(a) / len(a) + var(b) / len(b))
    return d, d - 1.96 * se, d + 1.96 * se, se


def pooled(rows):
    """Inverse-variance (fixed-effect) pooled difference."""
    w = [1 / r[3] ** 2 for r in rows]
    est = sum(wi * r[0] for wi, r in zip(w, rows)) / sum(w)
    se = math.sqrt(1 / sum(w))
    return est, est - 1.96 * se, est + 1.96 * se, se


def scores(sec, arm, keep=lambda s: True):
    return [s["score"] for s in DATA[sec][arm] if keep(s)]


PER = {s: diff_ci(scores(s, "flip"), scores(s, "lect")) for s in SECTIONS}
POOL = pooled([PER[s] for s in SECTIONS])
POOL_NO_D = pooled([PER[s] for s in SECTIONS if s != "D"])
ATT = pooled([diff_ci(scores(s, "flip", lambda x: x["attend"] >= 0.8), scores(s, "lect", lambda x: x["attend"] >= 0.8))
              for s in SECTIONS])
N_ATT = sum(1 for s in SECTIONS for arm in ("flip", "lect") for st in DATA[s][arm] if st["attend"] >= 0.8)


def adjusted(sec):
    """Difference after regressing out prior GPA (pooled slope within the section)."""
    allst = DATA[sec]["flip"] + DATA[sec]["lect"]
    mg, ms = mean([s["gpa"] for s in allst]), mean([s["score"] for s in allst])
    slope = sum((s["gpa"] - mg) * (s["score"] - ms) for s in allst) / sum((s["gpa"] - mg) ** 2 for s in allst)
    adj = {arm: [s["score"] - slope * (s["gpa"] - mg) for s in DATA[sec][arm]] for arm in ("flip", "lect")}
    return diff_ci(adj["flip"], adj["lect"])


ADJ = pooled([adjusted(s) for s in SECTIONS])
PASS = {arm: 100 * mean([1.0 if st["score"] >= 60 else 0.0 for s in SECTIONS for st in DATA[s][arm]])
        for arm in ("flip", "lect")}
WEEKS = {arm: [mean([st["weeks"][w] for s in SECTIONS if s != "D" for st in DATA[s][arm]]) for w in range(10)]
         for arm in ("flip", "lect")}
GAP = [f - l for f, l in zip(WEEKS["flip"], WEEKS["lect"])]
N_ALL = sum(a + b for a, b in N.values())
MEAN = {arm: mean([st["score"] for s in SECTIONS for st in DATA[s][arm]]) for arm in ("flip", "lect")}


GPA_GAP = max(abs(mean([st["gpa"] for st in DATA[s]["flip"]]) - mean([st["gpa"] for st in DATA[s]["lect"]]))
              for s in SECTIONS)
BELOW = [s for s in SECTIONS if PER[s][0] < 0]
N_POS = sum(PER[s][0] > 0 for s in SECTIONS)
WORDS = {3: "three", 4: "four", 5: "five", 6: "all six"}
OPEN = next(w for w in range(10) if GAP[w] > 1.5)              # first week with a gap above 1.5 points
PEAK = max(range(10), key=lambda w: GAP[w])
POWER = 100 * 0.5 * (1 + math.erf((3 / POOL[3] - 1.96) / math.sqrt(2)))   # power for a 3-point gain at this precision


def verdict(r):
    return "No" if r[1] > 0 else "Yes: the CI includes 0"


def f1(x):
    s = f"{x:.1f}"
    return "0.0" if s == "-0.0" else s.replace("-", "−")


def ci(r):
    return f"{f1(r[0])} ({f1(r[1])} to {f1(r[2])})"


# ------------------------------------------------------------------ deck
d = Deck("Flipped sessions in Intro Statistics", short="Flipped sessions · group meeting", lang="en",
         theme="academic", mode="dense")

d.cover(f"Flipped sessions raised Intro Statistics exam scores by about {POOL[0]:.0f} points",
        subtitle="A six-section comparison. Simulated data: a layout example for scholar-slides",
        author="Author Name", affiliation="Department, University",
        event="Group meeting", date="November 2026",
        notes="One question today: do flipped sessions raise the final exam score, and is the effect the same everywhere?")

# 1  design: table of sections + design notes
s = d.page(f"Six sections, {N_ALL} students: the two arms started out alike",
           takeaway=f"Prior GPA differs by at most {GPA_GAP:.2f} between arms, so score differences are not a selection effect",
           notes="Each section ran one flipped and one lecture group. Prior GPA is the main confounder; it is balanced.")
(lx, lw), (rx, rw) = d.split(0.6)
y = d.heading(s, lx, d.cy, lw, "Students per arm and prior GPA")
rows = []
for sec in SECTIONS:
    gf, gl = mean([st["gpa"] for st in DATA[sec]["flip"]]), mean([st["gpa"] for st in DATA[sec]["lect"]])
    rows.append([f"Section {sec}", str(N[sec][0]), str(N[sec][1]), f"{gf:.2f}", f"{gl:.2f}", f1(gf - gl)])
y = d.grid(s, lx, y, lw, ["Section", "Flipped n", "Lecture n", "GPA flipped", "GPA lecture", "Difference"], rows,
           marks={(3, 0): "bold"}, size=15)
d.para(s, lx, y + 0.1, lw, "Section D changed instructor in week 5 (**bold**); it is kept in the main analysis.",
       muted=True)
y = d.heading(s, rx, d.cy, rw, "Design")
y = d.para(s, rx, y, rw, ["Students chose a time slot; slots were assigned to arms by coin flip",
                          "Same syllabus, problem sets and final exam in both arms",
                          "Final exam graded blind to arm by two graders",
                          "Primary outcome: final exam score (0–100)",
                          "Each section is analysed on its own, then pooled with inverse-variance weights"],
           bullet=True, after=8, size=15)
d.para(s, rx, y + 0.15, rw, f"Largest GPA gap between arms in any section: {GPA_GAP:.2f}.", muted=True)

# 2  main result: forest plot + pass-rate bars
s = d.page(f"Flipped groups scored {f1(POOL[0])} points higher, in {WORDS[N_POS]} of six sections",
           takeaway={"text": f"Pooled gain {f1(POOL[0])} points (95% CI {f1(POOL[1])} to {f1(POOL[2])}): "
                             f"only section {', '.join(BELOW)}, which changed instructor, is below zero", "tone": "accent"},
           notes=f"Read the forest plot row by row. {N_POS} sections favour flipped sessions; D does not.")
(lx, lw), (rx, rw) = d.split(0.64)
y = d.heading(s, lx, d.cy, lw, "Final exam: flipped minus lecture (points)")
frows = []
for sec in SECTIONS:
    r = PER[sec]
    frows.append(dict(label=f"Section {sec}", est=r[0], lo=r[1], hi=r[2], vals=[str(sum(N[sec])), ci(r)],
                      tone="key" if sec == "D" else "text", bold=sec == "D"))
frows.append(dict(label="Pooled", est=POOL[0], lo=POOL[1], hi=POOL[2], vals=[str(N_ALL), ci(POOL)], tone="accent",
                  bold=True, shape="diamond"))
y = d.forest(s, lx, y, lw, frows, xlim=(-8, 14), ticks=[-5, 0, 5, 10], ref=0, cols=["n", "Difference (95% CI)"],
             label="Section", ref_label="No effect", left_note="← Lecture better", right_note="Flipped better →")
d.para(s, lx, y + 0.1, lw, "Fixed-effect inverse-variance pooling; section D changed instructor mid-term.", muted=True)
y = d.heading(s, rx, d.cy, rw, "Passed the final (score ≥ 60)")
y = d.bars(s, rx, y, rw, [("Lecture", round(PASS["lect"], 1), "muted"), ("Flipped", round(PASS["flip"], 1))],
           vmax=100, fmt="{:.1f}%")
y = d.para(s, rx, y + 0.15, rw, f"!!{f1(PASS['flip'] - PASS['lect'])} percentage points!! more students passed "
                                "in flipped groups, all six sections combined.")
y = d.heading(s, rx, y + 0.35, rw, "Mean final exam score (0–100)")
y = d.bars(s, rx, y, rw, [("Lecture", round(MEAN["lect"], 1), "muted"), ("Flipped", round(MEAN["flip"], 1))],
           vmax=100, fmt="{:.1f}")
d.para(s, rx, y + 0.15, rw, f"Raw means differ by {f1(MEAN['flip'] - MEAN['lect'])} points. The pooled estimate on the "
                            "left weights each section by its precision.", muted=True)

# 3  chart: weekly quizzes
peak = PEAK
d.chart(f"The gap opens in week {OPEN + 1}, when problem sets get harder",
        [f"W{w + 1}" for w in range(10)], {"Flipped": [round(v, 1) for v in WEEKS["flip"]],
                                          "Lecture": [round(v, 1) for v in WEEKS["lect"]]},
        kind="line", y_title="Weekly quiz average", highlight=[(0, peak)], number_format=".1f",
        y_range=(math.floor(min(WEEKS["lect"] + WEEKS["flip"])) - 2, math.ceil(max(WEEKS["lect"] + WEEKS["flip"])) + 2),
        points=[f"Weeks 1–{OPEN}: the arms are **within {max(abs(g) for g in GAP[:OPEN]):.1f} points**",
                f"Largest gap in week {peak + 1}: !!{GAP[peak]:.1f} points!!",
                "Section D is left out: its instructor change in week 5 would mask the pattern"],
        takeaway="Flipped groups pull ahead exactly when the material turns from definitions to problem solving",
        notes="Weekly quizzes show when the difference appears; it is not there at the start.")

# 4  robustness table (fixed page type, auto-sized)
d.table("The gain survives four alternative analyses",
        ["Analysis", "Students", "Difference (95% CI)", "Changes the conclusion?"],
        [["Main analysis (all six sections)", str(N_ALL), ci(POOL), "—"],
         ["Adjusted for prior GPA", str(N_ALL), ci(ADJ), verdict(ADJ)],
         ["Without section D", str(N_ALL - sum(N["D"])), ci(POOL_NO_D),
          verdict(POOL_NO_D) + (": the gain gets larger" if POOL_NO_D[0] > POOL[0] else "")],
         ["Attendance ≥ 80% only", str(N_ATT), ci(ATT), verdict(ATT)],
         ["Section D alone", str(sum(N["D"])), ci(PER["D"]), verdict(PER["D"])]],
        marks={(2, 2): "fill", (4, 3): "key"},
        takeaway="Every pooled analysis shows a gain; only section D on its own does not",
        notes="Each row changes one decision. None of the pooled analyses moves the estimate below zero.")

# 5  next steps as a small table + plan
s = d.page("Next term: two more courses and a follow-up exam",
           takeaway="Next term answers the two open questions: other instructors, and whether the gain lasts",
           notes="The plan answers the two limits of this study: it ran with one set of instructors, and for one term.")
(lx, lw), (rx, rw) = d.split(0.55)
y = d.heading(s, lx, d.cy, lw, "Open question → what we will do")
y = d.grid(s, lx, y, lw, ["Open question", "Plan", "Ready by"],
           [["Instructor dependence", "Same design in 2 courses, 4 instructors", "Week 1"],
            ["Durability", "Unannounced re-test 8 weeks after the final", "Week 18"],
            ["Mechanism", "Log time on pre-class videos per student", "Week 1"],
            ["Section D", "Interview the two instructors about week 5", "Week 2"]],
           marks={(0, 0): "fill"}, size=16)
d.para(s, lx, y + 0.12, lw, "Instructor dependence comes first: section D is the only result that points the other way.",
       muted=True)
y = d.heading(s, rx, d.cy, rw, "Decided before seeing new data")
y = d.para(s, rx, y, rw, ["Primary outcome and analysis are fixed now (this deck, slide 3)",
                          f"With this term's precision (SE {POOL[3]:.1f}), 6 sections give {POWER:.0f}% power for a 3-point gain",
                          "Section-level results shown even when they disagree"], bullet=True, after=6)
y = d.heading(s, rx, y + 0.3, rw, "Decision rule, also fixed now")
d.grid(s, rx, y, rw, ["Pooled gain next term", "Decision"],
       [["Below 1 point", "Stop; report a null result"],
        ["1 to 3 points", "Flip only the problem-solving weeks"],
        ["Above 3 points in both courses", "Recommend to the department"]], marks={(2, 1): "bold"})

# 6  conclusions: what the data support and what they do not (the last slide; stay on it for questions)
d.compare("Flipped sessions helped in this course, which is not yet a general result",
          [{"heading": "Supported by the data",
            "points": [(f"Exam scores rose by about {f1(POOL[0])} points", [f"{WORDS[N_POS].capitalize()} of six sections, pooled CI above zero"]),
                       ("The gain appears once problem solving starts", [f"Weekly gap peaks at {GAP[peak]:.1f} points"]),
                       ("Not explained by prior GPA", ["Adjusted estimate " + ci(ADJ)])]},
           {"heading": "Not supported yet",
            "points": [("That it works with any instructor", ["Section D reversed after an instructor change"]),
                       ("That it works in other courses", ["One course, one term, one exam"]),
                       ("!!That the effect lasts!!", ["No follow-up exam"])]}],
          takeaway={"text": "Claim a gain in this course; test other courses and instructors before recommending it",
                    "tone": "warn"},
          notes="Last slide: stay here for questions. Be explicit about the limits before anyone asks.")

d.save(os.path.join(HERE, "research-talk.pptx"))
