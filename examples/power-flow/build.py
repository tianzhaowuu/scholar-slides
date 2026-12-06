"""Sample lecture deck: power flow analysis. Exercises every page type and the formula engine.

    python3 build.py      # writes power-flow.pptx next to this file
"""
import os
import sys

SKILL = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from scholar_slides import Deck  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import figures  # noqa: E402

THREE_BUS = figures.three_bus(os.path.join(HERE, "figures", "three-bus.png"), theme="navy")   # drawn at build time
d = Deck("Power Flow Analysis", short="Power flow · Lecture 6", lang="en", theme="navy", mode="talk")

d.cover("Power Flow Analysis",
        subtitle="Bus admittance matrix, power equations and the Newton–Raphson method",
        author="Lecturer name", affiliation="Department of Electrical Engineering",
        event="Introduction to Power Systems, Lecture 6", date="November 2026",
        notes="Opening question: given loads and generation, how do we find every bus voltage?")

d.agenda(["The power flow problem", "Admittance matrix and power equations",
          "Newton–Raphson iteration", "A 6-bus example"],
         notes="Four parts. Newton–Raphson is the core of today.")

d.section("The power flow problem", slide=False)

d.figure("Each bus has four quantities, and two of them are specified",
         THREE_BUS,
         points=["At the slack bus we fix $V$ and $\\theta$; it picks up whatever power is missing",
                 "Generator buses fix $P$ and $V$",
                 "Load buses fix $P$ and $Q$",
                 "That leaves two unknowns per bus, and two equations per bus"],
         caption="A three-bus system.", source="drawn for this lecture",
         notes="Ask: why can't every bus fix P? Someone has to balance the losses.")

d.section("Admittance matrix and power equations", slide=False)

d.formula("Bus currents are linear in bus voltages",
          [r"\dot{I}=\mathbf{Y}\dot{U}",
           r"Y_{ii}=\sum_{j\in i} y_{ij},\qquad Y_{ij}=\hl{-}\,y_{ij}"],
          lead="Collect the branch admittances bus by bus:",
          where=[(r"\mathbf{Y}", "bus admittance matrix (sparse, symmetric)"),
                 (r"y_{ij}", "admittance of the branch between buses $i$ and $j$"),
                 (r"j\in i", "buses connected to bus $i$")],
          note={"label": "Watch the sign",
                "text": "the off-diagonal entry is the negative branch admittance, not its inverse."},
          notes="Build Y for the three-bus system on the board.")

d.derivation("The power flow equations come from the complex power at each bus",
             [(r"\tilde{S}_i=\dot{U}_i\,\dot{I}_i^{*}", "power injected at bus $i$"),
              (r"=\dot{U}_i\sum_{j=1}^{n}Y_{ij}^{*}\dot{U}_j^{*}", "use $\\dot{I}=\\mathbf{Y}\\dot{U}$"),
              (r"=U_i\sum_{j=1}^{n}U_j\left(G_{ij}-jB_{ij}\right)e^{j\theta_{ij}}",
               "write $Y_{ij}=G_{ij}+jB_{ij}$"),
              (r"P_i=U_i\sum_{j=1}^{n}U_j\left(G_{ij}\cos\theta_{ij}+B_{ij}\sin\theta_{ij}\right)",
               "take the real part")],
             notes="The conjugate is where students usually slip. Q follows from the imaginary part.")

d.section("Newton–Raphson iteration", slide=False)

d.formula("Each Newton step linearises the mismatch equations",
          [r"\begin{bmatrix}\Delta P\\ \Delta Q\end{bmatrix}="
           r"\hl{\begin{bmatrix}H & N\\ M & L\end{bmatrix}}"
           r"\begin{bmatrix}\Delta\theta\\ \Delta U/U\end{bmatrix}",
           r"x^{(k+1)}=x^{(k)}-\mathbf{J}^{-1}\left(x^{(k)}\right)f\left(x^{(k)}\right)"],
          where=[(r"\mathbf{J}", "Jacobian, rebuilt at every iteration"),
                 (r"\Delta P,\ \Delta Q", "power mismatches; stop when below $\\varepsilon$")],
          notes="The highlighted block is the Jacobian. It depends on the current voltages.")

d.example("Newton's method on x² = 2 doubles the correct digits each step",
          r"Find the positive root of $f(x)=x^2-2$, starting from $x_0=1$.",
          [(r"x_{k+1}=x_k-\frac{x_k^2-2}{2x_k}", "Newton update"),
           (r"x_1=1-\frac{1-2}{2}=1.5", "first iteration"),
           (r"x_2=1.5-\frac{0.25}{3}\approx 1.41667", "second iteration")],
          answer=r"$x_3\approx 1.414216$, already six correct digits.",
          notes="Ask students to predict x3 before revealing it.")

d.compare("Fast-decoupled load flow trades convergence speed for cheaper iterations",
          [{"heading": "Newton–Raphson",
            "points": ["Quadratic convergence, typically 3–5 iterations",
                       "$\\mathbf{J}$ is rebuilt and factorised every iteration",
                       "Needs a reasonable starting point"]},
           {"heading": "Fast decoupled",
            "points": ["Linear convergence, more iterations",
                       "Constant matrices, factorised once",
                       "Accurate when $R\\ll X$, as in transmission networks"]}],
          conclusion="Control centres use fast-decoupled for speed; planning studies use Newton–Raphson.",
          notes="Connect to the R/X ratio from lecture 3.")

d.section("A 6-bus example", slide=False)

d.table("On the 6-bus case, Newton–Raphson converges in four steps",
        ["Method", "Iterations", "Max mismatch (p.u.)", "Time (ms)"],
        [["Gauss–Seidel", "23", "$8.7\\times10^{-6}$", "4.1"],
         ["Newton–Raphson", "4", "$2.1\\times10^{-9}$", "2.6"],
         ["Fast decoupled", "9", "$6.3\\times10^{-7}$", "1.8"]],
        highlight=[1], source="illustrative values for a 6-bus test case",
        notes="Numbers are illustrative; students reproduce them in the exercise.")

d.chart("The Newton mismatch shrinks by orders of magnitude",
        ["0", "1", "2", "3", "4"],
        {"Newton–Raphson": [1.0, 0.12, 0.0031, 0.0000021, 0.0000000021],
         "Fast decoupled": [1.0, 0.35, 0.11, 0.036, 0.012]},
        kind="line", x_title="Iteration", y_title="Max mismatch (p.u.)",
        takeaway=["Newton–Raphson: the error is roughly squared each time",
                  "Fast decoupled: about three times smaller per step",
                  "A tolerance of $10^{-4}$ p.u. is usual in practice"],
        notes="On a log axis the Newton curve would bend downwards; worth sketching.")

d.summary(["Power flow finds every bus voltage from the specified injections",
           "The admittance matrix describes the network: $\\dot{I}=\\mathbf{Y}\\dot{U}$",
           "Newton–Raphson converges quadratically but rebuilds the Jacobian each step",
           "Fast-decoupled exploits $R\\ll X$ to keep the matrices constant"],
          contact="Exercise: compare iteration counts on your own 6-bus power flow script",
          notes="Leave this slide up during questions.")

d.references(["J. J. Grainger and W. D. Stevenson, *Power System Analysis*. New York: McGraw-Hill, 1994.",
              "W. F. Tinney and C. E. Hart, “Power flow solution by Newton’s method,” "
              "*IEEE Trans. Power App. Syst.*, vol. PAS-86, no. 11, pp. 1449–1460, 1967.",
              "B. Stott and O. Alsac, “Fast decoupled load flow,” *IEEE Trans. Power App. Syst.*, "
              "vol. PAS-93, no. 3, pp. 859–869, 1974."])

d.save(os.path.join(HERE, "power-flow.pptx"))
