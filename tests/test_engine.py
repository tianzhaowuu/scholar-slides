"""Unit tests for the engine: input validation, file metadata, overflow reporting, the formula converter.

    python3 -m unittest discover -s tests -v
"""
import os
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))

from scholar_slides import Deck, TexError, omml  # noqa: E402
import check  # noqa: E402


def deck(**kw):
    return Deck("Test deck", **dict(dict(lang="en", theme="academic", mode="dense"), **kw))


class Validation(unittest.TestCase):
    def test_unknown_names_list_the_valid_ones(self):
        for kw in ({"theme": "acadmic"}, {"mode": "compact"}, {"lang": "fr"}, {"font": "comic"}):
            with self.assertRaises(ValueError) as cm:
                Deck("T", **kw)
            self.assertIn("可以用", str(cm.exception))

    def test_chinese_theme_alias(self):
        self.assertEqual(Deck("T", theme="学术").style, "frame")

    def test_table_marks_must_be_inside_the_table(self):
        with self.assertRaises(ValueError):
            deck().table("T", ["a", "b"], [["1", "2"]], marks={(1, 0): "fill"})
        with self.assertRaises(ValueError):
            deck().table("T", ["a", "b"], [["1", "2"]], marks={(0, 1): "oops"})
        with self.assertRaises(ValueError):
            deck().table("T", ["a", "b"], [["1", "2", "3"]])

    def test_bars_reject_negative_values(self):
        d = deck()
        s = d.page("P")
        with self.assertRaises(ValueError):
            d.bars(s, 0.65, d.cy, 5, [("a", -1), ("b", 2)])

    def test_log_forest_rejects_non_positive_values(self):
        d = deck()
        s = d.page("P")
        with self.assertRaises(ValueError):
            d.forest(s, 0.65, d.cy, 8, [dict(label="r", est=0.0, lo=-0.5, hi=0.5)], xlim=(0.1, 10), log=True)

    def test_missing_image_is_reported(self):
        with self.assertRaises(FileNotFoundError):
            deck().figure("F", "no-such-file.png")


class Output(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.tmp.name, "t.pptx")

    def tearDown(self):
        self.tmp.cleanup()

    def test_file_properties_come_from_the_deck(self):
        d = deck()
        d.cover("A title", author="A. Author")
        d.save(self.path)
        from pptx import Presentation
        cp = Presentation(self.path).core_properties
        self.assertEqual((cp.title, cp.author, cp.last_modified_by), ("Test deck", "A. Author", "A. Author"))
        self.assertGreaterEqual(cp.created.year, 2026)

    def test_overflow_is_reported_and_fails_the_check(self):
        d = deck()
        d.bullets("Too much text for one slide", ["A long point that will not fit on the slide. " * 12] * 8)
        d.save(self.path)
        self.assertTrue(d.log, "the engine should record that the body does not fit")
        self.assertFalse(check.check(self.path, "dense")["passed"])

    def test_free_layout_page_reports_what_runs_past_the_bottom(self):
        d = deck()
        s = d.page("P", takeaway="conclusion")
        d.grid(s, 0.65, d.cy, 6, ["a", "b"], [["x", "y"]] * 30)
        d.save(self.path)
        self.assertTrue(any(o["element"] == "page" for o in d.log))

    def test_research_slide_without_takeaway_gets_a_warning(self):
        d = deck()
        d.bullets("A claim", ["one point with enough words to count as content here", "a second point with a number 42"])
        d.save(self.path)
        warns = " ".join(w["msg"] for w in check.check(self.path, "dense")["warns"])
        self.assertIn("takeaway", warns)

    def test_superscripts_do_not_trip_the_minimum_size_check(self):
        d = Deck("T", lang="en", theme="navy", mode="talk")
        d.formula("An inverse", [r"x = A^{-1} b, \quad P_{\text{max}} = 3"])
        d.save(self.path)
        self.assertTrue(check.check(self.path, "talk")["passed"])

    def test_formulas_are_native_office_math(self):
        d = deck()
        d.formula("An equation", [r"S = \sqrt{P^2 + Q^2}"], takeaway="so what")
        d.save(self.path)
        xml = zipfile.ZipFile(self.path).read("ppt/slides/slide1.xml").decode("utf-8")
        self.assertIn("<m:oMath", xml)
        self.assertIn("mc:AlternateContent", xml)       # the wrapper WPS needs


class Markup(unittest.TestCase):
    def test_significance_stars_and_prices_stay_plain_text(self):
        from scholar_slides.deck import segments
        for text in ("* p < 0.05, ** p < 0.01, *** p < 0.001", "from $12 to $8", "2 * 3 * 4 = 24", "a ** b ** c"):
            self.assertEqual(segments(text), [("t", text, None)])

    def test_marks_must_hug_the_text(self):
        from scholar_slides.deck import segments
        self.assertEqual(segments("a **bold** and !!key!! and $x^2$"),
                         [("t", "a ", None), ("t", "bold", "bold"), ("t", " and ", None), ("t", "key", "vivid"),
                          ("t", " and ", None), ("m", "x^2", None)])

    def test_backslash_escapes_give_literal_characters(self):
        from scholar_slides.deck import visible
        self.assertEqual(visible("costs \\$5, a literal \\* star"), "costs $5, a literal * star")


class Robustness(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.tmp.name, "t.pptx")

    def tearDown(self):
        self.tmp.cleanup()

    def test_colours_accept_hash_and_reject_names(self):
        self.assertEqual(deck(custom_colors={"primary": "#8b0012"}).c["primary"], "8B0012")
        with self.assertRaises(ValueError):
            deck(custom_colors={"primary": "red"})

    def test_saving_twice_does_not_repeat_the_page_total(self):
        d = deck()
        d.bullets("A", ["x"], takeaway="y")
        d.bullets("B", ["x"], takeaway="y")
        d.save(self.path)
        d.save(self.path)
        self.assertEqual([s.text_frame.text for s in d.prs.slides[1].shapes if s.name == "pagenum"], ["2 / 2"])

    def test_scatter_chart_stays_inside_the_content_area(self):
        d = deck()
        d.chart("C", None, {"A": [(1, 2), (10, 0.5)]}, kind="scatter", takeaway="x")
        chart = [s for s in d.prs.slides[0].shapes if s.name == "chart"][0]
        self.assertAlmostEqual(chart.left / 914400, 0.65, places=2)

    def test_line_end_labels_get_room_beside_the_plot(self):
        d = deck()
        d.chart("C", ["a", "b", "c"], {"Flipped": [1, 2, 5], "Lecture": [1, 1.5, 2]}, kind="line", takeaway="x")
        d.chart("C2", ["a", "b", "c"], {"A very long series name that would eat the plot": [1, 2, 5], "B": [1, 1.5, 2]},
                kind="line", takeaway="y")
        d.save(self.path)
        z = zipfile.ZipFile(self.path)
        charts = sorted(n for n in z.namelist() if n.startswith("ppt/charts/chart"))
        short, long_ = (z.read(n).decode("utf-8") for n in charts)
        z.close()
        self.assertIn("<c:manualLayout>", short)          # the plot is narrowed, the names sit to its right
        self.assertIn('wrap="none"', short)
        self.assertNotIn("<c:legend>", short)
        self.assertNotIn("<c:manualLayout>", long_)       # too long to put beside the plot: a legend instead
        self.assertIn("<c:legend>", long_)

    def test_formula_wider_than_its_box_is_reported(self):
        d = deck()
        d.formula("Too wide", ["y = " + " + ".join("a_{%d} x^{%d}" % (k, k) for k in range(1, 40))], takeaway="x")
        d.save(self.path)
        self.assertTrue(any(o.get("dim") == "w" for o in d.log))
        self.assertFalse(check.check(self.path, "dense")["passed"])

    def test_forest_values_must_be_inside_the_axis(self):
        d = deck()
        s = d.page("P")
        with self.assertRaises(ValueError):
            d.forest(s, 0.65, d.cy, 8, [dict(label="r", est=6, lo=5, hi=7)], xlim=(0.5, 4), ref=1)

    def test_forest_interval_past_the_axis_gets_arrowheads(self):
        d = deck()
        s = d.page("P")
        d.forest(s, 0.65, d.cy, 8, [dict(label="wide", est=1.2, lo=0.2, hi=9.0)], xlim=(0.5, 4), ticks=[1, 2], log=True)
        d.save(self.path)
        xml = zipfile.ZipFile(self.path).read("ppt/slides/slide1.xml").decode("utf-8")
        self.assertEqual(xml.count('tailEnd type="triangle"'), 2)

    def test_a_half_empty_column_is_recorded(self):
        d = deck()
        s = d.page("P", takeaway="c")
        (lx, lw), (rx, rw) = d.split(0.5)
        d.grid(s, lx, d.cy, lw, ["a", "b"], [["x", "y"]] * 9)
        d.para(s, rx, d.cy, rw, "one short line")
        d.save(self.path)
        import json
        with open(self.path.replace(".pptx", ".layout.json"), encoding="utf-8") as f:
            cols = json.load(f)["pages"][0]["col_fill"]
        self.assertGreater(cols[0], 0.6)
        self.assertLess(cols[1], 0.2)


class Formulas(unittest.TestCase):
    def test_percent_is_a_percent_sign(self):
        self.assertIn(">95%<", omml("95%")[0])

    def test_blackboard_bold_uses_the_unicode_letter(self):
        self.assertIn("ℝ", omml(r"\mathbb{R}^n")[0])

    def test_unknown_delimiter_raises(self):
        with self.assertRaises(TexError):
            omml(r"\left\foo x \right)")

    def test_structures_carry_their_own_colour(self):
        xml = omml(r"\hl{\begin{bmatrix}a\\b\end{bmatrix}} \begin{bmatrix}c\\d\end{bmatrix}", palette={"accent": "AA0000"})[0]
        import re
        cols = re.findall(r'<m:dPr>.*?<m:ctrlPr>.*?srgbClr val="([0-9A-F]{6})"', xml)
        self.assertEqual(cols, ["AA0000", "222222"])      # highlighted brackets, then plain ones

    def test_plain_text_in_a_script_is_written_smaller(self):
        import re
        xml = omml(r"P_{\text{max}} + x^{-1}", size_pt=20)[0]
        sizes = dict(re.findall(r'sz="(\d+)"[^>]*>(?:(?!<m:t).)*<m:t[^>]*>([^<]+)</m:t>', xml))
        small = [int(sz) for sz, text in re.findall(r'sz="(\d+)"[^>]*>(?:(?!<m:t).)*<m:t[^>]*>([^<]+)</m:t>', xml) if text in ("max", "−1")]
        self.assertEqual(small, [1460, 1460])

    def test_escaped_braces_inside_a_subscript(self):
        self.assertIn("{1,…,n}", "".join(__import__("re").findall(r"<m:t[^>]*>([^<]*)</m:t>", omml(r"\sum_{i\in\{1,\dots,n\}} x_i")[0])))

    def test_fraction_becomes_a_fraction_element(self):
        self.assertIn("m:f", omml(r"\frac{a}{b}")[0])

    def test_unsupported_command_raises(self):
        with self.assertRaises(TexError):
            omml(r"\notacommand{x}")


if __name__ == "__main__":
    unittest.main()
