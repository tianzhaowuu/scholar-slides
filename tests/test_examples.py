"""Smoke tests: every example builds and passes check.py, with the real fonts and with the font fallback.

    python3 -m unittest discover -s tests -v

The font-fallback run (SCHOLAR_SLIDES_NO_FONTS=1) is what a Linux machine without Microsoft Office fonts sees:
text widths are estimated, so the examples must keep a little slack to pass there too.
Rendering is not tested here; it needs PowerPoint or LibreOffice.
"""
import json
import os
import subprocess
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXAMPLES = ["research-talk", "power-flow", "zh-demo", "apple-lecture"]


def build_and_check(example, no_fonts):
    folder = os.path.join(ROOT, "examples", example)
    env = dict(os.environ, PYTHONIOENCODING="utf-8")      # so the captured output decodes; file I/O is left alone
    env.pop("PYTHONUTF8", None)
    env.pop("SCHOLAR_SLIDES_NO_FONTS", None)
    if no_fonts:
        env["SCHOLAR_SLIDES_NO_FONTS"] = "1"
    build = subprocess.run([sys.executable, "build.py"], cwd=folder, env=env, capture_output=True, text=True,
                           encoding="utf-8")
    if build.returncode != 0:
        return build, None
    subprocess.run([sys.executable, os.path.join(ROOT, "scripts", "check.py"), example + ".pptx"], cwd=folder, env=env,
                   capture_output=True, text=True, encoding="utf-8")
    with open(os.path.join(folder, example + ".check.json"), encoding="utf-8") as f:
        return build, json.load(f)


class Examples(unittest.TestCase):
    def run_example(self, example, no_fonts):
        build, result = build_and_check(example, no_fonts)
        self.assertEqual(build.returncode, 0, build.stderr[-2000:])
        self.assertTrue(result["passed"], json.dumps(result["fails"], ensure_ascii=False, indent=1))


def _add(example, no_fonts):
    def test(self):
        self.run_example(example, no_fonts)
    name = "test_%s_%s" % (example.replace("-", "_"), "fallback_fonts" if no_fonts else "real_fonts")
    setattr(Examples, name, test)


for _ex in EXAMPLES:
    _add(_ex, True)
    _add(_ex, False)          # last, so the files left on disk are the real-font builds

if __name__ == "__main__":
    unittest.main()
