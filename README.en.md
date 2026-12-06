# scholar-slides

**Slides that survive a lab meeting.**

[![tests](https://github.com/tianzhaowuu/scholar-slides/actions/workflows/tests.yml/badge.svg)](https://github.com/tianzhaowuu/scholar-slides/actions/workflows/tests.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)

[中文说明](README.md)

A Claude skill that turns papers, talk scripts and lecture notes into **native, editable** PowerPoint. Equations are real Office equations you can double-click, charts are native charts, the frame is your lab's own template, every slide ends in one takeaway, and a program checks that everything fits. The deck looks the same in PowerPoint and WPS.

![Research-talk example: academic frame, evidence + interpretation + takeaway on every slide (simulated data)](docs/images/academic-overview.jpg)

## Seven things people say in lab meetings

Show AI-made slides at a group meeting and you tend to hear the lines below. The research-talk standard in this skill was written against them, and whatever a program can check is in the checker.

| What the room says | What scholar-slides does |
|---|---|
| "The style is all over the place, and it doesn't look academic." | One style for the whole deck: your lab's or university's template, one accent colour, no decoration |
| "There's almost nothing on each slide." | One full analysis per slide: evidence, interpretation, conclusion; one section of your script per slide |
| "Why is this picture here?" | Evidence only; under each figure, what every point is, the sample size and the test |
| "So what's the point?" | A takeaway bar on every slide; key table cells, image regions and data points marked in red |
| "Didn't you already say this?" | No divider or recap slides; each conclusion is made once, and repeated titles and takeaways are flagged |
| "Is that equation a screenshot?" | LaTeX becomes native Office math, editable in PowerPoint and WPS |
| "The text runs off the slide." | Text is measured with real font metrics; what doesn't fit is reported, and fonts are never shrunk quietly |

Lectures get a different style: minimal and Apple-like, with freely licensed photos that match the topic and your institution's logo.

![Lecture example: an 18-slide power flow lesson](docs/images/apple-overview.jpg)

## Features

- **Real equations.** Write LaTeX; it becomes native Office math (OMML) that stays editable in PowerPoint and WPS. Derivations align on the equals sign, and the term being discussed can be highlighted.
- **One claim per slide.** Titles are full-sentence claims. Claude drafts an outline and three sample slides for your approval before building the whole deck.
- **No silent overflow.** Text height is estimated from real font metrics. Anything that does not fit is reported, then cut, rewritten or split; fonts are never shrunk and text is never truncated with an ellipsis.
- **Checked by a program, not by assertion.** `check.py` finds overflow, overlaps, off-slide shapes, tiny fonts, fonts the audience may not have, CJK punctuation problems and AI clichés. `render.py` renders every slide to an image for visual review, optionally by a fresh-eyed subagent.
- **Research talks that read as research.** Your lab's template is applied automatically (title bar and cover taken from the template .pptx), one accent colour throughout; one analysis per slide (table + figure + interpretation); a takeaway bar on every slide, red for negative findings; table cells, images and chart points can be marked; native bar rows and forest plots included.
- **A design standard per occasion.** See *What the decks look like*.
- **Images with provenance.** Theme photos are searched on Wikimedia Commons (free licences only) and shown to you as a contact sheet before use; your institution's official logo can be added; 26 monochrome icons ship with the skill.
- **17 slide types plus free layout.** Cover, outline, part divider, bullets, figure, formula, derivation, worked example, comparison, process / flowchart (with loops for iterative methods), table, native chart, statement, summary, closing, references, image credits; `page()` places tables, bar rows, forest plots, charts, images and text side by side.
- **English and Chinese.** Chinese typography (line-breaking rules, CJK fonts) is handled, and mixed-language text works.

| Research talk: forest plot and bars, takeaway bar | Research talk: auto-sized table, evidence cell marked |
|---|---|
| ![](docs/images/academic-forest.jpg) | ![](docs/images/academic-table.jpg) |
| **Lecture: full-bleed photo cover** | **Worked example with the key result in red** |
| ![](docs/images/apple-cover.jpg) | ![](docs/images/apple-example.jpg) |
| **Side photos: the text column makes room** | **Flowchart with an iteration loop** |
| ![](docs/images/apple-aside.jpg) | ![](docs/images/apple-process.jpg) |

## Install

Python 3.9+.

**Claude Code**

```bash
git clone https://github.com/tianzhaowuu/scholar-slides.git ~/.claude/skills/scholar-slides
pip install -r ~/.claude/skills/scholar-slides/requirements.txt
```

**Claude desktop / web**: zip the repository and upload it under Skills in settings. The sandbox usually has no PowerPoint, so rendering falls back to LibreOffice (see *Platforms*).

## Use

Just ask, for example "Turn this paper into a 15-minute group-meeting talk using our lab template (attached)", "Here is my talk script, make the slides" or "Make review slides from lecture 3 in the materials folder". Claude then:

1. asks about the occasion, length, audience, *presented* / *read* / *research talk*, language, sources, affiliation and any required template;
2. writes `outline.md` with one claim, the evidence and the takeaway per slide, removes repeated conclusions, then **waits for you**;
3. renders three sample slides (for research talks: cover, one evidence slide, one table slide, in your template), then **waits for you** to approve the style;
4. for lectures, searches photos and the logo online, shows a contact sheet, then **waits for you** to pick;
5. builds the deck, runs `check.py` and `render.py`, and fixes issues (up to three rounds);
6. delivers the .pptx, an overview image and a list of things you should verify.

## Platforms

| Environment | Build .pptx | Render previews (`render.py`) | Status |
|---|---|---|---|
| macOS + Microsoft PowerPoint | ✓ | PowerPoint (most accurate) | tested |
| Windows + Microsoft PowerPoint | ✓ | PowerPoint via COM (needs `pywin32`) | implemented, untested |
| LibreOffice only (Linux, sandboxes) | ✓ | LibreOffice preview; equations and fonts may differ | implemented, untested |
| Neither | ✓ | skipped; `check.py` still runs | — |
| WPS (macOS) | — | open in WPS and export PDF for a manual comparison | tested: equations display; matrix brackets do not stretch |

Building decks and `check.py` are tested by CI on macOS, Windows and Linux (Python 3.9 to 3.15). Rendering has been tried only on macOS with PowerPoint.

## Examples

```bash
cd examples/research-talk && python3 build.py   # research talk, simulated data (no downloads)
cd ../apple-lecture
python3 fetch_assets.py        # optional: download the example photos from Wikimedia Commons (~6 MB)
python3 build.py               # apple-lecture.pptx; --theme apple-dark for the dark variant
python3 ../../scripts/check.py apple-lecture.pptx
python3 ../../scripts/render.py apple-lecture.pptx
```

`examples/research-talk` is a 7-slide research talk on simulated data (every number is computed in the script); `examples/power-flow` shows the paper style; `examples/zh-demo` is a Chinese deck.

## Tests

```bash
python3 -m unittest discover -s tests -v
```

39 cases: each example is built and run through `check.py` twice (once with the real fonts, once pretending no fonts are installed, which is what a Linux machine without Office sees), plus engine tests for input validation, overflow reporting and the formula converter. Rendering is not tested; it needs PowerPoint or LibreOffice.

Text widths are measured with the Office fonts when present. Without them the engine uses metric-compatible open fonts (Liberation Sans / Serif, Carlito, Caladea, which ship with LibreOffice), and falls back to conservative estimates if those are missing too; it says so when saving.

## What the decks look like

The skill applies a design standard (full text at the top of `SKILL.md`; the reasons are in `references/design-notes.md`). The occasion picks the style, and a deck uses only one.

**Research talks (group meetings, proposals, defences, conference talks)**

- **One style throughout**: your lab's or university's template (`scripts/template_frame.py` extracts the title bar and cover), or the built-in academic frame; one accent colour plus vivid red, no part dividers, no icons.
- **Enough on every slide**: one analysis per slide, evidence + interpretation + conclusion; one section of the talk script per slide, about 1.5 minutes each; no half-empty slides.
- **A takeaway bar on every slide**, red for negative findings.
- **Evidence is marked**: table cells, boxes and arrows on images, key chart points.
- **Only evidence images**: no mood photos or decoration; sample sizes and tests stated under each figure.
- **No repetition**: no overview or interim summary slides; each conclusion is made once.

**Lectures (courses, review notes, public lectures)**

- **Minimal Apple-like style**: white pages, a small part label above a large bold title, large rounded cards, a card grid for the summary. Structure without template clutter.
- **Colour by part**: four neighbouring cool hues (blue, teal, indigo, purple), one per part; title band, cards and icons follow it. No decorative geometry.
- **Real photos that match the content** on the cover, part dividers and closing slide, plus side photos where there is equipment or an event to show. You pick them first. Credits go into the speaker notes, not onto the slides.
- **Institution logo** bottom-right on the cover and closing slide, top-right on content slides.
- **Rounded italic subtitles** (Calibri italic; DengXian for Chinese).
- **Key points stand out**: the most important item on each slide in bold vivid red, keywords in bold, terms in italics.
- **Teaching content** explains why, includes a worked numeric example, flags common mistakes, and has figures in every part.

**Both**: every title is a claim, with no AI clichés; processes become flowcharts, with loops for iterative methods; English by default, Chinese on request; no invented data or citations.

Hard project requirements win: a school colour via `custom_colors`, the paper / Beamer themes (`navy`, `forest`, `mono`) when a formal style is required, or a lecture without photos.

## Licence and credits

- Code and docs: MIT (see `LICENSE`).
- Icons: [Material Design Icons](https://pictogrammers.com/) by Pictogrammers. Photos in the screenshots come from Wikimedia Commons; authors and licences are listed in `THIRD_PARTY_NOTICES.md`. The example photos are not stored in the repository; `fetch_assets.py` downloads them.
- Design ideas (no code copied) from [anthropics/skills](https://github.com/anthropics/skills), [luobo-ppt](https://github.com/zhouwei713/luobo-ppt), [Mck-ppt-design-skill](https://github.com/likaku/Mck-ppt-design-skill), [academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill), [frontend-slides](https://github.com/zarazhangrui/frontend-slides) and [huashu-design](https://github.com/alchaincyf/huashu-design).
