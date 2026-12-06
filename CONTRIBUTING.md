# 参与贡献 · Contributing

欢迎提 issue 和 PR。改动大的（新页型、新风格、改设计标准）请先开 issue 说一下想法。

Issues and pull requests are welcome. For larger changes (a new slide type, a new style, a change to the design standard), please open an issue first. An English summary follows the Chinese text.

## 报告问题

版面问题很难只靠文字说清，请尽量附上：

- 能重现问题的最小 `build.py`（十几行就够）
- `python3 scripts/check.py deck.pptx` 的输出
- 渲染图或截图，以及是用什么打开的（PowerPoint / WPS / LibreOffice，版本，系统）

不要贴未公开的数据和别人的 PPT；用编的数重现就行。

## 改代码

```bash
pip install -r requirements.txt
python3 -m unittest discover -s tests -v     # 生成四个示例并过 check.py，外加引擎的单元测试
```

- 测试只用标准库的 `unittest`，不需要另装东西。CI 在 macOS、Windows、Linux 上跑同一条命令。
- 改了引擎（`scripts/scholar_slides/`）以后，除了跑测试，请把受影响的示例渲染出来看一眼：
  `cd examples/research-talk && python3 build.py && python3 ../../scripts/render.py research-talk.pptx`。
  `check.py` 通过不等于看起来对。
- 修 bug 时加一个能复现它的测试。
- 读写文本文件都写明 `encoding="utf-8"`；往终端打印中文要经得起 Windows 的非 UTF-8 终端。
- 引擎的注释和报错信息是中文，测试是英文；跟着所在文件的写法就行。

## 改设计标准

`SKILL.md` 开头的设计标准决定每一套 PPT 长什么样。要改它，请在 PR 里说明：

- 针对什么场合（研究汇报还是讲课课件）、解决什么问题
- 改之前和改之后的渲染图

同时更新 `references/design-notes.md`，写下改了什么、为什么。

## 特别欢迎

- Windows + PowerPoint、LibreOffice 的渲染实测（`scripts/render.py` 这两条路径写了但没实测）
- WPS（Windows 版、Mac 版）里的显示差异
- 别的学科的示例，尤其是研究汇报
- 英文版的 `SKILL.md` 和 `references/`

## 不要提交

- 真实单位的 logo（商标）
- 没有自由许可或来源不明的图片；用到的第三方素材写进 `THIRD_PARTY_NOTICES.md`
- 生成物（`.pptx`、`*_render/`、`*.layout.json`），它们在 `.gitignore` 里

提交的内容以 MIT 许可发布（见 `LICENSE`）。

---

## In English

**Reporting a problem.** Layout problems are hard to describe in words. Please attach a minimal `build.py` that reproduces it, the output of `python3 scripts/check.py deck.pptx`, and a rendered image or screenshot with the application, version and operating system. Use made-up numbers; do not post unpublished data or someone else's slides.

**Changing code.** Run `python3 -m unittest discover -s tests -v` (standard library only; CI runs the same command on macOS, Windows and Linux). After touching the engine in `scripts/scholar_slides/`, also render the affected example and look at it, because passing `check.py` does not mean the slide looks right. Add a test with every bug fix. Always pass `encoding="utf-8"` when reading or writing text files.

**Changing the design standard.** The standard at the top of `SKILL.md` decides what every deck looks like. Say which occasion the change is for and what problem it solves, include before and after renders, and record the reason in `references/design-notes.md`.

**Especially welcome.** Render tests on Windows + PowerPoint and on LibreOffice, reports of differences in WPS, examples from other fields, and an English translation of `SKILL.md` and `references/`.

**Please do not commit** real institutions' logos, images without a free licence or a known source, or generated files.

Contributions are released under the MIT licence (see `LICENSE`).
