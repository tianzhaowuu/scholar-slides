# scholar-slides

**经得起组会的学术 PPT，让 Claude 来做。**

[![tests](https://github.com/tianzhaowuu/scholar-slides/actions/workflows/tests.yml/badge.svg)](https://github.com/tianzhaowuu/scholar-slides/actions/workflows/tests.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)

[English](README.en.md)

一个给 Claude 用的 skill。把论文、讲稿、讲义交给它，拿回一份**原生可编辑**的 .pptx：公式双击就能改，图表是原生图表，套的是你课题组的模板，每页底部一条结论，放不放得下由程序检查。在 PowerPoint 和 WPS 里打开都一样。

![研究汇报示例：学术外框，每页证据 + 解读 + 结论条（模拟数据）](docs/images/academic-overview.jpg)

## 组会上常听到的七句话

AI 做的 PPT 拿到组会上，常听到下面这几句。这个 skill 的研究汇报标准就是照着它们定的，能用程序查的都写进了检查脚本。

| 组会上听到的 | scholar-slides 的做法 |
|---|---|
| 「风格不统一，不太学术」 | 整套只用一种风格：套课题组或学校的模板，全篇一个主色，不加装饰 |
| 「每页信息量太低」 | 一页讲透一个分析：证据、解读、结论；讲稿一节对应一页 |
| 「这张图放这儿干什么」 | 只放证据图；图下写清每个点是什么、样本量和检验方法 |
| 「重点在哪」 | 每页底部一条结论；表格的格子、图上的区域、图表的数据点可以标红 |
| 「前面不是讲过了吗」 | 不出章节页和中途小结，同一个结论只讲一次；标题、结论条重复会被查出来 |
| 「公式怎么是截图」 | LaTeX 转成 Office 原生公式，在 PowerPoint 和 WPS 里都能双击编辑 |
| 「字出框了」 | 按真实字宽算每段文字的高度，放不下就报出来，不偷偷缩字号 |

上课用另一套风格：苹果式极简，按主题配自由许可的照片，加单位 logo。

![讲课课件示例：18 页的电力系统潮流复习课](docs/images/apple-overview.jpg)

## 特点

- **公式是真公式**：用 LaTeX 写，自动转成 Office 原生公式，在 PowerPoint 和 WPS 里都能双击编辑。推导按等号对齐，正在讲的那一项可以单独上色。
- **每页一个结论**：标题写成一句主张；先列大纲、做样张，你确认了才生成整套。
- **不会溢出**：按真实字宽估算每段文字的高度。放不下就报出来，由人删字、拆页，不偷偷缩字号，也不用省略号截断。
- **程序判定，不靠嘴说**：`check.py` 查放不下、重叠、越界、字号下限、对方电脑缺字体、中文标点、AI 套话；`render.py` 渲染成图逐页看，还可以让子代理用新眼光复查。
- **研究汇报够学术**：套课题组或学校模板（从模板 .pptx 里自动取标题栏和封面），全篇一个主色；一页讲透一个分析（表 + 图 + 解读）；每页底部一条结论，否定的结论用红条；表格格子、图片、图表数据点都能标出重点；自带原生的条形、森林图。
- **统一的设计标准**：研究汇报和讲课课件各有一套，见下文「做出来的 PPT 是什么样」。
- **配图有出处**：按主题从 Wikimedia Commons 找自由许可的照片，拼成候选图给你挑；知道作者单位就找它的官方 logo；26 个单色图标随 skill 附带。
- **页型齐全**：封面、目录、章节页、要点、图文、公式、推导、例题、对比、流程图（可画循环回路）、三线表、原生图表、结论、参考文献等 17 种，外加自由排版 `page()`，一页里并排放表格、条形、森林图、图表、图片和文字。
- **中英文都行**：中文用微软雅黑、等线，自动处理避头尾；英文为主的稿子也能混排中文。

| 研究汇报：森林图 + 条形，底部结论条 | 研究汇报：表格自动定字号，依据格子标红 |
|---|---|
| ![](docs/images/academic-forest.jpg) | ![](docs/images/academic-table.jpg) |
| **讲课课件：整页照片封面** | **例题：分步推导，答案用鲜艳红标出** |
| ![](docs/images/apple-cover.jpg) | ![](docs/images/apple-example.jpg) |
| **侧栏照片：正文自动让出一栏** | **流程图：迭代算法画出回路** |
| ![](docs/images/apple-aside.jpg) | ![](docs/images/apple-process.jpg) |

论文风和中文示例：

![论文风示例](docs/images/paper-overview.jpg)
![中文示例](docs/images/zh-overview.jpg)

## 适合做什么

| 场合 | 结构 |
|---|---|
| 组会、课题汇报 | 讲稿一节一页；每页证据 + 解读 + 结论条；不出章节页和中途小结，结论只讲一次 |
| 会议报告 | 问题 → 方法 → 一页一个发现 → 结论页收尾，答疑时停在结论页 |
| 开题、答辩 | 加「研究问题」「创新点」「已发表成果」页，附录备好预想的提问 |
| 讲座、上课、复习课件 | 学习目标 → 每个概念：直觉、公式、推导、带数字的例题、易错点 → 小结 |
| 习题讲解 | 题目 → 分步解（按等号对齐）→ 答案 |

开始时会问你是**讲给人听**（每页约 45 词，字大）、**发给人看**（每页约 100 词，可以自学），还是**研究汇报**（dense：正文 14–16 磅，证据多），据此控制每页的信息量。

## 安装

需要 Python 3.9 以上。

**Claude Code**：

```bash
git clone https://github.com/tianzhaowuu/scholar-slides.git ~/.claude/skills/scholar-slides
pip install -r ~/.claude/skills/scholar-slides/requirements.txt
```

**Claude 桌面版、网页版**：把仓库打包成 zip，在设置里的 Skills 上传。沙盒里通常没有 PowerPoint，渲染会退回 LibreOffice（见下文「平台」）。

## 使用

装好以后直接说要做什么，不用提 skill 的名字，例如：

- 「把这篇论文做成 15 分钟的组会报告，用课题组的模板（附上模板 .pptx）」
- 「这是我的组会讲解稿，做成 PPT」
- 「用 materials 里的第 3 讲讲义做一份复习课件，英文」
- 「做一个开题答辩 PPT，学校是 ××大学」

Claude 会按这个流程走，中间停 4 次等你确认：

1. **问清楚**：场合、时长、听众、讲给人听还是发给人看、语言、素材、作者单位、有没有必须套用的模板
2. **大纲**：写 `outline.md`，每页一句结论式标题、证据和结论条，去掉重复的结论，等你确认
3. **三页样张**：研究汇报是封面、一页证据页、一页表格页（套好模板）；讲课课件是封面、公式页、图表页。渲染给你看，等你确认风格
4. **照片和 logo**（讲课课件，要联网）：列出每个位置要什么画面，你同意后下载候选，拼成缩略图，等你挑
5. **生成整套**：检查、渲染、逐页看图修改，最多三轮
6. **交付**：.pptx、总览图、需要你核对的地方

## 平台

| 环境 | 生成 .pptx | 渲染看图（`render.py`） | 状态 |
|---|---|---|---|
| macOS + Microsoft PowerPoint | ✓ | PowerPoint（最准） | 已实测 |
| Windows + Microsoft PowerPoint | ✓ | PowerPoint，通过 COM（需要 `pywin32`） | 代码已写，未实测 |
| 只有 LibreOffice（Linux、沙盒） | ✓ | LibreOffice 预览，公式和字体可能有出入 | 代码已写，未实测 |
| 什么都没有 | ✓ | 跳过渲染，`check.py` 照常检查 | — |
| WPS（Mac） | — | 用 WPS 打开、导出 PDF 人工对比 | 已实测：公式正常显示，矩阵括号不会拉长 |

生成 .pptx 和 `check.py` 由 CI 在 macOS、Windows、Linux 上测试（Python 3.9 到 3.15）；渲染只在 macOS + PowerPoint 上实测过。

字宽估算优先用 Office 自带的字体文件（微软雅黑、Arial、Calibri、Cambria）。没装 Office 时用字宽相同的开源字体顶替（Liberation Sans / Serif、Carlito、Caladea，装了 LibreOffice 一般就有）；都没有时用近似值，偏保守，保存时会说明。

## 示例

```bash
cd examples/apple-lecture
python3 fetch_assets.py        # 可选：从 Wikimedia Commons 下载示例照片（约 6 MB）
python3 build.py               # 生成 apple-lecture.pptx；--theme apple-dark 出深色版
python3 ../../scripts/check.py apple-lecture.pptx
python3 ../../scripts/render.py apple-lecture.pptx
```

| 示例 | 内容 |
|---|---|
| `examples/research-talk` | 研究汇报（7 页，模拟数据，数字都由脚本算出）：学术外框、自由排版页、森林图、条形、表格标重点、结论条 |
| `examples/apple-lecture` | 苹果风完整示范（18 页）：整页照片、肖像章节页、侧栏照片、图标、占位 logo、流程图、对数轴图表、重点标记 |
| `examples/power-flow` | 论文风（navy），12 页；示意图在运行时用 `draw.py` 画出 |
| `examples/zh-demo` | 中文（forest），7 页 |

## 测试

```bash
python3 -m unittest discover -s tests -v
```

39 个用例：四个示例各生成一遍并过 `check.py`（一遍用真实字体，一遍假装没有任何字体，也就是没装 Office 的 Linux 的情况），加上引擎的输入校验、放不下的报告和公式转换。渲染不在测试里，它需要 PowerPoint 或 LibreOffice。

## 做出来的 PPT 是什么样

这是 skill 的设计标准（完整版在 `SKILL.md` 开头，每条的来由在 `references/design-notes.md`）。先按场合定风格，整套只用一种。

**研究汇报（组会、开题、答辩、会议报告）**：

- **一种风格贯穿全篇**：套课题组或学校模板（`scripts/template_frame.py` 取标题栏和封面），没有模板用内置学术风；一个主色加一个鲜艳红，不出章节页，不加图标。
- **每页信息量足**：一页讲透一个分析，证据 + 解读 + 结论；讲稿一节一页，约 1.5 分钟一页；不留半页空白。
- **每页底部一条结论**，否定的结论用红条。
- **证据上标出重点**：表格格子、图上的框和箭头、图表的关键数据点。
- **只放证据图**，不放照片和装饰；样本量、检验方法写在图下。
- **不重复**：没有概要页、中途小结，同一个结论只讲一次。

**讲课课件（上课、复习讲义、讲座）**：

- **苹果式极简风格**：白底，章节小标签 + 大号粗体标题，大圆角卡片，结论页是卡片网格。有框架、有装饰，没有模板感。
- **颜色按章递进**：四个相邻的冷色相（蓝、青绿、靛蓝、紫）每章一个，标题底带 → 卡片逐层变浅；不放纯装饰，不用几何图形。
- **和内容对应的真实照片**：封面、章节页、结尾页整页照片，有实物可看的内容页加侧栏照片；照片先给你挑。页面上不印出处，署名写进讲稿备注。
- **单位 logo**：封面和结尾页右下角，内容页右上角。
- **解释性副标题用圆润斜体**（Calibri 斜体，中文等线）。
- **重点醒目**：每页最要紧的一处用鲜艳红加粗，关键词加粗，术语斜体。
- **讲课内容**讲清为什么、配带数字的例题、指出易错点，每章有图。

**两种都要**：标题是一句结论，正文不用 AI 腔；流程画成流程图，迭代算法画出回路；英文稿为主，也做中文；不编数据、不编引用。

某个项目有硬性要求时按项目来：学校标准色用 `custom_colors={"primary": "8B0012"}`，必须用 Beamer 式正式风格时用论文风主题（`navy`、`forest`、`mono`），讲课课件不要照片就跳过找图那一步。完整的页型和参数见 [`references/page-types.md`](references/page-types.md)。

## 目录

```
SKILL.md                  Claude 读的流程和规则
scripts/
  scholar_slides/         排版引擎（deck.py）、自由排版（panels.py）、LaTeX 转公式（latex2omml.py）、
                          字宽估算（metrics.py）、主题（themes.py）、画图工具（draw.py）
  check.py                版面检查
  render.py               渲染成图片（PowerPoint / LibreOffice）
  fetch_commons.py        从 Wikimedia Commons 下候选照片和许可信息
  contact_sheet.py        候选照片拼成缩略图
  template_frame.py       从课题组或学校的模板 .pptx 里取标题栏背景和封面
references/               页型、公式、写作、排版、看图清单、找图流程、设计标准的来由
assets/icons/             26 个单色图标（Material Design Icons）
examples/                 四个示例
tests/                    测试（unittest，不需要另装东西）
.github/workflows/        CI：在 macOS、Windows、Linux 上跑测试
docs/images/              本文件里的截图
```

## 许可和致谢

- 代码和文档：MIT，见 [`LICENSE`](LICENSE)。
- 图标来自 [Material Design Icons](https://pictogrammers.com/)（Pictogrammers），截图里的照片来自 Wikimedia Commons，许可和作者见 [`THIRD_PARTY_NOTICES.md`](THIRD_PARTY_NOTICES.md)。示例照片不在仓库里，运行 `fetch_assets.py` 时下载。
- 设计上参考了这些开源 skill 的做法（没有复制代码）：[anthropics/skills](https://github.com/anthropics/skills) 的 pptx skill（渲染成图逐页看、检查清单）、[luobo-ppt](https://github.com/zhouwei713/luobo-ppt)（同时写入西文和中文字体、按中文字宽算容量）、[Mck-ppt-design-skill](https://github.com/likaku/Mck-ppt-design-skill)（检查是否通过由程序判定）、[academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill)（学术页型、只读标题测试）、[frontend-slides](https://github.com/zarazhangrui/frontend-slides)（先问讲给人听还是发给人看）、[huashu-design](https://github.com/alchaincyf/huashu-design)（中文排版、先出几个方向再定）。
