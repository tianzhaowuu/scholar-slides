# 页型一览

所有页型都是 `Deck` 的方法，返回 python-pptx 的 slide 对象。除 `cover`、`section`、`statement`
以外，每页都有结论式标题、页脚（短标题 | 当前章节）和页码。每个方法都接受 `notes=`（讲稿）。

内容页（`bullets`、`figure`、`formula`、`derivation`、`example`、`compare`、`process`、`table`、`chart`、`page`）都接受
`takeaway=`：页面底部一条结论条，主色底白字，一句话说清这一页证明了什么；否定、警示的结论写成
`{"text": "…", "tone": "warn"}`，用红条。学术汇报每个内容页都要有（`check.py` 会查）。

正文字符串里可以写：`**加粗**`、`*斜体*`（只对英文生效）、`***粗斜体***`、`==本章色相==`、`!!鲜艳红重点!!`、`$行内公式$`；样式里可以夹公式。记号要紧贴文字才算数（开头的记号后面、结尾的记号前面不能是空格），所以 `* p < 0.05, ** p < 0.01` 和 `from $12 to $8` 这样的普通文字会原样显示；真要写一个字面的 `*`、`$`、`!`、`=` 时用反斜杠转义（Python 里写 `"\\*"`）。各页型的 `lead=`（标题下的引导句）和封面、章节页、结尾页的 `subtitle` 自动用副标题样式（Calibri 斜体，中文等线）。

| 页型 | 用途 | 关键参数 |
|---|---|---|
| `cover(title, subtitle, author, affiliation, event, date, logo=None, photo=None)` | 封面 | 标题写成论断或问题；`logo` 给图片路径时放在右下角；`photo`（苹果风）整页照片，见下 |
| `agenda(items, current=None)` | 目录 | `items` 的元素是 `"章名"` 或 `("章名", "一句说明")`，说明用副标题样式；记住章节列表，供 `section` 使用 |
| `section(title, subtitle=None, slide=None, photo=None)` | 章节过渡 | 苹果风是黑底大字，可加 `photo`；论文风标题在目录里时重现目录并高亮当前章节（Beamer 惯例）；`slide=False` 只更新页脚。学术外框默认不出过渡页，只更新页脚 |
| `bullets(title, points, lead=None, note=None, columns=1, icons=None, labels=None)` | 要点 | `points` 元素可以是 `"文字"` 或 `("文字", ["子要点", …])`；3–5 条。`icons` 给图标名列表时图标代替项目符号，`labels` 在每条上方加一行彩色小标签（学习目标页：图标 + 「Part n · 章名」） |
| `figure(title, image, points=None, caption, source, layout="left", marks=None)` | 图在左、解读在右；`layout="full"` 整页大图 | 图按比例缩放，不裁切；自动编号 Figure n；`marks` 在图上标重点（见下文「图上标重点」） |
| `formula(title, formulas, lead=None, where=None, note=None, numbered=True)` | 公式居中、编号靠右（像论文），下面是符号说明 | `formulas` 元素是 LaTeX 字符串或 `{"tex":…, "label":"(3)", "size":24}`；自动编号；用 `\hl{…}` 标出正在讲的项 |
| `derivation(title, steps, lead=None, note=None, box_last=True)` | 分步推导，按等号对齐，结果用细框框住 | `steps=[("LaTeX", "这一步做了什么"), …]`；续行以 `=` 开头；一页不超过 5 步 |
| `example(title, problem, steps, answer=None)` | 例题：「Example.」引出题目，分步解（按等号对齐），「Answer.」给答案 | `problem` 和 `answer` 是带 `$…$` 的文字 |
| `compare(title, columns, conclusion=None)` | 2–3 列对比，栏目名下面一条细线 | `columns=[{"heading":…, "points":[…]}, …]`；`conclusion` 是一句普通的话 |
| `process(title, stages, lead=None, conclusion=None, source=None, layout="h", loop=None, loop_label=None)` | 流程图：步骤、算法循环、工作流程 | `stages=[{"title":…, "points":[…]}, …]`，3–5 个阶段；要点可写成 `{"label": "Stop", "text": "…", "tone": "pos"}`（pos 绿 / warn 橙 / neg 红，省略时用本章色相）；`loop=(2, 4)` 画一条从第 4 步回到第 2 步的回路（迭代算法一定要画）；整页只用本章一种颜色；`layout="v"` 竖排 |
| `table(title, header, rows, highlight=None, marks=None, align=None, note, source, col_widths, size, lead, image, caption)` | 论文风三线表，苹果风发丝线表，学术外框是浅主色表头 + 每行细线；`image` 把一张横长的图放在表格下方 | `highlight=[1]` 把第 2 行数据加粗并用主色；`marks={(行, 列): "key" / "fill" / "good" / "bold"}` 标出结论依据的格子（key 鲜艳红、fill 浅红底：否定和警示；good 浅主色底：通过、正面；bold 加粗；行号不含表头）；`align="llcc"` 每列对齐，默认长文字左对齐、短数字居中；`size` 不给时自动选，行少就放大到正文字号；放大后还不到正文区六成时 `check.py` 会提醒，这时补一栏证据，或改用 `page()` 把表和图并排；单元格里可以写 `$…$` |
| `chart(title, categories, series, kind="line", y_title=None, x_title=None, points=None, highlight=None, number_format="General", y_range=None, caption=None, labels=False, log_y=False, source=None)` | 原生图表，右侧放解读要点 `points` | `kind`：`line` / `bar` / `barh` / `scatter`（散点图的 `series` 写成 `{名称: [(x, y), …]}`，不能用 `labels=True`）；`highlight=[(系列, 点)]` 把关键数据点涂成鲜艳红并写出数值；`number_format=".2f"`；`y_range=(下限, 上限)`；`caption` 是图下的灰色说明（每条线、每个点是什么，样本量，检验方法），研究汇报每张图都要有；柱状图有负值时类别名自动放到最下面；多条线时线尾直接标名字（终点太近、或高亮的正好是线尾那个点时退回图例）。标题以外的参数都用关键字写，不要按位置传 |
| `page(title, takeaway=None)` | 自由排版：一页里并排放表、条形、森林图、图表、图片和文字 | 见下文「自由排版」 |
| `statement(text, support=None)` | 整页一句核心结论 | 一套最多两三页，用在转折处 |
| `summary(points, title=None, contact=None, icons=None)` | 结论页（带编号） | 2–4 条；苹果风 `icons` 在每张卡片右上角放一个图标；这页之后只放参考文献和附录 |
| `closing(title, subtitle=None, lines=None, photo=None)` | 结尾页（苹果风黑底，可整页照片） | 只用于复习讲义、课件：写讲到哪里、没讲什么、下一步；会议报告不用 |
| `references(items, title=None)` | 参考文献，悬挂缩进 | 按领域格式写好（IEEE、APA、GB/T 7714），书名和期刊名可以用 `*斜体*` |
| `image_credits(title=None)` | 图片来源页：列出全套照片的署名 | `Deck(photo_credits="slide")` 时 `save()` 自动加在最后；默认署名只写进讲稿备注 |

## 页脚提示 `note=`

`bullets`、`figure`、`formula`、`derivation`、`table` 都可以在页面底部加一条提示，样式像论文脚注：一小段细线，下面一行字，标签用强调色。

```python
note="Units must be per-unit here."                                   # 标签默认是 Note / 注意
note={"label": "Common mistake", "text": "…"}                         # 自定义标签
```

一页最多一条。讲课课件里的「易错点」用它表示。

苹果风的提示条左边自动带一个本章颜色的图标：标签里有 mistake / wrong / pitfall / 错 / 注意时是警示三角，其他是灯泡。要换图标写 `{"label": …, "text": …, "icon": "target"}`；整套都不要图标用 `Deck(..., icons=False)`。

## 照片 `photo=` 和侧栏 `aside()`（苹果风）

```python
photo = {"path": "assets/photos/cover.jpg",
         "credit": "Photo: PumpkinSky, CC BY-SA 3.0, via Wikimedia Commons",   # 默认写进讲稿备注
         "focus": (0.5, 0.45),        # 裁切时保住的位置（0–1），主体偏哪边就往哪边给
         "layout": "full",            # 只对 section 有用："right" = 黑底右侧放竖图（人物肖像）
         "shade": 1.0}                # 压暗程度；照片很亮或很乱时给 1.15 左右
d.cover(..., photo=photo); d.section(..., photo=photo); d.closing(..., photo=photo)

d.aside(["assets/photos/motor.jpg", {"path": "assets/photos/nameplate.jpg", "keep": True}],  # keep：不许裁
        caption="Induction motors are the most common lagging load.",
        credit="Photos: Zureks (CC BY-SA 3.0).")
d.example(...)                         # aside 作用于紧接着的下一张内容页
```

- 整页照片：铺满后裁掉多余部分（不变形），左侧渐变压暗放白字，底部压暗放署名。字放在左边，所以选照片时让主体偏右、左边比较空。
- 侧栏：右侧 3.3 英寸宽，照片上下排列、圆角，栏底是图说和署名；这一页的正文宽度自动减掉这一栏。适合 `example`、`table`、`bullets`；`figure` 已经有图，不要再加侧栏。一栏放不下时先把没标 `keep` 的照片裁矮；铭牌、带字的图标 `"keep": True`。图说要写清这张图和这页内容的关系，不要只写「某地某设备」。
- 署名写「作者, 许可」。**默认不印在页面上**，写进那一页的讲稿备注；`Deck(photo_credits="slide")` 在最后加一页图片来源（分享或公开放映时用，CC BY / BY-SA 要求署名），`"page"` 印在照片右下角。找图流程见 `photos.md` 和 SKILL.md §4。

## 图标

`d.icon(slide, "lightbulb-outline", x, y, size)` 放一个单色图标，颜色默认是本章色相。自带的图标在 skill 的 `assets/icons/`：
alert-outline、book-open-variant、calculator-variant-outline、chart-line、check-circle-outline、current-ac、factory、
flag-checkered、function-variant、gauge、help-circle-outline、home-lightning-bolt-outline、lightbulb-outline、
lightning-bolt-outline、matrix、meter-electric-outline、power-plug-outline、refresh、resistor、sigma、sine-wave、
target、transmission-tower、transmission-tower-export、tune-variant、turbine。也可以直接给一个透明底的黑色 PNG 路径。

## 主题和字体

```python
Deck(title, short=None, lang="en", theme="apple", mode="talk", font="classic", custom_colors=None, style=None,
     card_tone=None, icons=None, photo_credits="notes", logo=None)
```

- `logo`：作者单位的 logo，给路径或 `{"path": 彩色版, "white": 白色版, "pages": "all" / "cover"}`。封面、结尾页放在右下角（深色或照片页用白色版，没给就按形状自动生成）；`"all"`（默认）时内容页右上角再放一个小的（论文风放在页脚、页码左边），章节过渡页不放。找 logo 的方法见 `photos.md` 第 6 节。

- `theme`：学术外框 `academic`（研究汇报：组会、答辩、会议报告）；苹果风 `apple`（浅色）、`apple-dark`（深色）；论文风 `navy`（学院蓝）、`forest`（墨绿）、`mono`（黑白）。中文名也可以用（学术、组会、苹果、苹果深色、学院蓝…）。
- `mode`：`talk` 讲给人听（字大、每页约 45 词）、`read` 发给人看（约 100 词）、`dense` 研究汇报（正文 14–16 磅、每页约 260 词以内，一页讲透一个分析）。
- `frame`：套课题组或学校模板。`scripts/template_frame.py 模板.pptx --list` 看模板各页的背景和标题位置，`--slide-bg N` 取内容页背景图（标题栏、校徽都在图里），`--layout 封面 -o cover_bg.png` 把封面版式渲染成图，然后：

  ```python
  Deck(..., theme="academic", mode="dense",
       frame={"background": "assets/template/content_bg.png", "title_box": (1.14, 0.03, 10.6, 0.68),
              "title_color": "FFFFFF", "title_size": 22, "content_top": 0.98,
              "cover_background": "assets/template/cover_bg.png",
              "cover": {"title_box": (1.17, 1.95, 10.99, 1.7), "align": "c", "title_color": "C81018",
                        "subtitle_box": (1.17, 3.95, 10.99, 0.6), "info_box": (2.67, 4.75, 8.0, 1.0)}})
  ```

  模板的主色写进 `custom_colors`（例如红色标题栏的模板 `{"vivid": "C81018"}`，结论条用 `accent`）。没有模板时 `theme="academic"` 自己画一条主色标题栏。外框模式全篇一个主色，不按章换色，不出章节过渡页，不加图标。
- `card_tone`：苹果风卡片底色，`"hue"`（默认，本章色相的极浅色）或 `"neutral"`（中性浅灰）。
- `style`：一般不用给，跟着主题走。苹果风和论文风在这些页型上长得不一样：标题（苹果风多一行章节小标签）、章节页（苹果风黑底大字）、公式页、例题页、对比页、图文页（苹果风用浅灰卡片）、表格（苹果风用发丝线）、结论页（苹果风是 2×2 卡片）。
- `custom_colors`：覆盖任意颜色，例如学校标准色 `{"primary": "8B0012", "tint": "F6ECEE"}`。可改的键见 `scripts/scholar_slides/themes.py`：primary、accent、text、muted、tint、accent_tint、line、chart。
- `font`：`classic`（Cambria 标题 + Arial 正文 + 微软雅黑，默认）、`sans`（全 Arial）、`calibri`、`serif`（正文 Times New Roman + 宋体）。
- 字号由 `mode` 决定（`themes.py` 里的 `SIZES`）。固定页型（`bullets`、`formula`、`compare`…）不要逐页改字号；能调的只有两处：`table()` 的 `size`，和自由排版页里 `grid` / `bars` / `forest` / `para` 的 `size`（12–16 磅之间，按这一页空不空、挤不挤来定）。
- 没装 Microsoft Office 的机器（多数 Linux）量字宽时用同宽的开源字体顶替：Liberation Sans / Serif（对应 Arial、Times New Roman）、Carlito（Calibri）、Caladea（Cambria）。这些也没有时按近似值估算（偏保守），保存时会说明，这时「放不下」的判断要以渲染图为准。

## 自由排版 `page()`：一页讲透一个分析

研究汇报常要「左边证据表、右边图、底部一句结论」，固定页型放不下这种组合时用 `page()`：

```python
s = d.page("Flipped groups scored 4.3 points higher, in five of six sections",
           takeaway="Pooled gain 4.3 points (95% CI 2.7 to 5.9): only section D is below zero", notes="讲稿……")
(lx, lw), (rx, rw) = d.split(0.62)                         # 左 62%、右 38%；split(1, 1, 1) 三等分
y = d.heading(s, lx, d.cy, lw, "Final exam: flipped minus lecture (points)")   # 栏目小标题，返回下面内容开始的 y
y = d.forest(s, lx, y, lw, rows, xlim=(-8, 14), ticks=[-5, 0, 5, 10], ref=0, cols=["n", "Difference (95% CI)"])
d.para(s, lx, y + 0.1, lw, "Fixed-effect pooling; section D changed instructor mid-term.", muted=True)
y = d.heading(s, rx, d.cy, rw, "Passed the final (score ≥ 60)")
y = d.bars(s, rx, y, rw, [("Lecture", 79.3, "muted"), ("Flipped", 89.8)], vmax=100, fmt="{:.1f}%")
d.grid(s, rx, y + 0.2, rw, ["Analysis", "Difference"], checks, marks={(1, 1): "good"})
```

（这一页在 `examples/research-talk/build.py` 里，数字是脚本里模拟出来的。）

每个放置函数都返回放完后的**下边 y**，接着往下放时自己加 0.08–0.15 英寸间距。正文区是 x ∈ [0.65, 0.65 + `d.cw`]、
y ∈ [`d.cy`, `d.cb`]，有结论条时 `d.cb` 已经让到结论条上方。引擎记下这一页放到的最低处：超出正文区时保存时报「放不下」；
只用了不到 60% 的高度时 `check.py` 提醒「下面空了一大块」（学术汇报和 dense 模式）。

| 函数 | 放什么 | 要点 |
|---|---|---|
| `split(*parts, gap=0.4)` | 分栏，返回 `[(x, w), …]` | `split(0.6)` 左 60% 右 40% |
| `heading(s, x, y, w, text)` | 栏目小标题（主色粗体） | 写成这一栏的问题或结论，不写「结果」「表 1」 |
| `para(s, x, y, w, text, muted=False, bullet=False, size=None, after=4)` | 一段或几段文字 | `text` 是字符串或列表；`muted=True` 小一号灰字，写口径、样本量、检验方法；`after` 是段间距（磅） |
| `grid(s, x, y, w, header, rows, col_widths, size, highlight, marks, align)` | 表格 | 样式和 `table()` 一样；行多列多时给 `size=12` 或 13 |
| `bars(s, x, y, w, items, vmax, ref, ref_label, fmt, size, label_w, row_h)` | 横向条形，比较几个非负的数 | `items=[(名称, 数值, 色调)]`，色调 `accent`（默认）/ `muted` 灰 / `key` 鲜艳红 / `pos` 绿 / `warn` 橙 / `neg` 红（和流程图的判断标签同一套）/ 六位色号；`ref` 画参考竖线（随机期望、阈值） |
| `forest(s, x, y, w, rows, xlim, ticks, ref=1, log=False, cols, label, ref_label, left_note, right_note, size, label_w, col_w, row_h)` | 森林图：效应量和 95% CI | `rows=[{"label", "est", "lo", "hi", "vals": [右侧数值列…], "tone", "bold", "shape": "diamond"}]`；HR、OR 用 `log=True`；`ref` 是无效线。只有 `label` 的行（不给 `est`）是分组小标题。`est` 和 `ref` 必须在 `xlim` 里面；置信区间超出 `xlim` 的那一头画到边上并加箭头。`tone`：`text`（默认）/ `accent` / `muted` / `key` |
| `plot(s, x, y, w, h, categories, series, kind="line", …, caption=None)` | 原生图表 | 画图的参数和 `chart()` 一样（`kind`、`highlight`、`y_range`、`number_format`…），没有右侧要点 `points`，解读用 `para()` 写在旁边；`caption` 是图下的灰色说明，高度算在 `h` 里面 |
| `picture(s, path, x, y, w, h, marks=None, caption=None, alt=None)` | 图片（按比例、居中） | `marks` 标重点，`caption` 写清每个点、每条线是什么；`alt` 是替代文字（读屏软件念的那句），不给时用 `caption` |

默认字号（dense）：表格、条形、森林图、正文 14 磅，栏目小标题 15 磅，灰色说明 12 磅。版面空时往上加，挤时往下减，正文不低于 12 磅。`label_w`（行名一栏的宽度）、`col_w`（森林图右侧各数值列的宽度）、`row_h`（行高）不给时按内容自动定，行名折行或太挤时再手动给。

写错参数会直接报错并说明能用什么：`marks` 的行列号超出表格、`bars()` 里有负数、对数轴的森林图里有 0 或负数、模板背景图不是 16:9。
完整例子见 `examples/research-talk/build.py`。

还有更特别的图（分层框图、带编号的流程）时，在 `page()` 上用 `d.text(slide, x, y, w, h, [d.P(...)])`、`d.rule(...)`、
`d.card(...)` 自己画，画完用 `d.used(下边 y)` 告诉引擎放到了哪里。新的放置函数用顺手了，就加进 `panels.py`，并补到这张表里。

## 图上标重点 `marks=`

`figure()`、`picture()` 的 `marks`，或单独调用 `d.mark(slide, (x, y, w, h), marks)`：坐标是图片内的比例（0–1，左上角是 (0, 0)），标注是原生形状，在 PowerPoint 里能拖动。

```python
marks=[{"box": (0.62, 0.10, 0.95, 0.40), "label": "treated group", "at": "top"},    # 方框，文字写在框上方
       {"oval": (x0, y0, x1, y1), "label": "…"},                                     # 椭圆
       {"arrow": ((0.33, 0.30), (0.245, 0.30)), "label": "observed", "at": "right"},  # 箭头，文字写在箭尾
       {"text": (0.37, 0.50), "label": "null median", "color": "3E7C7B"}]             # 只写字
```

颜色默认鲜艳红。每张图标一两处：要听众看的那个点、那条线、那个区域。
