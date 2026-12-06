# 写法：避开 AI 腔

AI 味有两个来源：版式像模板，文字像套话。版式的问题已经改在引擎里了（见 `design-notes.md`），这里讲文字。`check.py` 能查出其中一部分，查出来的会标成提醒。

## 标题

- 用一个具体的主张，写清楚是什么、有多少：
  - 好：「On the 6-bus case, Newton–Raphson converges in four steps」
  - 差：「Newton–Raphson demonstrates superior convergence performance」
- **不要用分号或破折号把两个分句对仗起来**，比如「A is fast; B is cheap」「X—not Y」。这是 AI 最常见的标题句式。只留一个主张，另一半放到正文。
- 不要每个标题都是同一个句式，比如通篇「X shows Y」「X enables Y」。
- 不要写问句式的引子标题，比如「Why does this matter?」「What's next?」。
- 结论页、参考文献页、目录页就用普通名词（Conclusions、References），不必硬写成句子。
- 用户自己给的标题不合这些规则时，保留原意改写（一个主张留在标题，另一半放进副标题或正文），交付时告诉用户改了哪里；用户坚持原标题就用原标题。
- **标题里尽量不放公式。** 粗体标题里嵌常规字重的公式，轻重不一，下标还特别大。用文字说，符号放到正文：写「The admittance matrix follows by inspection」，不写「$\mathbf{Y}_{\mathrm{bus}}$ can be written down by inspection」。
- 标题里出现数值时，用普通文字和 Unicode 符号写（−13.52°），不要用 LaTeX。

## 要点

- 写人在黑板上会写的话，不要每条都套「**粗体标签**：说明」。一页里这种格式超过两条，`check.py` 会提醒。
- 不要凑「三条」。有两条就写两条，有五条就写五条。
- 各条长短不必一样。写得刻意整齐，反而像机器生成的。
- 用具体的数和名字：写「3–5 iterations」，不写「a few iterations」；写「Stott & Alsac (1974)」，不写「prior work」。
- 不要用「→」「✓」「💡」之类的符号带出结论。结论就写成一句话。

## 套话清单

英文：delve, leverage, crucial, pivotal, seamless, unlock, harness, game-changer, cutting-edge, transformative, holistic, synergy, empower, elevate, landscape, tapestry, realm, paradigm shift, it's worth noting, key takeaways, in summary, let's dive into, a testament to, plays a crucial role, not only … but also

中文：赋能、助力、抓手、闭环、全方位、多维度、深度融合、打造、值得注意的是、综上所述、不难发现、显著提升、底层逻辑、一站式、全面提升、重要意义、硬核、干货、揭秘

学术里偶尔确实要用其中个别词，比如 robust 和 landscape 都有专业含义，所以 `check.py` 只提醒、不判失败。

## 讲稿

讲稿写成口语：「So far we have… Now the question is…」。不要写成书面摘要。

## 重点怎么标

| 写法 | 效果 | 用在哪里 |
|---|---|---|
| `!!…!!` | 鲜艳红、加粗（公式里是 `\key{…}`） | 每页最要紧的一处：易错点的要害、关键结果、答案的核心数值。一页最多一两处 |
| `**…**` | 加粗 | 关键词、要记住的结论句 |
| `*…*` | 斜体（只对西文） | 术语第一次出现、方法名、强调语气 |
| `***…***` | 粗斜体 | 很少用，必须同时强调又区分时 |
| `==…==` | 本章色相、加粗 | 和本页图表、公式里 `\hl{}` 对应的那一项 |

例：`"the phasor magnitude is the !!rms value, not the peak!!: …"`，`"!!$Q_C=42.13$ kvar!!. The apparent power … drops to **105.3 kVA**."`

副标题和引导句不用手动设斜体：引擎的 `Sub()` 样式（Calibri 斜体，中文等线）自动套在封面、章节页、结尾页的副标题，目录说明和 `lead=` 上。
