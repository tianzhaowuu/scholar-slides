# 公式

公式用 LaTeX 写，`scripts/scholar_slides/latex2omml.py` 把它转成 Office 原生公式（OMML）。在 PowerPoint 和 WPS 里都是可以双击编辑的公式对象，不是图片。不需要装 LaTeX。

在 Python 里用 raw 字符串写：`r"\frac{a}{b}"`。写在普通字符串里（比如 `points` 中的 `$…$`）时，反斜杠要写两个：`"$\\dot{I}$"`。

## 支持的写法

| 类别 | 写法 |
|---|---|
| 上下标 | `x_i` `x^2` `x_{k+1}^{(n)}` `f'(x)` |
| 分式与组合数 | `\frac{a}{b}` `\dfrac` `\tfrac` `\binom{n}{k}` |
| 根式 | `\sqrt{x}` `\sqrt[3]{x}` |
| 大型运算符 | `\sum_{i=1}^{n}` `\prod` `\int_a^b` `\iint` `\oint`：`\sum` 的上下限在正上下方，积分的在右侧 |
| 极限和最值 | `\lim_{x\to 0}` `\max_{x}` `\min` `\sup` `\arg\max` |
| 函数（正体） | `\sin \cos \tan \ln \log \exp \det` 等；其他函数用 `\operatorname{rank}` |
| 括号 | `\left( … \right)` `\left[ … \right]` `\left\{ … \right.` `\left| … \right|` `\left\vert … \right\vert` `\left\langle … \right\rangle`；成对的 `( )` 会自动随内容伸缩 |
| 矩阵 | `matrix` `pmatrix` `bmatrix` `Bmatrix` `vmatrix`、`array`（列格式 `{cc}` 会读掉，一律居中），行用 `\\` 分隔，列用 `&` 分隔 |
| 分段与多行 | `cases`、`aligned`（`&` 对齐点会忽略，各行左对齐） |
| 重音与上划线 | `\hat \bar \vec \dot \ddot \tilde \overline \underline` |
| 字体 | `\mathrm{d}x` `\mathbf{Y}` `\boldsymbol{\theta}` `\text{rated}` `\text{中文}`；`\mathbb{R}`（ℝ）`\mathcal{L}`（ℒ）`\mathfrak{g}`（𝔤） |
| 着色 | `\hl{…}`：标成主题强调色；`\textcolor{1F5FA8}{…}` 或 `\textcolor{blue}{…}`：指定颜色 |
| 堆叠 | `\overset{\text{def}}{=}` `\underset{}{}` `\stackrel{}{}` |
| 符号 | 希腊字母，`\cdot \times \pm \le \ge \ne \approx \equiv \propto \to \Rightarrow \infty \partial \nabla \angle \degree`，`\ldots \cdots` |
| 空格 | `\,` `\;` `\quad` `\qquad` |

函数名可以带上下标：`\cos^{-1}x`、`\log_{10}x`。单独出现、后面没有作用对象的 `\max`、`\min`（如 `V_{\max}`）当作正体文字处理。

不支持：`\underbrace`、`\xrightarrow`、自定义宏。遇到不支持的命令或定界符会报 `TexError`，并写明是哪一个，不会悄悄印成别的东西。

- `%` 就是百分号：`$95%$` 和 `$95\%$` 都显示 95%（这里的公式是一行字符串，没有 LaTeX 注释）。
- 公式不会自动折行。比文本框宽时保存时会报「公式太宽」：拆成两行（`aligned`）、缩短，或换成更宽的版式。
- `\hl{…}`、`\key{…}`、`\textcolor` 连括号、分数线、根号、求和号和函数名一起着色，相邻没着色的公式不受影响（每个结构都写了自己的 `m:ctrlPr`；2026-12 在 PowerPoint 里逐类看过，WPS 里还没复查）。
- 上下标里的普通文字（`P_{\text{max}}`、`U_{额定}`）和负数（`x^{-1}`、`10^{-6}`）会自动写成小一级的字号。PowerPoint 只自动缩小公式字符，不缩小普通文字，所以引擎自己按 73%、60% 写。

## 排版约定

- **变量用斜体，单位和常数名用正体**：写 `50\,\mathrm{Hz}`、`\mathrm{d}t`、`e^{j\omega t}`。引擎默认字母是斜体、数字是正体。
- 向量和矩阵用粗体：`\mathbf{Y}`（正体粗）或 `\boldsymbol{x}`（斜体粗），整套统一用一种。
- 电工习惯：相量写 `\dot{U}`，共轭写 `^{*}`，虚数单位写 `j`。
- 数值和单位之间留一个窄空格：`10\,\mathrm{kV}`。
- 讲到公式里的某一项时，用 `\hl{…}` 把它标成强调色，在讲稿里说明为什么看这一项。一个公式只标一处。
- 一页的独立公式不超过 3 个。更多时拆页，或改用 `derivation`。
- 公式编号自动递增 (1)、(2)…，整套连续编号。不需要编号时用 `numbered=False`，或给 `"label": ""`。

## 高度估算的准确度

引擎按公式结构估算高度，用来判断放不放得下。2026-11 用 PowerPoint 实测了 18 个常见公式：估计值在实测的 0.9–1.3 倍之间，大多略微偏大（偏保守）。`cases`、嵌套分式、带上下限的积分最容易估偏。所以检查通过后仍要看渲染图。如果某类公式经常估偏，调 `latex2omml.py` 里 `node_size` 的常数，再用实测重新校准。

## WPS（2026-11-28 在 Mac 版 WPS 上实测）

- **公式的 XML 结构必须和 PowerPoint 自己保存的一样**：整个文本框（或表格）包在 `mc:AlternateContent` 里，Choice 放带 `a14:m` 公式的形状，Fallback 放同一个形状的备用版本。引擎的 `wrap_math_shape()` 自动做这件事。早期版本把 AlternateContent 放在段落里面，PowerPoint 能显示，**WPS 里公式全部是空白**。
- 改成上面的结构后，WPS 能显示全部公式，内容完整。
- Mac 版 WPS 读不到 Cambria Math，用 KingsoftMath 等字体替代，所以：
  - **矩阵、大括号的括号不会随内容拉长**，比内容矮。
  - 字距和上下标位置有轻微偏移。

  Windows 版 WPS 自带 Cambria Math，一般不会这样，但还没实测。
- 判断 WPS 效果时**一定要看图**。按画面差异百分比打分的对比工具靠不住：公式占的面积小，公式全没了也只有 2% 左右的差异，会被判成「基本一致」。
