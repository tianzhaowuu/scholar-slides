# 找照片、挑照片、署名

苹果风的封面、章节页、结尾页用整页照片，内容页按需加侧栏照片（`aside()`）。照片要**对应这一页讲的东西**，不放氛围图。

## 1. 列需求（先和用户确认）

每个位置写一行：放在哪一页、要什么画面、为什么对得上。例如一讲电力系统潮流计算的课件：

| 位置 | 画面 | 对应的内容 |
|---|---|---|
| 封面 | 输电线路、铁塔（冷色调） | 整讲的主题 |
| Part 1 无功功率 | 电容器组 | 本章例题是电容补偿 |
| Part 2 标幺制 | 变电站主变压器 | 标幺制要靠变压器折算 |
| Part 3 潮流方程 | 变电站或换流站航拍 | 看得出「网络」 |
| Part 4 牛顿法 | 牛顿像（公有领域） | 方法名就是人名 |
| 例题 | 感应电机和铭牌 | 例题里的感性负载 |
| 母线类型 | 发电机厂房（PV）、开关场（PQ） | 一类一张 |
| 引入页 | 2003 年北美大停电前后的夜间卫星图 | 潮流要保证电网能带得动负荷 |

整页照片的文字放在左边，所以选**主体偏右、左边较空**的横图。人物摆拍、商标、和内容无关的图都不要。

## 2. 下载候选（要用户同意）

告诉用户大概下多少张、多少 MB、从哪里下，得到同意再下载。用 `scripts/fetch_commons.py`：

```bash
python3 -I scripts/fetch_commons.py <项目>/assets/raw/commons plan.json
```

- 只保留公有领域、CC0、CC BY、CC BY-SA，许可信息跟着每张图存成 JSON。
- 英文搜索词比中文好用；同一需求给两三个说法（"capacitor bank substation"、"shunt capacitor bank"）。
- Commons 上找不到的（调度室、变压器铭牌这类），宁可换一个画面或不放，也不要用来源不明的图。Unsplash、Pexels 要 API key，没有就别绕。

## 3. 让用户挑

```bash
python3 -I scripts/contact_sheet.py <项目>/assets/raw/commons <项目>/assets/候选照片.png
# -I 不读用户目录里的包：Pillow 是 pip install --user 装的话会报找不到，改用 python3 -P（Python 3.11 以上）
```

拼一张缩略图总览发给用户，每个位置标出推荐的一张和理由。**用户选定之前不放进课件。**

## 4. 处理和署名

- 整页照片：用 Commons API 的 `iiurlwidth=1920` 再下一张大图（1600 像素的预览放满屏会糊）。侧栏照片用 1600 像素的预览就够。
- 统一缩到最长边 1920 像素、JPEG 质量 85 左右，放进 `<项目>/assets/photos/`。
- 写 `<项目>/assets/credits.md`（文件、用在哪页、作者、许可、原图页面）和 `credits.json`，`build.py` 从 JSON 读署名：
  - 整页照片：`photo={"path": …, "credit": "Photo: 作者, 许可, via Wikimedia Commons"}`。
  - 侧栏照片：`d.aside([...], caption="这张图和这页的关系", credit="Photos: 作者 (许可); 作者 (许可).")`。图说只写和内容的关系，不写出处。
- **页面上默认不标出处**。署名写进那一页的讲稿备注（`photo_credits="notes"`），完整来源在 `credits.md`。
- 课件要发给别人或公开放映时，用 `Deck(photo_credits="slide")`，最后自动加一页「Image credits / 图片来源」。CC BY / BY-SA 的图分享出去时必须署名（讲稿备注里有也算，但单独一页最稳妥），交付时提醒用户。
- CC BY-SA 的图自己裁切、压暗都可以，署名要在。

## 5. 放进课件以后

渲染后逐张看：字是否压在照片亮处（加大 `shade` 或换 `focus`）、主体有没有被裁掉、照片和这页内容是否对得上。用 python-pptx 读一下讲稿备注，确认每张照片的署名都在。

## 6. 单位 logo

知道作者单位（封面上的 affiliation）就找它的 logo：

1. Commons 搜「Logo <单位名>」：大学 logo 多数在 Commons 上，标注一般是 Public domain（文字标志）+ trademarked。PNG 直接下原图；只有 SVG 时下 Commons 渲染好的 PNG 缩略图（`iiurlwidth=1200`，透明底）。
2. Commons 上没有，再去单位官网的品牌或新闻资料页（brand guidelines / press kit），优先下透明底 PNG 或 SVG。
3. 确认是现行版本：单位改过名或换过标志的，用新的；拿不准时给用户看一眼。
4. 处理：裁掉四周透明留白（Pillow `getbbox()`）；生成白色单色版放在照片和深色页上（官方有白色版就用官方的）。不改颜色和比例，不加阴影、描边。
5. `Deck(logo={"path": "assets/logos/x.png", "white": "assets/logos/x_white.png"})`：封面和结尾页右下角，内容页右上角（论文风在页脚）。
6. 在 `assets/credits.md` 记一行来源。logo 是商标，只用作者自己的单位或报告主办方的。
