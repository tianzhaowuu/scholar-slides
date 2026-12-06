"""把 fetch_commons.py 下载的候选照片拼成一张缩略图总览，给用户挑。

    python3 -I contact_sheet.py <candidates_dir> <out.png> [需求名 ...]

每个需求一行：左边是需求名，右边是候选图，图下标编号、许可和作者。不给需求名时全部列出。
"""
import json
import os
import sys

try:
    from PIL import Image, ImageDraw, ImageFont
except ModuleNotFoundError:
    sys.exit("找不到 Pillow。python3 -I 不读用户目录里的包：Pillow 是用 pip install --user 装的话，"
             "改用 python3 -P contact_sheet.py …（Python 3.11 以上），或把 Pillow 装进当前环境。")


def font(size, bold=False):
    """能显示中文的字体：Office 自带的微软雅黑 → macOS / Windows 系统字体 → Linux 常见的 Noto、文泉驿、DejaVu。
    这个脚本用 python3 -I 运行，不引用引擎，所以字体自己找。"""
    yahei = "msyhbd.ttc" if bold else "msyh.ttc"
    cands = ["/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/" + yahei,
             "C:/Windows/Fonts/" + yahei, "/System/Library/Fonts/PingFang.ttc",
             "/System/Library/Fonts/Hiragino Sans GB.ttc", "/System/Library/Fonts/STHeiti Medium.ttc",
             "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
             "/System/Library/Fonts/Helvetica.ttc", "C:/Windows/Fonts/arial.ttf",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
    for path in cands:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size)
    except TypeError:
        return ImageFont.load_default()


def main():
    for st in (sys.stdout, sys.stderr):          # 终端不是 UTF-8 编码时，打不出的字换成问号，不报错退出
        if hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")
    if len(sys.argv) < 3 or sys.argv[1] in ("-h", "--help"):
        sys.exit(__doc__.strip())
    src, out = sys.argv[1], sys.argv[2]
    needs = sys.argv[3:] or sorted(d for d in os.listdir(src) if os.path.isdir(os.path.join(src, d)))
    TW, TH, LW, PAD = 420, 280, 300, 16
    fb, fs = font(26, True), font(17)
    rows = []
    for need in needs:
        d = os.path.join(src, need)
        if not os.path.isdir(d):
            sys.exit(f"{src} 里没有叫 {need} 的文件夹")
        items = sorted(f for f in os.listdir(d) if f.endswith((".jpg", ".png")))
        if items:
            rows.append((need, d, items))
    if not rows:
        sys.exit(f"{src} 里没有候选图：先跑 fetch_commons.py，或者这些关键词没搜到自由许可的图")
    ncol = max(len(r[2]) for r in rows)
    sheet = Image.new("RGB", (LW + ncol * (TW + PAD) + PAD, len(rows) * (TH + 70) + PAD), "white")
    dr = ImageDraw.Draw(sheet)
    for r, (need, d, items) in enumerate(rows):
        y = PAD + r * (TH + 70)
        dr.text((PAD, y + TH // 2 - 15), need, font=fb, fill="#1D1D1F")
        for c, f in enumerate(items):
            im = Image.open(os.path.join(d, f)).convert("RGB")
            im.thumbnail((TW, TH))
            x = LW + c * (TW + PAD)
            sheet.paste(im, (x + (TW - im.width) // 2, y + (TH - im.height) // 2))
            meta_path = os.path.join(d, os.path.splitext(f)[0] + ".json")
            meta = {}
            if os.path.exists(meta_path):
                with open(meta_path, encoding="utf-8") as mf:
                    meta = json.load(mf)
            author = " ".join((meta.get("author") or "").split())[:24]       # 有的作者栏带换行和长说明
            label = f"#{os.path.splitext(f)[0]}  {meta.get('license', '?')} · {author}"
            dr.text((x, y + TH + 6), label, font=fs, fill="#6E6E73")
    sheet.save(out)
    print(out, sheet.size)


if __name__ == "__main__":
    main()
