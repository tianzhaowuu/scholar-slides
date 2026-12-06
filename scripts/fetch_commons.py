"""在 Wikimedia Commons 搜候选照片，下载 1600 像素宽的预览图和许可信息。

    python3 -I fetch_commons.py <out_dir> <plan.json>

plan.json: {"cover": {"queries": ["transmission towers sunset", ...], "n": 4, "landscape": true,
                      "min_width": 1600}, ...}
每张候选图存成 <out_dir>/<需求名>/NN.jpg，旁边的 NN.json 记着标题、作者、许可和原图页面。
只保留自由许可：公有领域、CC0、CC BY、CC BY-SA。

下载前先告诉用户要下多少、从哪里下，得到同意再跑。out_dir 用一个新的空文件夹，
读这些文件的 Python 一律加 -I。用户挑好以后，用 Commons API 的 iiurlwidth=1920 再下整页照片要用的大图。
"""
import html
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request

UA = "scholar-slides/1.1 (slide-building tool; fetches freely licensed images)"
API = "https://commons.wikimedia.org/w/api.php"
OK_LIC = re.compile(r"^(public domain|pd|cc0|cc by(-sa)? ?\d(\.\d)?|cc-by(-sa)?-\d(\.\d)?)", re.I)


MAX_BYTES = 25 * 1024 * 1024        # 一张预览图不该超过这个大小，超了就不要


def get(url, binary=False):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=60) as r:
        data = r.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError(f"文件超过 {MAX_BYTES // 2 ** 20} MB，没有下载：{url}")
    return data if binary else json.loads(data.decode("utf-8"))


def strip(s):
    return html.unescape(re.sub(r"<[^>]+>", "", s or "")).strip()


def search(q, limit=30):
    params = {"action": "query", "format": "json", "generator": "search", "gsrsearch": f"filetype:bitmap {q}",
              "gsrnamespace": "6", "gsrlimit": str(limit), "prop": "imageinfo",
              "iiprop": "url|size|mime|extmetadata", "iiurlwidth": "1600"}
    d = get(API + "?" + urllib.parse.urlencode(params))
    pages = sorted((d.get("query") or {}).get("pages", {}).values(), key=lambda p: p.get("index", 999))
    out = []
    for p in pages:
        ii = (p.get("imageinfo") or [{}])[0]
        md = ii.get("extmetadata", {})
        lic = strip(md.get("LicenseShortName", {}).get("value"))
        out.append({"title": p["title"], "width": ii.get("width", 0), "height": ii.get("height", 0),
                    "mime": ii.get("mime"), "thumb": ii.get("thumburl"), "original": ii.get("url"),
                    "page": ii.get("descriptionurl"), "license": lic,
                    "license_url": strip(md.get("LicenseUrl", {}).get("value")),
                    "author": strip(md.get("Artist", {}).get("value"))[:160],
                    "description": strip(md.get("ImageDescription", {}).get("value"))[:240]})
    return out


def main():
    for st in (sys.stdout, sys.stderr):          # 终端不是 UTF-8 编码时，打不出的字换成问号，不报错退出
        if hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")
    if len(sys.argv) != 3 or sys.argv[1] in ("-h", "--help"):
        sys.exit(__doc__.strip())
    out_dir, plan_path = sys.argv[1], sys.argv[2]
    with open(plan_path, encoding="utf-8") as f:
        plan = json.load(f)
    total = 0
    for need, spec in plan.items():
        if not re.fullmatch(r"[\w\-]+", need):       # 需求名用作文件夹名，不能带路径分隔符
            sys.exit(f"需求名 {need!r} 只能用字母、数字、汉字、下划线和连字符")
        d = os.path.join(out_dir, need)
        os.makedirs(d, exist_ok=True)
        seen, picked = set(), []
        for q in spec["queries"]:
            for c in search(q):
                if c["title"] in seen or c["mime"] not in ("image/jpeg", "image/png") or not c["thumb"]:
                    continue
                seen.add(c["title"])
                if not OK_LIC.match(c["license"] or ""):
                    continue
                if c["width"] < spec.get("min_width", 1600):
                    continue
                if spec.get("landscape", True) and c["width"] < 1.25 * c["height"]:
                    continue
                picked.append(c)
                if len(picked) >= spec.get("n", 4):
                    break
            if len(picked) >= spec.get("n", 4):
                break
            time.sleep(0.5)
        for k, c in enumerate(picked, 1):
            data = get(c["thumb"], binary=True)
            ext = ".png" if c["mime"] == "image/png" else ".jpg"
            with open(os.path.join(d, f"{k:02d}{ext}"), "wb") as f:
                f.write(data)
            with open(os.path.join(d, f"{k:02d}.json"), "w", encoding="utf-8") as f:
                json.dump(c, f, ensure_ascii=False, indent=1)
            total += len(data)
            time.sleep(0.3)
        print(f"{need}: {len(picked)} candidates")
    print(f"downloaded {total / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
