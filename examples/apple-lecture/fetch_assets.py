"""下载示例课件用的照片（Wikimedia Commons，自由许可），并记下作者和许可。

    python3 fetch_assets.py          # 大约 8 张、6 MB，存到 assets/photos/，署名写进 assets/credits.json

不下载也能生成课件：build.py 找不到照片时，封面、章节页和结尾页用纯色底，侧栏照片不放。
"""
import io
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "assets", "photos")
API = "https://commons.wikimedia.org/w/api.php"
UA = "scholar-slides-example/1.0 (educational slide example)"


def get(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=90) as r:
        return r.read()


def clean(s):
    return " ".join(re.sub(r"<[^>]+>", " ", s or "").split())


def main():
    for st in (sys.stdout, sys.stderr):          # author names may not be printable in the console's encoding
        if hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")
    with open(os.path.join(HERE, "photos.json"), encoding="utf-8") as f:
        plan = json.load(f)
    os.makedirs(OUT, exist_ok=True)
    credits = {}
    for slot, spec in plan.items():
        if slot.startswith("_"):
            continue
        q = {"action": "query", "format": "json", "titles": spec["title"], "prop": "imageinfo",
             "iiprop": "url|extmetadata", "iiurlwidth": "1920"}
        page = next(iter(json.loads(get(API + "?" + urllib.parse.urlencode(q)))["query"]["pages"].values()))
        ii = page["imageinfo"][0]
        md = ii.get("extmetadata", {})
        im = Image.open(io.BytesIO(get(ii.get("thumburl") or ii["url"]))).convert("RGB")
        im.thumbnail((1920, 1600), Image.LANCZOS)
        im.save(os.path.join(OUT, f"{slot}.jpg"), "JPEG", quality=86, optimize=True, progressive=True)
        author = clean(md.get("Artist", {}).get("value"))[:80]
        lic = clean(md.get("LicenseShortName", {}).get("value"))
        short = "public domain" if lic.lower().startswith("public") else lic
        credits[slot] = {"file": f"photos/{slot}.jpg", "author": author, "license": lic,
                         "page": ii["descriptionurl"], "credit": f"{author}, {short}, via Wikimedia Commons"}
        print(f"{slot}: {im.size[0]}×{im.size[1]}  {lic}  {author}")
        time.sleep(0.5)
    json.dump(credits, open(os.path.join(HERE, "assets", "credits.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("ok")


if __name__ == "__main__":
    main()
