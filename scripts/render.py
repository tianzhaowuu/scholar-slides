#!/usr/bin/env python3
"""把 .pptx 渲染成 PDF，再拆成每页一张 PNG，外加一张缩略总览图。

    python3 render.py deck.pptx                      # 输出到 deck_render/
    python3 render.py deck.pptx --pages 3,5          # 只导出这几页的 PNG（PDF 仍是整套）
    python3 render.py deck.pptx --engine libreoffice # 指定渲染方式

渲染方式（--engine auto 时按顺序找）：

1. Microsoft PowerPoint（macOS 用 AppleScript，Windows 用 COM）：字体、公式排版都是真的，
   看到什么就是放映时的样子。首选。
2. LibreOffice（soffice --headless）：没有 PowerPoint 时的预览。Office 公式、微软雅黑等字体
   可能显示得不一样，判断「放不放得下」时以 check.py 为准。

macOS 上 PowerPoint 是沙盒应用，只能读写授权过的文件夹。工作目录默认是 ~/.cache/scholar-slides，
第一次渲染时 PowerPoint 会弹「授予访问权限」，请用户自己去 PowerPoint 里点，不要代点。
已经给别的文件夹授过权时，用环境变量 SCHOLAR_SLIDES_WORKDIR 指过去，或者把 ~/.cache/scholar-slides
做成指向它的软链接，就不会再弹。
"""
from __future__ import annotations

import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile
import time
import uuid

MAC_APP = "/Applications/Microsoft PowerPoint.app"
SOFFICE_PATHS = ["/Applications/LibreOffice.app/Contents/MacOS/soffice",
                 r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]

MAC_SCRIPT = '''
with timeout of {timeout} seconds
tell application "Microsoft PowerPoint"
    set n0 to count of presentations
    open POSIX file "{src}"
    set p to missing value
    repeat with q in (get presentations)
        if (name of q) starts with "{stem}" then set p to q
    end repeat
    if p is missing value then error "scholar-slides: PowerPoint did not open the deck"
    save p in POSIX file "{dst}" as save as PDF
    close p saving no
    if n0 is 0 and (count of presentations) is 0 then quit
end tell
end timeout
'''


def workdir():
    """PowerPoint 读写文件的地方。返回解析过软链接的真实路径：沙盒是按真实路径认授权的。"""
    d = os.environ.get("SCHOLAR_SLIDES_WORKDIR") or os.path.expanduser("~/.cache/scholar-slides")
    return os.path.realpath(d)


# ------------------------------------------------------------ 渲染方式
def pdf_mac_powerpoint(src, out_pdf, timeout=300):
    work = workdir()
    os.makedirs(work, exist_ok=True)
    tag = uuid.uuid4().hex[:8]
    tmp_src = os.path.join(work, f"in_{tag}.pptx")
    tmp_dst = os.path.join(work, f"out_{tag}.pdf")
    shutil.copyfile(src, tmp_src)
    esc = lambda s: s.replace("\\", "\\\\").replace('"', '\\"')
    # 按文件名找到刚打开的这一份再导出、关闭。不能用 active presentation：打开被对话框拦住时，
    # 那会是用户正开着的另一份稿子，导出错了不说，还会被不保存地关掉。
    script = MAC_SCRIPT.format(src=esc(tmp_src), dst=esc(tmp_dst), stem=f"in_{tag}", timeout=timeout)
    try:
        r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=timeout + 30)
        if r.returncode != 0 or not os.path.exists(tmp_dst):
            raise RuntimeError("PowerPoint 导出失败：" + (r.stderr.strip() or "没有生成文件") +
                               "\n常见原因：PowerPoint 弹出了「需要修复」「授予访问权限」「登录 / 激活」之类的对话框，"
                               "或者文件本身损坏（先跑 check.py）。请用户看一眼 PowerPoint 的窗口；"
                               "没有对话框还是不行，就请用户退出 PowerPoint 再重试。上一次渲染的图还在，没有被删。")
        shutil.move(tmp_dst, out_pdf)
    finally:
        for p in (tmp_src, tmp_dst):
            if os.path.exists(p):
                os.remove(p)
    return out_pdf


def pdf_win_powerpoint(src, out_pdf, timeout=300):
    """Windows：通过 COM 调 PowerPoint 另存为 PDF（需要 pywin32 或 comtypes）。"""
    try:
        import win32com.client as wc  # pywin32
        app = wc.Dispatch("PowerPoint.Application")
    except ImportError:
        try:
            import comtypes.client as cc
            app = cc.CreateObject("PowerPoint.Application")
        except ImportError as e:
            raise RuntimeError("Windows 上用 PowerPoint 渲染需要 pywin32：pip install pywin32") from e
    opened_before = app.Presentations.Count
    pres = app.Presentations.Open(os.path.abspath(src), True, False, False)   # 只读、无窗口
    try:
        pres.SaveAs(os.path.abspath(out_pdf), 32)                            # 32 = ppSaveAsPDF
    finally:
        pres.Close()
        if opened_before == 0 and app.Presentations.Count == 0:
            app.Quit()
    if not os.path.exists(out_pdf):
        raise RuntimeError("PowerPoint 没有生成 PDF")
    return out_pdf


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in SOFFICE_PATHS:
        if os.path.exists(p):
            return p
    return None


def pdf_libreoffice(src, out_pdf, timeout=300):
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("没找到 LibreOffice（soffice）")
    with tempfile.TemporaryDirectory() as tmp:
        r = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, src],
                           capture_output=True, text=True, timeout=timeout)
        made = glob.glob(os.path.join(tmp, "*.pdf"))
        if r.returncode != 0 or not made:
            raise RuntimeError("LibreOffice 导出失败：" + (r.stderr.strip() or r.stdout.strip() or "没有生成文件"))
        shutil.move(made[0], out_pdf)
    return out_pdf


def has_powerpoint():
    if sys.platform == "darwin":
        return os.path.isdir(MAC_APP)
    if sys.platform.startswith("win"):
        try:
            import winreg
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"))
            return True
        except OSError:
            return False
    return False


def to_pdf(src, out_pdf, engine="auto", timeout=300):
    """返回 (pdf 路径, 实际用的渲染方式)。"""
    if engine in ("auto", "powerpoint") and has_powerpoint():
        fn = pdf_mac_powerpoint if sys.platform == "darwin" else pdf_win_powerpoint
        return fn(src, out_pdf, timeout), "PowerPoint"
    if engine == "powerpoint":
        raise RuntimeError("这台机器上没找到 Microsoft PowerPoint")
    if find_soffice():
        return pdf_libreoffice(src, out_pdf, timeout), "LibreOffice"
    raise RuntimeError("没有可用的渲染方式：需要 Microsoft PowerPoint（macOS / Windows）或 LibreOffice。\n"
                       "都没有时跳过渲染，check.py 照样能查版面；请用户自己打开 .pptx 看。")


# ------------------------------------------------------------ 拆页和总览
def to_png(pdf, outdir, dpi=110, pages=None):
    try:
        import pymupdf as fitz
    except ImportError:          # 老版本 pymupdf 只有 fitz 这个名字
        import fitz
    doc = fitz.open(pdf)
    paths = []
    for i, page in enumerate(doc, 1):
        if pages and i not in pages:
            continue
        pix = page.get_pixmap(dpi=dpi)
        p = os.path.join(outdir, f"slide-{i:02d}.png")
        pix.save(p)
        paths.append(p)
    return paths, len(doc)


def contact_sheet(pngs, out, cols=4, thumb_w=480):
    from PIL import Image, ImageDraw
    if not pngs:
        return None
    ims = [Image.open(p) for p in pngs]
    th = int(thumb_w * ims[0].height / ims[0].width)
    rows = -(-len(ims) // cols)
    pad = 16
    sheet = Image.new("RGB", (cols * (thumb_w + pad) + pad, rows * (th + pad + 22) + pad), "white")
    d = ImageDraw.Draw(sheet)
    for k, (im, p) in enumerate(zip(ims, pngs)):
        r, c = divmod(k, cols)
        x, y = pad + c * (thumb_w + pad), pad + r * (th + pad + 22)
        sheet.paste(im.convert("RGB").resize((thumb_w, th)), (x, y + 20))
        d.rectangle([x, y + 20, x + thumb_w - 1, y + 20 + th - 1], outline=(200, 200, 200))
        d.text((x, y + 2), os.path.basename(p), fill=(90, 90, 90))
    sheet.save(out)
    return out


def _console():
    """终端不是 UTF-8 编码时（Windows 的 cp936、cp1252），打不出的字换成问号，不让脚本因为一个 ✅ 报错退出。"""
    for st in (sys.stdout, sys.stderr):
        if (getattr(st, "encoding", "") or "").lower().replace("-", "") != "utf8" and hasattr(st, "reconfigure"):
            st.reconfigure(errors="replace")


def main():
    _console()
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("pptx")
    ap.add_argument("-o", "--outdir")
    ap.add_argument("--pages", help="只导出这些页的 PNG，例如 3,5,7")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--engine", default="auto", choices=["auto", "powerpoint", "libreoffice"])
    a = ap.parse_args()
    src = os.path.abspath(a.pptx)
    outdir = os.path.abspath(a.outdir or os.path.splitext(src)[0] + "_render")
    os.makedirs(outdir, exist_ok=True)
    pages = {int(x) for x in a.pages.split(",")} if a.pages else None
    t0 = time.time()
    pdf, used = to_pdf(src, os.path.join(outdir, "deck.pdf"), a.engine)
    if not pages:                 # 导出成功了才清掉上一次的图：导出失败时旧图还在，不会两手空空
        for f in os.listdir(outdir):
            if f.startswith("slide-") and f.endswith(".png"):
                os.remove(os.path.join(outdir, f))
    pngs, total = to_png(pdf, outdir, a.dpi, pages)
    sheet = None if pages else contact_sheet(pngs, os.path.join(outdir, "overview.png"))
    print(f"{used} 渲染完成：{total} 页，用时 {time.time() - t0:.0f} 秒")
    if used == "LibreOffice":
        print("注意：LibreOffice 的公式和字体可能和 PowerPoint 不一样，只作预览。")
    print(f"PDF：{pdf}")
    if sheet:
        print(f"总览：{sheet}")
    for p in pngs:
        print(p)


if __name__ == "__main__":
    try:
        main()
    except (RuntimeError, subprocess.TimeoutExpired) as e:
        sys.exit(str(e))
