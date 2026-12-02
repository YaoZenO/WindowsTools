# -*- coding: utf-8 -*-
"""把 assets/svg 下的图标栅格化成 PNG（白色字形 + 透明底），供 Tk 直接贴图。

Tk 不认 SVG，浏览器认得。这里用 Edge 的无头模式渲染：同一个 SVG 交给 Chromium 画，
再截图成 PNG。相比自己解析 path 手画一遍，省事且不失真。

用法：python dev/build_icons.py
"""
import os
import subprocess
import tempfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
SVG_DIR = REPO / "file-search" / "assets" / "svg"
OUT_DIR = REPO / "file-search" / "assets" / "icons"
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
SIZE = 96  # 2x~6x 冗余：运行时按需要的尺寸再降采样

HTML = """<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
  html, body { margin:0; padding:0; background:transparent; }
  svg { display:block; width:%(size)dpx; height:%(size)dpx; color:#ffffff;
        fill:currentColor; stroke:currentColor; }
</style></head><body>%(svg)s</body></html>
"""


def render(name, svg_text):
    html = HTML % {"size": SIZE, "svg": svg_text}
    with tempfile.TemporaryDirectory() as tmp:
        page = Path(tmp) / "icon.html"
        page.write_text(html, encoding="utf-8")
        out = OUT_DIR / ("%s.png" % name)
        cmd = [
            EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars",
            "--default-background-color=00000000",
            "--window-size=%d,%d" % (SIZE, SIZE),
            "--screenshot=%s" % out,
            "file:///%s" % page.as_posix(),
        ]
        subprocess.run(cmd, check=False, timeout=90,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return out


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for svg in sorted(SVG_DIR.glob("*.svg")):
        name = svg.stem.replace("-duotone", "").replace("-glass-outline", "")
        out = render(name, svg.read_text(encoding="utf-8"))
        size = out.stat().st_size if out.exists() else 0
        print("%-16s -> %-18s %5d B" % (svg.name, out.name, size))


if __name__ == "__main__":
    main()
