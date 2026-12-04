# -*- coding: utf-8 -*-
"""把品牌图标 SVG 栅格化成各尺寸 PNG，供窗口图标按当前明暗切换。

Tk 不认 SVG，Windows 的任务栏与标题栏也只认 HICON，所以这里先用 Edge 无头模式
把 SVG 画成透明底 PNG，运行时按尺寸 1:1 取用，避免缩放把曲线边缘糊掉。

用法：python dev/build_app_icons.py
输出：file-search/assets/icons/appicon-light_<size>.png 与 appicon-dark_<size>.png
"""
import subprocess
import tempfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
SRC_DIR = REPO / "file-search" / "assets" / "svg"
OUT_DIR = REPO / "file-search" / "assets" / "icons"
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
SIZES = (16, 24, 32, 48, 64, 128, 256)

VARIANTS = {
    "light": "yaokit-icon-light.svg",
    "dark": "yaokit-icon-dark.svg",
}

HTML = """<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
  html, body { margin:0; padding:0; width:100%%; height:100%%; background:transparent; overflow:hidden; }
  svg { display:block; width:%(size)dpx; height:%(size)dpx; }
</style></head><body>%(svg)s</body></html>
"""


def render(svg_text, size, out):
    html = HTML % {"size": size, "svg": svg_text}
    with tempfile.TemporaryDirectory() as tmp:
        page = Path(tmp) / "icon.html"
        page.write_text(html, encoding="utf-8")
        subprocess.run([
            EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars",
            "--default-background-color=00000000",
            "--force-device-scale-factor=1",
            "--window-size=%d,%d" % (size, size),
            "--screenshot=%s" % out,
            "file:///%s" % page.as_posix(),
        ], check=False, timeout=120,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return out


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for variant, filename in VARIANTS.items():
        source = SRC_DIR / filename
        if not source.is_file():
            raise SystemExit("缺少源文件：%s" % source)
        text = source.read_text(encoding="utf-8")
        for size in SIZES:
            out = OUT_DIR / ("appicon-%s_%d.png" % (variant, size))
            render(text, size, out)
            print("%-28s %6d B" % (out.name, out.stat().st_size if out.exists() else 0))
    build_exe_icon()
    print("build/app.ico           %6d B" % (REPO / "build" / "app.ico").stat().st_size)


def build_exe_icon():
    """exe / 安装包的图标：用浅色那枚，16px 在深色任务栏上也能看清。

    帧写成 BMP 而不是内嵌 PNG——Win7 的 shell 不认 PNG 帧。
    """
    import sys
    sys.path.insert(0, str(REPO / "file-search"))
    import ftsearch as app
    frames = []
    for size in (16, 32, 48, 64, 128, 256):
        png = OUT_DIR / ("appicon-light_%d.png" % size)
        width, height, rgba = app._decode_png(png.read_bytes())
        frames.append((size, app._dib_bytes(size, rgba)))
    (REPO / "build" / "app.ico").write_bytes(app._ico_blob(frames))


if __name__ == "__main__":
    main()
