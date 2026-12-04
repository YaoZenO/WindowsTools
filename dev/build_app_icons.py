# -*- coding: utf-8 -*-
"""把品牌图标 SVG 栅格化成各尺寸 PNG，供窗口图标按当前明暗切换。

Tk 不认 SVG，Windows 的任务栏与标题栏也只认 HICON，所以这里先用 Edge 无头模式
把 SVG 画成透明底 PNG，运行时按尺寸 1:1 取用，避免缩放把曲线边缘糊掉。

用法：python dev/build_app_icons.py
输出：file-search/assets/icons/appicon-light_<size>.png 与 appicon-dark_<size>.png
"""
import struct
import subprocess
import tempfile
import zlib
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
  svg { display:block; width:%(w)dpx; height:%(h)dpx; }
</style></head><body>%(svg)s</body></html>
"""


def render(svg_text, out, width, height):
    html = HTML % {"w": width, "h": height, "svg": svg_text}
    with tempfile.TemporaryDirectory() as tmp:
        page = Path(tmp) / "icon.html"
        page.write_text(html, encoding="utf-8")
        subprocess.run([
            EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars",
            "--default-background-color=00000000",
            "--force-device-scale-factor=1",
            "--window-size=%d,%d" % (width, height),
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
            render(text, out, size, size)
            print("%-28s %6d B" % (out.name, out.stat().st_size if out.exists() else 0))
    build_signature()
    build_exe_icon()
    print("build/app.ico           %6d B" % (REPO / "build" / "app.ico").stat().st_size)


SIGNATURE_SRC = SRC_DIR / "yaokit-signature.svg"
SIGNATURE_W, SIGNATURE_H = 128, 46
SIGNATURE_INK = {"light": "#151517", "dark": "#F6F2EA"}


def _write_png(path, width, height, rgba):
    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data +
                struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))
    raw = bytearray()
    for y in range(height):
        raw.append(0)
        raw.extend(rgba[y * width * 4:(y + 1) * width * 4])
    header = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) +
                     chunk(b"IDAT", zlib.compress(bytes(raw), 9)) +
                     chunk(b"IEND", b""))


def _halve(rgba, width, height):
    """2×2 盒式平均，按 alpha 预乘，把 2 倍渲染降到目标尺寸。

    手写签名在 39px 高时笔画不到 1px，直接 1x 渲染会被取整成一层灰边；
    从 2 倍缩下来笔锋才实。
    """
    dw, dh = width // 2, height // 2
    out = bytearray(dw * dh * 4)
    for y in range(dh):
        for x in range(dw):
            sr = sg = sb = sa = 0
            for dy in (0, 1):
                for dx in (0, 1):
                    index = ((y * 2 + dy) * width + (x * 2 + dx)) * 4
                    alpha = rgba[index + 3]
                    sa += alpha
                    sr += rgba[index] * alpha
                    sg += rgba[index + 1] * alpha
                    sb += rgba[index + 2] * alpha
            target = (y * dw + x) * 4
            if sa:
                out[target] = sr // sa
                out[target + 1] = sg // sa
                out[target + 2] = sb // sa
            out[target + 3] = sa // 4
    return out


def build_signature():
    """侧栏左上角的手写签名：浅色用黑墨，深色换成米白墨，红笔保持原样。"""
    import sys
    sys.path.insert(0, str(REPO / "file-search"))
    import ftsearch as app

    text = SIGNATURE_SRC.read_text(encoding="utf-8")
    for variant, ink in SIGNATURE_INK.items():
        svg = text.replace("#151517", ink)
        big = OUT_DIR / ("wordmark-%s-2x.tmp.png" % variant)
        render(svg, big, SIGNATURE_W * 2, SIGNATURE_H * 2)
        width, height, rgba = app._decode_png(big.read_bytes())
        out = OUT_DIR / ("wordmark-%s.png" % variant)
        _write_png(out, width // 2, height // 2, _halve(rgba, width, height))
        big.unlink()
        print("%-28s %6d B" % (out.name, out.stat().st_size if out.exists() else 0))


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
