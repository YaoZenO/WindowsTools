# -*- coding: utf-8 -*-
"""对比几种圆角曲线，用来挑选曲率指数。

    python dev/test_corners.py          # 输出 _shots_test/corners.png

用 ftsearch 里真正的 _corner_offsets 画，所以看到的就是界面里的形状。
"""
import struct
import sys
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "file-search"))
from ftsearch import _corner_offsets  # noqa: E402

RADIUS = 18
SCALE = 4
CARD_W, CARD_H = 110, 64
BG = (255, 255, 255)
FG = (34, 36, 40)

VARIANTS = (
    ("n=2.0 正圆", 2.0),
    ("n=2.2", 2.2),
    ("n=2.6", 2.6),
    ("n=3.2", 3.2),
    ("n=4.0", 4.0),
)


def render(w, h, radius, n):
    offs = _corner_offsets(radius, n)
    tile = [[BG] * w for _ in range(h)]
    for y in range(h):
        if y < len(offs):
            edge = offs[y]
        elif y >= h - len(offs):
            edge = offs[h - 1 - y]
        else:
            edge = 0.0
        for x in range(w):
            if x < edge:
                cover = 1.0 - (edge - x)
            elif x > w - edge:
                cover = 1.0 - (x - (w - edge))
            else:
                cover = 1.0
            cover = max(0.0, min(1.0, cover))
            tile[y][x] = tuple(int(BG[i] + (FG[i] - BG[i]) * cover)
                               for i in range(3))
    return tile


def main():
    gap = 14
    width = (CARD_W + gap) * len(VARIANTS) + gap
    height = CARD_H + 2 * gap
    img = [[BG] * width for _ in range(height)]
    for index, (_, n) in enumerate(VARIANTS):
        ox = gap + index * (CARD_W + gap)
        tile = render(CARD_W, CARD_H, RADIUS, n)
        for y in range(CARD_H):
            img[gap + y][ox:ox + CARD_W] = tile[y]

    big_w, big_h = width * SCALE, height * SCALE
    raw = bytearray()
    for y in range(big_h):
        raw.append(0)
        row = img[y // SCALE]
        for x in range(big_w):
            raw.extend(row[x // SCALE])

    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data +
                struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))

    header = struct.pack(">IIBBBBB", big_w, big_h, 8, 2, 0, 0, 0)
    out = Path(__file__).resolve().parents[1] / "_shots_test" / "corners.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) +
                    chunk(b"IDAT", zlib.compress(bytes(raw), 6)) +
                    chunk(b"IEND", b""))
    print("wrote", out, big_w, big_h)
    for label, _ in VARIANTS:
        print(label)


if __name__ == "__main__":
    main()
