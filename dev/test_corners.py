# -*- coding: utf-8 -*-
"""把真实圆角贴图放大输出，用来肉眼验收「弧线转直线」有没有断裂。

    python dev/test_corners.py          # 输出 _shots_test/corners.png

直接调用 ftsearch._rounded_photo，所以看到的像素就是界面里的像素。
左边是深色块、右边是深色描边的浅色块，两种都要看：只有描边时最容易看出
角上有没有台阶或断口。
"""
import struct
import sys
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "file-search"))

RADIUS = 18
SCALE = 6
CARD_W, CARD_H = 72, 72
BG = "#FFFFFF"
SOLID = "#22242A"
LIGHT = "#F2F2F5"
EDGE = "#8A8A93"


def read_photo(photo, w, h):
    rows = []
    for y in range(h):
        row = []
        for x in range(w):
            rgb = photo.get(x, y)
            if isinstance(rgb, str):
                rgb = tuple(int(part) for part in rgb.split())
            row.append(tuple(int(v) for v in rgb))
        rows.append(row)
    return rows


def main():
    import ftsearch

    root = ftsearch.tk.Tk()
    root.withdraw()
    samples = []
    for label, fill, border in (
        ("solid", SOLID, None),
        ("outline", LIGHT, EDGE),
    ):
        photo = ftsearch._rounded_photo(CARD_W, CARD_H, RADIUS, fill, BG,
                                        border=border, border_w=1)
        samples.append((label, read_photo(photo, CARD_W, CARD_H)))

    gap = 12
    width = (CARD_W + gap) * len(samples) + gap
    height = CARD_H + 2 * gap
    img = [[(255, 255, 255)] * width for _ in range(height)]
    for index, (_, rows) in enumerate(samples):
        ox = gap + index * (CARD_W + gap)
        for y in range(CARD_H):
            img[gap + y][ox:ox + CARD_W] = rows[y]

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
    root.destroy()
    print("wrote", out, big_w, big_h)


if __name__ == "__main__":
    main()
