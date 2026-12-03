# -*- coding: utf-8 -*-
"""在 Windows 上真机渲染界面并截图（连标题栏一起），用来肉眼验收排版。

    python dev/shot_win.py 输出目录 [--size 1180x760]

截图直接用 BitBlt 抓屏幕上的窗口区域：PrintWindow 抓不到 DWM 合成的标题栏，
而标题栏深浅色本身就是要看的一项。
"""
import ctypes
import os
import struct
import sys
import time
import zlib
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))
import ftsearch  # noqa: E402

ftsearch.enable_dpi_awareness()

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32
SRCCOPY = 0x00CC0020


def _h(handle):
    """把句柄截回 32 位再交给 ctypes。

    GDI 句柄本身就是 32 位，但 ctypes 按 64 位取值时会把高半部分补成 1，
    原样传回去 GDI 认不出来，BitBlt 就静默失败、图全黑。
    """
    return ctypes.c_void_p(handle & 0xFFFFFFFF)


gdi32.CreateCompatibleDC.restype = ctypes.c_void_p
gdi32.CreateCompatibleDC.argtypes = [ctypes.c_void_p]
gdi32.CreateCompatibleBitmap.restype = ctypes.c_void_p
gdi32.CreateCompatibleBitmap.argtypes = [ctypes.c_void_p, ctypes.c_int,
                                         ctypes.c_int]
gdi32.SelectObject.restype = ctypes.c_void_p
gdi32.SelectObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
gdi32.BitBlt.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                         ctypes.c_int, ctypes.c_int, ctypes.c_void_p,
                         ctypes.c_int, ctypes.c_int, ctypes.c_uint]
gdi32.DeleteObject.argtypes = [ctypes.c_void_p]
gdi32.DeleteDC.argtypes = [ctypes.c_void_p]
gdi32.GetDIBits.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
                            ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p,
                            ctypes.c_uint]
gdi32.GetDIBits.restype = ctypes.c_int
user32.GetDC.restype = ctypes.c_void_p
user32.GetDC.argtypes = [ctypes.c_void_p]
user32.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]


def png_rgb(width, height, rgb):
    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data +
                struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))
    raw = bytearray()
    for y in range(height):
        raw.append(0)
        raw.extend(rgb[y * width * 3:(y + 1) * width * 3])
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) +
            chunk(b"IDAT", zlib.compress(bytes(raw), 6)) + chunk(b"IEND", b""))


def grab(hwnd, path):
    rect = ctypes.wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    # GetWindowRect 含一圈看不见的调整边框（左右下各 7px），照着它抓会在边上
    # 带进桌面残影；DWM 的可见边框才是屏幕上真正看到的那块
    frame = ctypes.wintypes.RECT()
    try:
        ctypes.windll.dwmapi.DwmGetWindowAttribute(
            hwnd, 9, ctypes.byref(frame), ctypes.sizeof(frame))
    except Exception:
        frame = rect
    x, y = frame.left, frame.top
    width, height = frame.right - frame.left, frame.bottom - frame.top

    # 从屏幕 DC 抓。用窗口 DC 在 DWM 合成下经常整张全黑
    screen = _h(user32.GetDC(None))
    mem = gdi32.CreateCompatibleDC(screen)
    bmp = gdi32.CreateCompatibleBitmap(screen, width, height)
    gdi32.SelectObject(mem, _h(bmp))
    if not gdi32.BitBlt(mem, 0, 0, width, height, screen, x, y, SRCCOPY):
        # 桌面锁屏、或窗口被遮挡取不到屏幕 DC 时，BitBlt 会直接失败。
        # PrintWindow 让窗口自己重画一遍到内存 DC，这两种情况都能拿到完整画面。
        gdi32.DeleteObject(_h(bmp))
        gdi32.DeleteDC(mem)
        user32.ReleaseDC(None, screen)
        return _grab_printwindow(hwnd, path)

    # 24 位 DIB 每行按 4 字节对齐，宽 1182 时行尾要补 2 字节；
    # 少算这两个字节 GetDIBits 会把 biSizeImage 判为不对，直接返回 0 行（整张全黑）
    stride = (width * 3 + 3) // 4 * 4
    header = struct.pack("<IiiHHIIiiII", 40, width, -height, 1, 24, 0,
                         stride * height, 0, 0, 0, 0)
    buf = ctypes.create_string_buffer(header + b"\x00" * (stride * height))
    rows = gdi32.GetDIBits(mem, _h(bmp), 0, height, ctypes.byref(buf, 40),
                           ctypes.byref(buf), 0)
    if rows != height:
        raise RuntimeError("GetDIBits 只取到 %d/%d 行" % (rows, height))

    gdi32.DeleteObject(_h(bmp))
    gdi32.DeleteDC(mem)
    user32.ReleaseDC(None, screen)

    # GetDIBits 用负高度时已经是自上而下，只需去掉行尾补齐并把 BGR 换成 RGB
    raw = buf.raw[40:40 + stride * height]
    data = bytearray()
    for row in range(height):
        data.extend(raw[row * stride:row * stride + width * 3])
    for index in range(0, len(data), 3):
        data[index], data[index + 2] = data[index + 2], data[index]
    Path(path).write_bytes(png_rgb(width, height, bytes(data)))
    return width, height


def _grab_printwindow(hwnd, path):
    """让窗口把自身内容画到内存 DC 再取出来，用于 BitBlt 拿不到屏幕的场合。"""
    rect = ctypes.wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(rect))
    width = rect.right - rect.left
    height = rect.bottom - rect.top
    if width < 2 or height < 2:
        raise RuntimeError("窗口尺寸无效：%dx%d" % (width, height))

    window_dc = _h(user32.GetWindowDC(hwnd))
    mem = gdi32.CreateCompatibleDC(window_dc)
    bmp = gdi32.CreateCompatibleBitmap(window_dc, width, height)
    gdi32.SelectObject(mem, _h(bmp))
    user32.PrintWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
    user32.PrintWindow.restype = ctypes.c_int
    user32.GetWindowDC.argtypes = [ctypes.c_void_p]
    user32.GetWindowDC.restype = ctypes.c_void_p
    user32.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    if not user32.PrintWindow(_h(hwnd), _h(mem), 0x00000002):  # PW_RENDERFULLCONTENT
        gdi32.DeleteObject(_h(bmp))
        gdi32.DeleteDC(mem)
        user32.ReleaseDC(_h(hwnd), _h(window_dc))
        raise RuntimeError("PrintWindow 也失败了")

    stride = (width * 3 + 3) // 4 * 4
    header = struct.pack("<IiiHHIIiiII", 40, width, -height, 1, 24, 0,
                         stride * height, 0, 0, 0, 0)
    buf = ctypes.create_string_buffer(header + b"\x00" * (stride * height))
    rows = gdi32.GetDIBits(mem, _h(bmp), 0, height, ctypes.byref(buf, 40),
                           ctypes.byref(buf), 0)
    gdi32.DeleteObject(_h(bmp))
    gdi32.DeleteDC(mem)
    user32.ReleaseDC(hwnd, window_dc)
    if rows != height:
        raise RuntimeError("GetDIBits 只取到 %d/%d 行" % (rows, height))

    raw = buf.raw[40:40 + stride * height]
    data = bytearray()
    for row in range(height):
        data.extend(raw[row * stride:row * stride + width * 3])
    for index in range(0, len(data), 3):
        data[index], data[index + 2] = data[index + 2], data[index]
    Path(path).write_bytes(png_rgb(width, height, bytes(data)))
    return width, height


def main():
    out_dir = Path(sys.argv[1] if len(sys.argv) > 1 else REPO / "_shots")
    out_dir.mkdir(parents=True, exist_ok=True)
    size = "1180x760"
    if "--size" in sys.argv:
        size = sys.argv[sys.argv.index("--size") + 1]

    # 真机没有可写的隔离配置，就把界面偏好与索引库都指到临时目录，
    # 绝不能落到 %LOCALAPPDATA%\yytools 里去动真实数据
    import tempfile
    tmp = Path(tempfile.mkdtemp(prefix="wt-shot-"))
    ftsearch.DATA_DIR = tmp
    ftsearch.SETTINGS_PATH = tmp / "settings.json"
    real_store = ftsearch.Store
    ftsearch.Store = lambda *args, **kwargs: real_store(tmp / "index.db")

    sample_docs = tmp / "docs"
    sample_docs.mkdir(parents=True, exist_ok=True)
    docs = {
        "2026年度规划.md": "# 年度规划\n\n本年度重点是把索引服务的覆盖率提到八成，"
                          "文档与发票归档同步推进。\n",
        "会议纪要-11月.txt": "会议纪要\n\n讨论文档归档流程，决定下月起所有发票扫描件统一命名。\n",
        "差旅报销说明.md": "差旅报销\n\n发票抬头必须是单位全称，电子发票请附上行程单。\n",
        "合同模板.txt": "服务合同\n\n甲乙双方就文档整理服务达成如下约定。\n",
        "读书笔记.md": "读书笔记\n\n第二章节讲到检索系统的倒排索引结构。\n",
    }
    for name, text in docs.items():
        (sample_docs / name).write_text(text, encoding="utf-8")

    # 再铺一棵只有子文件夹的目录树：检索页要拍出"文件夹也是结果"这一列，
    # 光有平铺文件的话截图里看不出类型列到底在标什么
    nested = {
        "客户资料/2026预算/报价单.txt": "设备采购与差旅费合计。\n",
        "客户资料/2026预算/往来邮件.md": "关于预算调整的往来邮件。\n",
        "客户资料/出差/2026/报销单.txt": "交通与住宿，附行程单。\n",
        "客户资料/出差/2026/总结.md": "本次出差走访了三家客户。\n",
        "内部制度/合同模板/服务合同.txt": "甲乙双方就文档整理服务达成如下约定。\n",
    }
    for rel, text in nested.items():
        target = sample_docs / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(text, encoding="utf-8")

    store = ftsearch.Store()
    for folder in (REPO / "file-search" / "samples", sample_docs):
        store.index_folder(folder)
    store.close()

    # 系统外观跟着要拍的明暗走，否则深色截图里"浅色"缩略图还挂着选中勾
    sys_state = {"dark": False}
    ftsearch.system_theme_available = lambda: True
    ftsearch.system_theme_is_dark = lambda: sys_state["dark"]

    import tkinter as tk
    root = tk.Tk()
    root.geometry("%s+40+40" % size)
    win = ftsearch.SearchWindow(root)
    root.update()
    width, height = (int(x) for x in size.split("x"))
    root.geometry("%dx%d+40+40" % (width, height))
    root.lift()
    root.attributes("-topmost", True)
    root.update()
    time.sleep(0.4)

    hwnd = user32.GetParent(root.winfo_id())

    def settle(seconds=0.5):
        """等界面把异步任务（检索线程 → 队列 → 渲染）走完。

        mainloop 没跑，sleep 期间队列不会有人处理，所以只能自己 pump。
        """
        end = time.time() + seconds
        while time.time() < end:
            root.update()
            time.sleep(0.02)

    def shoot(name, page, mode, query=""):
        sys_state["dark"] = (mode == "dark")
        if ftsearch.Theme.MODE != mode:
            win._apply_theme(mode=mode)   # 重建时按新的系统状态画缩略图
            settle(0.6)
        elif page == "theme":
            win._refresh_theme_page()
        win.show_page(page, focus=False)
        if page == "search":
            win.placeholder_active = False
            win.entry.delete(0, "end")
            win.entry.configure(fg=ftsearch.Theme.TEXT, insertwidth=2)
            if query:
                win.entry.insert(0, query)
            else:
                # 空态就还原成失焦时的样子，别留一个光秃秃的输入框
                win.entry.insert(0, win.PLACEHOLDER)
                win.entry.configure(fg=ftsearch.Theme.FAINT, insertwidth=1)
                win.placeholder_active = True
            win._sync_clear_button()
            win.run_search()
            settle(0.6)
            if query and win.results:
                win.tree.selection_set("0")
                win.tree.focus("0")
        settle(0.6)
        got = grab(hwnd, out_dir / ("%s.png" % name))
        print("截图 %s %s %d 条结果" % (name, got, len(win.results)))

    shoot("win-search-light", "search", "light", u"文档")
    shoot("win-search-dark", "search", "dark", u"文档")
    shoot("win-search-folders", "search", "light", u"预算")
    shoot("win-search-folders-dark", "search", "dark", u"预算")
    shoot("win-search-empty", "search", "light", "")
    shoot("win-theme-light", "theme", "light")
    shoot("win-theme-dark", "theme", "dark")
    shoot("win-settings", "settings", "light")

    root.destroy()
    store.close()


if __name__ == "__main__":
    main()
