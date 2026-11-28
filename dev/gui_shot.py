# -*- coding: utf-8 -*-
"""构建界面并填入查询，供截图使用。

argv: [查询词] [窗口尺寸] [mode] [style] [page] [sysdark]

容器不是 Windows，系统外观页的按钮默认不出现；设 SHOW_SYSTEM_THEME=1
把 system_theme_available 打桩成 True，纯粹为了检查按钮排版。
"""
import json
import os
import sys
import tkinter as tk
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))
import ftsearch

query = sys.argv[1] if len(sys.argv) > 1 else ""
geometry = sys.argv[2] if len(sys.argv) > 2 else ""
mode = sys.argv[3] if len(sys.argv) > 3 else ""
style = sys.argv[4] if len(sys.argv) > 4 else ""
page = sys.argv[5] if len(sys.argv) > 5 else "search"
sys_dark = (sys.argv[6] if len(sys.argv) > 6 else "0") == "1"

if os.environ.get("SHOW_SYSTEM_THEME") == "1":
    ftsearch.system_theme_available = lambda: True
    ftsearch.system_theme_is_dark = lambda: sys_dark

if mode or style:
    settings = {}
    if mode:
        settings["mode"] = mode
    if style:
        settings["style"] = style
    ftsearch.DATA_DIR.mkdir(parents=True, exist_ok=True)
    (ftsearch.DATA_DIR / "settings.json").write_text(
        json.dumps(settings), encoding="utf-8")

root = tk.Tk()
win = ftsearch.SearchWindow(root)
root.update()
if geometry:
    win.root.geometry(geometry)
    root.update()

win.show_page(page, focus=False)
root.update()

if query and page == "search":
    win.placeholder_active = False
    win.entry.delete(0, "end")
    win.entry.configure(fg=ftsearch.Theme.TEXT, insertwidth=2)
    win.entry.insert(0, query)
    win._sync_clear_button()
    win.run_search()
    root.update()
    if win.results:
        win.tree.selection_set("0")
        win.tree.focus("0")
        root.update()

root.after(300, lambda: root.lift())
root.mainloop()
