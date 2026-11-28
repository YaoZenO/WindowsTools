# -*- coding: utf-8 -*-
"""构建界面并填入查询，供截图使用。

argv: [查询词] [窗口尺寸] [mode: light/dark] [style: modern/classic]

容器不是 Windows，系统深浅色按钮默认不出现；设 SHOW_SYSTEM_THEME=1
可以把它打桩成「可用」，纯粹为了检查第三个控件的排版。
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
sys_dark = (sys.argv[5] if len(sys.argv) > 5 else "0") == "1"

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
if geometry:
    win.root.geometry(geometry)
if query:
    win.placeholder_active = False
    win.entry.delete(0, "end")
    win.entry.configure(fg=ftsearch.Theme.TEXT, insertwidth=2)
    win.entry.insert(0, query)
    win._sync_clear_button()
    win.run_search()
    win.tree.focus_force()
root.after(300, lambda: root.lift())
root.mainloop()
