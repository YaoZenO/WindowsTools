# -*- coding: utf-8 -*-
"""界面回归：导航切换、页面状态、检索、主题、忙碌态、最小尺寸。

前提：已对 file-search/samples 建过索引（检索词是「文档」）。
用法：python3 dev/verify_ui.py
"""
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))

import tkinter as tk
import ftsearch

passed = []
failed = []


def check(name, ok, detail=""):
    (passed if ok else failed).append(name)
    print(("  ok   " if ok else "  FAIL ") + name
          + ("" if not detail else "  -> " + str(detail)))


root = tk.Tk()
root.geometry("1200x760")
win = ftsearch.SearchWindow(root)
root.update()


def settle():
    for _ in range(4):
        root.update()


# ---- 外壳 ----
check("三个导航项都在", len(win.nav_items) == 3, sorted(win.nav_items))
check("默认停在检索页", win.page == "search")
check("检索页在显示", win.pages["search"].winfo_ismapped())

win.show_page("theme")
settle()
check("点导航能切到外观页",
      win.page == "theme" and win.pages["theme"].winfo_ismapped())
check("切页后检索页隐藏", not win.pages["search"].winfo_ismapped())
check("导航高亮跟随",
      win.nav_items["theme"].active and not win.nav_items["search"].active)

win.show_page("settings")
settle()
check("设置页有风格切换",
      win.seg_style is not None and win.seg_style.winfo_exists())
win.show_page("search")
settle()

# ---- 检索 ----
win.placeholder_active = False
win.entry.delete(0, "end")
win.entry.insert(0, u"文档")
win.run_search()
settle()
check("检索有结果", len(win.results) > 0, "%d 条" % len(win.results))
if win.results:
    win.tree.selection_set("0")
    settle()
    check("预览跟随选中", win.pv_name.cget("text") != u"预览",
          win.pv_name.cget("text"))
    check("预览有高亮", len(win.pv_text.tag_ranges("hl")) > 0)

# ---- 明暗切换 ----
win._apply_theme(mode="dark")
settle()
check("切深色后主题生效", ftsearch.Theme.MODE == "dark")
check("切深色后结果保留", len(win.results) > 0, "%d 条" % len(win.results))
check("切深色后关键词保留", win._query() == u"文档", win._query())
check("切深色后仍在检索页", win.page == "search")

win.show_page("theme")
settle()
win._apply_theme(mode="light")
settle()
check("切浅色后仍停在原来页面", win.page == "theme", win.page)
check("切页后导航高亮正确", win.nav_items["theme"].active)
win.show_page("search")
settle()

# ---- 紧凑风格 ----
win._apply_theme(style="compact")
settle()
check("紧凑风格生效", ftsearch.Theme.STYLE == "compact")
check("紧凑风格圆角为 0", ftsearch.Theme.RADIUS_CARD == 0)
check("紧凑风格有斑马纹", ftsearch.Theme.USE_ZEBRA)
check("紧凑风格下结果仍在", len(win.results) > 0)
win._apply_theme(style="mac", mode="light")
settle()
check("回到标准风格",
      ftsearch.Theme.STYLE == "mac" and ftsearch.Theme.RADIUS_CARD == 10)

# ---- 忙碌态 ----
win._set_busy(True)
settle()
check("索引中按钮禁用", not win.btn_add.enabled)
win._set_busy(False)
settle()
check("结束后按钮恢复", win.btn_add.enabled)

# ---- 清空 ----
win.clear_search()
settle()
check("清空后状态=就绪", win.status.cget("text") == u"就绪",
      win.status.cget("text"))

# ---- 最小窗口 ----
root.geometry("980x620")
settle()
check("最小尺寸下侧边栏完整", win.sidebar.winfo_height() > 500,
      win.sidebar.winfo_height())
check("最小尺寸下检索框存在", win.entry.winfo_height() > 10)
check("最小尺寸下预览卡未塌", win.pv_text.winfo_height() > 20,
      win.pv_text.winfo_height())

root.destroy()
print("")
print("通过 %d 项，失败 %d 项" % (len(passed), len(failed)))
if failed:
    print("失败项：" + " / ".join(failed))
    sys.exit(1)
