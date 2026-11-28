# -*- coding: utf-8 -*-
"""界面回归：导航切换、页面状态、检索、主题、忙碌态、最小尺寸。

不需要预先建索引：脚本自己在临时目录里建一份，不碰真实索引库。
用法：python3 dev/verify_ui.py
"""
import os
import sys
import time
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))

import tkinter as tk
import ftsearch

def _quiet(window):
    """WT_HIDDEN=1 时把窗口设成全透明。

    回归要断言 winfo_ismapped / 尺寸，不能 withdraw（那样一切都没了），
    但也不能次次在主人桌面上弹窗，所以留个开关：几何照算，只是看不见。
    """
    if os.environ.get("WT_HIDDEN"):
        try:
            window.attributes("-alpha", 0.0)
        except Exception:
            pass
    return window

# 回归必须用临时索引库：以前直接用真实库，测试会把样本目录写进用户自己的
# 索引里，还得事后手工清理。
import tempfile
_TMP = Path(tempfile.mkdtemp(prefix="wt-verify-"))
ftsearch.DATA_DIR = _TMP
ftsearch.SETTINGS_PATH = _TMP / "settings.json"
_RealStore = ftsearch.Store
ftsearch.Store = lambda *args, **kwargs: _RealStore(_TMP / "index.db")
_prepare = _RealStore(_TMP / "index.db")
_prepare.index_folder(REPO / "file-search" / "samples")
_prepare.close()

passed = []
failed = []


def check(name, ok, detail=""):
    (passed if ok else failed).append(name)
    print(("  ok   " if ok else "  FAIL ") + name
          + ("" if not detail else "  -> " + str(detail)))


root = _quiet(tk.Tk())
root.geometry("1180x760")
win = ftsearch.SearchWindow(root)
root.update()


def settle(rounds=80):
    """跑到界面就绪为止。

    换主题是分帧重建（after(1) 一串），update() 一次只推一帧，
    得给它时间片，不能盲数次数。
    """
    for _ in range(rounds):
        root.update()
        if win._ready:
            return
        time.sleep(0.005)


# ---- 外壳 ----
check("三个导航项都在", len(win.nav_items) == 3, sorted(win.nav_items))
check("默认停在检索页", win.page == "search")
check("检索页在显示", win.pages["search"].winfo_ismapped())

win.show_page("theme")
settle()
check("点导航能切到外观页",
      win.page == "theme" and win.pages["theme"].winfo_ismapped())
check("外观页有两张预览片", len(win.tiles) == 2, sorted(win.tiles))
check("外观页不再重复放窗口明暗开关",
      not hasattr(win, "seg_page_mode"))
check("切页后检索页隐藏", not win.pages["search"].winfo_ismapped())
check("导航高亮跟随",
      win.nav_items["theme"].active and not win.nav_items["search"].active)

win.show_page("settings")
settle()
check("设置页不再有风格切换", not hasattr(win, "seg_style"))
check("圆角是一把尺子：卡片 > 输入框 > 按钮",
      ftsearch.Theme.RADIUS_CARD > ftsearch.Theme.RADIUS_FIELD
      > ftsearch.Theme.RADIUS_CTRL,
      (ftsearch.Theme.RADIUS_CARD, ftsearch.Theme.RADIUS_FIELD,
       ftsearch.Theme.RADIUS_CTRL))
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

# ---- 换主题是分帧重建，不能卡住事件循环 ----
win._apply_theme(mode="dark")
check("换主题当下还没重建完", not win._ready)
settle()
check("分帧结束界面就绪", win._ready and len(win.pages) == 3)
check("深色生效且圆角不变",
      ftsearch.Theme.MODE == "dark" and ftsearch.Theme.RADIUS_CARD == 18)
check("换主题后结果仍在", len(win.results) > 0)
win._apply_theme(mode="light")
settle()
check("回到浅色", ftsearch.Theme.MODE == "light")

# ---- 分段控件的选中块要滑动，不是瞬移 ----
top = tk.Toplevel(root)
top.attributes("-alpha", 0.0)
seg = ftsearch.Segmented(top, (("a", u"A"), ("b", u"B")), "a")
seg.pack()
root.update()
start_x = seg._pill_x
class _Click(object):
    x = seg.seg_width + 5      # 点在第二格上
seg._on_click(_Click())
root.update()
mid_x = seg._pill_x
for _ in range(40):
    root.update()
    time.sleep(0.005)
check("选中块是滑过去的", start_x < mid_x < 2 + seg.seg_width,
      (start_x, mid_x, 2 + seg.seg_width))
check("滑动到位", abs(seg._pill_x - (2 + seg.seg_width)) < 1.5, seg._pill_x)
top.destroy()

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
root.geometry("1020x660")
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
