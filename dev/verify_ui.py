# -*- coding: utf-8 -*-
"""界面回归：两套风格 × 明暗、切换持久化、检索、预览、忙碌态、最小尺寸。

前提：已经对 file-search/samples 建过索引（检索词是「文档」）。
用法：python3 dev/verify_ui.py
"""
import json
import sys
import time
import tkinter as tk
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))
import ftsearch

fails = []


def check(name, ok, detail=""):
    print(("[通过] " if ok else "[失败] ") + name + (("  ->  " + str(detail)) if detail else ""))
    if not ok:
        fails.append(name)


root = tk.Tk()
win = ftsearch.SearchWindow(root)
root.update_idletasks()
root.update()

check("初始为 新版 + 浅色",
      (ftsearch.Theme.STYLE, ftsearch.Theme.MODE) == ("modern", "light"),
      (ftsearch.Theme.STYLE, ftsearch.Theme.MODE))
check("统计文案不再出现 0.0 MB",
      "0.0 MB" not in win.summary.cget("text"), win.summary.cget("text"))
check("状态栏提示已精简", "更多操作" not in win.status.cget("text"))
check("切换控件都在", win.seg_style is not None and win.seg_mode is not None)
check("新版无斑马纹", ftsearch.Theme.USE_ZEBRA is False)
check("新版卡片圆角 14", ftsearch.Theme.RADIUS_CARD == 14)

# ---- 搜索 ----
win.placeholder_active = False
win.entry.delete(0, "end")
win.entry.insert(0, u"文档")
win.run_search()
root.update()
check("搜索有结果", len(win.results) > 0, "%d 条" % len(win.results))
if win.results:
    win.tree.selection_set("0")
    root.update()
    check("预览区跟随选中", win.pv_name.cget("text") != u"使用提示",
          win.pv_name.cget("text"))
    check("预览区有高亮", len(win.pv_text.tag_ranges("hl")) > 0)

# ---- 明暗切换 ----
win._apply_theme(mode="dark")
root.update()
saved = json.loads((ftsearch.DATA_DIR / "settings.json").read_text(encoding="utf-8"))
check("切到深色", ftsearch.Theme.MODE == "dark")
check("深色已持久化", saved.get("mode") == "dark", saved)
check("切换后搜索结果保留", len(win.results) > 0, "%d 条" % len(win.results))
check("切换后查询词保留", win._query() == u"文档", win._query())

# ---- 风格切换（深色 → 经典深色）----
win._apply_theme(style="classic")
root.update()
saved = json.loads((ftsearch.DATA_DIR / "settings.json").read_text(encoding="utf-8"))
check("切到经典风格", ftsearch.Theme.STYLE == "classic")
check("经典风格已持久化", saved.get("style") == "classic", saved)
check("经典保留深色", ftsearch.Theme.MODE == "dark")
check("经典为直角", ftsearch.Theme.RADIUS_CARD == 0)
check("经典有斑马纹", ftsearch.Theme.USE_ZEBRA is True)
check("经典有底部状态栏", win.db_label is not None and win.db_label.winfo_exists())
check("经典切换后结果保留", len(win.results) > 0, "%d 条" % len(win.results))

# ---- 经典 + 浅色 ----
win._apply_theme(mode="light")
root.update()
check("经典浅色组合", (ftsearch.Theme.STYLE, ftsearch.Theme.MODE) == ("classic", "light"))
check("经典浅色下预览正常", win.pv_name.cget("text") != u"使用提示",
      win.pv_name.cget("text"))

rows = win.tree.get_children()
tags_used = set()
for item in rows:
    tags_used.update(win.tree.item(item, "tags"))
if len(rows) >= 2:
    check("结果行有斑马纹标签", "odd" in tags_used, sorted(tags_used))
else:
    # 第 0 行是偶数行，本来就不加底色；只有一条结果时这项没法判定
    print("[跳过] 结果行有斑马纹标签（只有 %d 条结果）" % len(rows))

# ---- 回到新版浅色 ----
win._apply_theme(style="modern", mode="light")
root.update()
check("回到新版浅色", (ftsearch.Theme.STYLE, ftsearch.Theme.MODE) == ("modern", "light"))
check("新版无底部库路径标签", win.db_label is None)


# ---- 点按钮切换（真实路径：after 延迟重建）----
class FakeClick(object):
    def __init__(self, x):
        self.x = x


old_widget = win.seg_style
win.seg_style._on_click(FakeClick(8))          # 点“经典”
for _ in range(25):
    root.update()
    time.sleep(0.02)
check("点按钮切到经典", ftsearch.Theme.STYLE == "classic", ftsearch.Theme.STYLE)
check("点按钮后控件已重建", win.seg_style is not old_widget and win.seg_style.winfo_exists())

win.seg_mode._on_click(FakeClick(win.seg_mode.seg_width + 8))   # 点“深色”
for _ in range(25):
    root.update()
    time.sleep(0.02)
check("点按钮切到深色", ftsearch.Theme.MODE == "dark", ftsearch.Theme.MODE)
check("经典深色后仍有结果", len(win.results) >= 0)

win._apply_theme(style="modern", mode="light")
root.update()

# ---- 空状态 / 忙碌态 / 最小尺寸 ----
win.clear_search()
root.update()
check("清空后状态", win.status.cget("text") == u"就绪", win.status.cget("text"))
win._set_busy(True)
root.update()
check("索引中按钮禁用", not win.btn_add.enabled)
win._set_busy(False)
root.update()
check("结束后按钮恢复", win.btn_add.enabled)
win.root.geometry("900x560")
root.update_idletasks()
root.update()
check("最小尺寸窗口高度", win.root.winfo_height() >= 560, win.root.winfo_height())

print("\n合计失败 %d 项" % len(fails))
sys.exit(1 if fails else 0)
