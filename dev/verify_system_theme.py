# -*- coding: utf-8 -*-
"""系统深浅色按钮的功能回归。

容器（Linux）上没有注册表，这里把检测与写入都换成桩，只验证界面行为：
按钮出现、点击后窗口明暗跟随、文案刷新、设置持久化、索引中拒绝切换、
平台不支持时不显示按钮。真正的注册表读写要在 Windows 上单独验。
"""
import sys
import tkinter as tk
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))
import ftsearch

FAIL = []
OK = []


def check(name, cond, extra=""):
    (OK if cond else FAIL).append(name)
    print(("PASS " if cond else "FAIL ") + name
          + (("  " + str(extra)) if extra and not cond else ""))


state = {"dark": False, "writes": 0}

ftsearch.system_theme_available = lambda: True
ftsearch.system_theme_is_dark = lambda: state["dark"]


def fake_set(dark):
    state["dark"] = bool(dark)
    state["writes"] += 1
    return True


ftsearch.set_system_theme = fake_set

root = tk.Tk()
win = ftsearch.SearchWindow(root)
root.update()

check("三控件齐全", win.seg_style is not None and win.seg_mode is not None
      and win.btn_system is not None)
check("按钮初始文案=切换到深色", win.btn_system.text == u"切换到深色",
      win.btn_system.text)

# 点一次：系统变深，窗口也跟着变深
win.btn_system.command()
for _ in range(40):
    root.update()
    if ftsearch.Theme.MODE == "dark":
        break
    root.update_idletasks()
check("系统被写成深色", state["dark"] is True)
check("窗口明暗跟随系统", ftsearch.Theme.MODE == "dark", ftsearch.Theme.MODE)
check("按钮文案刷新为切换到浅色", win.btn_system.text == u"切换到浅色",
      win.btn_system.text)
check("设置已持久化", ftsearch._load_settings().get("mode") == "dark",
      ftsearch._load_settings())

# 再点一次：回到浅色
win.btn_system.command()
for _ in range(40):
    root.update()
    if ftsearch.Theme.MODE == "light":
        break
    root.update_idletasks()
check("再点回浅色", state["dark"] is False and ftsearch.Theme.MODE == "light")

# 索引中不允许切换
win.busy = True
writes_before = state["writes"]
win.btn_system.command()
for _ in range(5):
    root.update()
check("索引中不写注册表", state["writes"] == writes_before, state["writes"])
check("索引中给出提示", u"索引" in win.status.cget("text"), win.status.cget("text"))
win.busy = False

root.destroy()

# 不可用的平台：按钮不该出现
ftsearch.system_theme_available = lambda: False
root = tk.Tk()
win = ftsearch.SearchWindow(root)
root.update()
check("平台不支持时不显示按钮", win.btn_system is None)
check("其余控件照常", win.seg_mode is not None and win.seg_style is not None)
check("不支持时外观页给出说明", u"Windows 10" in win.theme_hint.cget("text"),
      win.theme_hint.cget("text"))
root.destroy()

print("\n通过 %d 项，失败 %d 项" % (len(OK), len(FAIL)))
sys.exit(1 if FAIL else 0)
