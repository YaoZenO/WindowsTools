# -*- coding: utf-8 -*-
"""系统外观页的功能回归。

没有真实注册表时把检测与写入都换成桩，只验证界面行为：两张预览片出现、
选中态跟系统一致、点哪张就切到哪张、窗口明暗跟随、设置持久化、索引中拒绝
切换、平台不支持时不出预览片。真正的系统调用要在目标机上单独验。
"""
import os
import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "file-search"))
import ftsearch

TMP = Path(tempfile.mkdtemp(prefix="wt-theme-test-"))
ftsearch.DATA_DIR = TMP
ftsearch.SETTINGS_PATH = TMP / "settings.json"
_RealStore = ftsearch.Store
ftsearch.Store = lambda *args, **kwargs: _RealStore(TMP / "index.db")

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


def pump(predicate, rounds=60):
    """界面重建排在 after(10) 里，空转 update() 跑不过时钟，必须真的等一会儿。"""
    for _ in range(rounds):
        root.update()
        if predicate():
            return True
        time.sleep(0.01)
        root.update()
    return predicate()


def _quiet(window):
    """WT_HIDDEN=1 时把窗口设成全透明（几何照算，只是看不见）。"""
    if os.environ.get("WT_HIDDEN"):
        try:
            window.attributes("-alpha", 0.0)
        except Exception:
            pass
    return window


root = _quiet(tk.Tk())
# 关窗时还挂着 poll_queue 之类的 after，Tcl 会喊 invalid command name，属噪声
root.report_callback_exception = lambda *exc: None
win = ftsearch.SearchWindow(root)
root.update()
win.show_page("theme", focus=False)
root.update()

check("外观页有两张预览片", sorted(win.tiles) == ["dark", "light"], sorted(win.tiles))
check("当前系统浅色时浅色片被选中",
      win.tiles["light"].active and not win.tiles["dark"].active)
check("窗口明暗开关只在侧边栏", win.seg_mode is not None)

# 点深色片：系统变深，窗口跟着变深
# 点击本身必须立刻返回：以前这里同步广播 WM_SETTINGCHANGE，要等所有窗口
# 回消息，最多卡 2 秒
_t0 = time.perf_counter()
win.tiles["dark"].command("dark")
_click_ms = (time.perf_counter() - _t0) * 1000
check("点外观按钮立刻返回", _click_ms < 80, "%.0f ms" % _click_ms)
ok = pump(lambda: ftsearch.Theme.MODE == "dark" and win._ready)
check("系统被写成深色", state["dark"] is True)
check("窗口明暗跟随系统", ftsearch.Theme.MODE == "dark", ftsearch.Theme.MODE)
check("设置已持久化", ftsearch._load_settings().get("mode") == "dark",
      ftsearch._load_settings())
check("深色片变成选中态",
      win.tiles["dark"].active and not win.tiles["light"].active)

# 再点浅色片：回到浅色
win.tiles["light"].command("light")
pump(lambda: ftsearch.Theme.MODE == "light" and win._ready)
check("再点回浅色", state["dark"] is False and ftsearch.Theme.MODE == "light")

# 索引中不允许切换
win.busy = True
writes_before = state["writes"]
win.tiles["dark"].command("dark")
for _ in range(5):
    root.update()
check("索引中不写系统设置", state["writes"] == writes_before, state["writes"])
check("索引中给出提示", u"索引" in win.status.cget("text"), win.status.cget("text"))
win.busy = False

win.on_close()   # 走应用自己的关窗路径，先撤 after 轮询再销毁

# 不可用的平台：不出预览片
ftsearch.system_theme_available = lambda: False
root = _quiet(tk.Tk())
root.report_callback_exception = lambda *exc: None
win = ftsearch.SearchWindow(root)
root.update()
win.show_page("theme", focus=False)
root.update()
check("平台不支持时不出预览片", not win.tiles)
check("不支持时给出说明", u"没有全局深浅色" in win.theme_hint.cget("text"),
      win.theme_hint.cget("text"))
check("其余控件照常", win.seg_mode is not None)
win.on_close()

print("\n通过 %d 项，失败 %d 项" % (len(OK), len(FAIL)))
sys.exit(1 if FAIL else 0)
