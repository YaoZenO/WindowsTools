# 开发期验证工具

三样东西：

| 文件 | 用途 |
| --- | --- |
| `Dockerfile` | 造一个带 tkinter、Xvfb、中文字体的 Debian 镜像，用来在没有桌面的 Linux 上跑界面 |
| `test_search.py` | 索引与检索回归：仅子目录、多层嵌套、文件/文件夹同名关键词、幂等与失效清理、旧库升级等 10 个场景，不启动界面 |
| `verify_ui.py` | 界面回归：明暗切换（含分帧重建）、切换持久化、检索、预览、忙碌态、最小尺寸 |
| `verify_system_theme.py` | 系统深浅色按钮的回归（容器里没有注册表，用桩代替） |
| `gui_shot.py` + `shot.sh` | 在容器里渲染并截图（Xvfb + xwd） |
| `shot_win.py` | 在 Windows 真机上渲染并截图，连标题栏一起抓（BitBlt，DPI 感知） |
| `test_corners.py` | 直接调 `_rounded_photo` 出放大图，专门看圆角与直线的衔接、和描边是不是匀 |
| `build_icons.py` | 把 `file-search/assets/svg` 的界面图标栅格化成各尺寸 PNG（Edge 无头模式） |
| `build_app_icons.py` | 把品牌图标渲染成浅色 / 深色两套各尺寸 PNG、渲染侧栏手写签名，并重生成 `build/app.ico` |

## 跑法

```bash
docker build -t windows-tools-test:1 dev
docker run -d --name wt -v "$PWD:/repo" -v "$PWD/_shots:/work" windows-tools-test:1 sleep 7200

# 界面回归
docker exec wt bash -lc 'export HOME=/tmp/h && mkdir -p $HOME && Xvfb :95 -screen 0 1200x800x24 & sleep 2; \
  cd /repo/file-search && DISPLAY=:95 python3 ftsearch.py index samples; \
  DISPLAY=:95 python3 /repo/dev/verify_ui.py'

# 截图（输出到 _shots/）
docker exec wt bash /repo/dev/shot.sh
```

两个验证脚本都靠 `Path(__file__)` 定位仓库，不写死路径；跑之前要先有索引，
`verify_ui.py` 里的检索词是「文档」，要保证 `file-search/samples` 已建过索引。

`test_search.py` 不需要任何准备，它在临时目录里造目录树、自己建库：

```bash
python dev/test_search.py
.buildenv38/Scripts/python.exe dev/test_search.py   # 顺便确认 3.8 下也能跑
```

## Windows 真机截图

```bash
python dev/shot_win.py _shots_test
```

一次出六张（检索浅色 / 深色 / 空态、外观浅色 / 深色、设置），窗口固定 1180×760。
脚本把 `DATA_DIR`、`SETTINGS_PATH`、`Store` 全指到临时目录，**不会碰真实索引库与设置**。

## 不占桌面地跑

```bash
WT_HIDDEN=1 python dev/verify_ui.py
```

`WT_HIDDEN=1` 时窗口被设成 `-alpha 0`：几何照算、`winfo_ismapped()` 断言照过，
但桌面上看不到东西。改界面时主人可能正在用电脑，回归就都这么跑。

## 注意

- 换明暗是分帧重建（`_apply_theme` 把界面拆成六段 `after(1)`），所以回归脚本里的 `settle()`
  不能只 `update()` 几次，要循环等到 `win._ready`；断言「切换瞬间」时反过来用它——`_ready` 为 False。
- 图标是自栅格化的贴图（`_icon_photo`），看起来"没画上去"先查它的底色参数：合成用的底色
  必须和图标下方那块实际颜色一致，否则会留下一个方形色块。

- 容器不是 Windows，`system_theme_available()` 会返回 False，两张外观缩略图不会出现；
  `verify_system_theme.py` 打桩成 True 才能测到它。
- 两个回归脚本都自带临时索引库（`tempfile` + 替换 `Store`），跑之前不用先建索引，
  也不会把样本目录写进用户自己的索引。
- 容器里 import 会在 `lib/` 下生成 `__pycache__`，这些已被 `.gitignore` 挡住，
  但截图前最好还是加 `PYTHONDONTWRITEBYTECODE=1`。
- 截图脚本里的窗口尺寸是 1120×700 与 900×560；Xvfb 屏要更大（1200×800）才不会截到一半。
