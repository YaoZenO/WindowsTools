# 开发期验证工具

三样东西：

| 文件 | 用途 |
| --- | --- |
| `Dockerfile` | 造一个带 tkinter、Xvfb、中文字体的 Debian 镜像，用来在没有桌面的 Linux 上跑界面 |
| `verify_ui.py` | 界面回归：两套风格 × 明暗、切换持久化、检索、预览、忙碌态、最小尺寸 |
| `verify_system_theme.py` | 系统深浅色按钮的回归（容器里没有注册表，用桩代替） |
| `gui_shot.py` + `shot.sh` | 真实渲染并截图，肉眼检查排版 |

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

## 注意

- 容器不是 Windows，`system_theme_available()` 会返回 False，系统深浅色按钮不会出现；
  `verify_system_theme.py` 打桩成 True 才能测到它。
- 容器里 import 会在 `lib/` 下生成 `__pycache__`，这些已被 `.gitignore` 挡住，
  但截图前最好还是加 `PYTHONDONTWRITEBYTECODE=1`。
- 截图脚本里的窗口尺寸是 1120×700 与 900×560；Xvfb 屏要更大（1200×800）才不会截到一半。
