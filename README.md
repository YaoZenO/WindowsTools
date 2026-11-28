# WindowsTools

一个自用的 Windows 工具箱：纯本地运行、不联网、不需要安装，左侧导航在几个工具之间切换，后续新工具直接加一页。

| 工具 | 干什么 | 位置 |
| --- | --- | --- |
| **file-search** 本地全文检索 | 检索文件名里看不出、正文里却有的内容（Word / Excel / PPT / PDF / WPS / 纯文本） | `file-search/` |
| **theme-switcher** 深浅色切换 | 一键在 Windows 浅色 / 深色之间切换，不用翻设置面板（已并入工具箱的「系统外观」页，桌面快捷方式仍然可用） | `theme-switcher/` |

两套工具都适配 **Windows 7 / 10 / 11**；全文检索额外支持 **Linux（银河麒麟、中标麒麟、UOS、Ubuntu）** 与 **macOS 10.14+**。

---

## 目录结构

```
WindowsTools/
├─ file-search/
│  ├─ ftsearch.py            主程序（命令行 + 图形界面）
│  ├─ 启动检索.vbs            Windows 双击启动（无控制台窗口）
│  ├─ 启动检索.sh             Linux 双击启动
│  ├─ 体检.bat / 体检.sh      环境自检
│  ├─ lib/                   三个纯 Python 依赖，免 pip 安装
│  ├─ docs/                  使用说明与两个平台的安装步骤
│  └─ samples/               示例文件（doc/xls/ppt/wps，用来试检索）
└─ theme-switcher/
   ├─ ThemeSwitch.ps1        切换引擎（也支持命令行 -Mode light|dark|status）
   ├─ 切换深浅色.vbs          双击切换
   └─ 创建桌面快捷方式.ps1     生成桌面快捷方式并绑定 Ctrl+Alt+T
```

## 快速上手

### 全文检索

```
双击 file-search\启动检索.vbs
```

窗口左边是导航栏：**文件检索 / 系统外观 / 设置**，点一下就换页（`Ctrl+1/2/3` 同效）。导航栏左下角那对太阳 / 月亮只切本窗口的明暗，会记住；系统和本窗口的明暗是两件事，所以只有这一个入口，别处不再重复。

首次使用：文件检索页左栏点「添加文件夹」选一个目录，程序会立刻建索引；以后再点「更新索引」只处理新增和改动过的文件。搜索框输入关键词，回车即出结果，选中结果在下方预览完整片段，双击直接打开文件。

命令行同样可用：

```
python ftsearch.py index D:\资料 E:\文档
python ftsearch.py search 论坛
python ftsearch.py stats
```

索引库位置：Windows `%LOCALAPPDATA%\FileSearch\index.db`，Linux `~/.local/share/FileSearch/index.db`。

**没有 Python？** 见 `file-search/docs/安装步骤-Windows.txt`（Python 3.8.10 是最后一个支持 Win7 的版本）。

### 深浅色切换

两种用法，改的是同一个东西（Windows 全局主题）：

1. **在工具箱里点**：导航栏 →「系统外观」，页面上并排放着两张缩略图——左边浅色、右边深色，点哪张系统就变成哪张，窗口跟着换。当前生效的那张有一圈蓝色描边和勾。
2. **不开界面**：双击 `theme-switcher\切换深浅色.vbs`（桌面快捷方式绑了 `Ctrl+Alt+T`）。

想要热键就右键 `theme-switcher\创建桌面快捷方式.ps1` → 使用 PowerShell 运行，生成桌面快捷方式并绑定 `Ctrl+Alt+T`。

原理是改写 `HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize` 下的
`AppsUseLightTheme` / `SystemUsesLightTheme`，再广播 `WM_SETTINGCHANGE("ImmersiveColorSet")`，
所以任务栏、开始菜单和已适配的应用会立刻跟着变，不重启资源管理器。
广播这一下必须放在后台线程：`HWND_BROADCAST` 是同步等所有顶层窗口回消息，
主线程里调，点一下外观就要卡一两秒（曾经就是这么卡住的）。标题栏也会用 DWM 的深色模式接口跟着变（Win10 20H1 起支持，Win7 静默跳过）。
macOS 上同一页改的是系统外观偏好（`AppleInterfaceStyle`，走 osascript），原生标题栏和左上角红黄绿三个按钮由系统负责，不用自己画。
Win7 与 Linux 桌面没有全局深浅色，该页只说明一句，不出缩略图。

## 开发说明

- 目标解释器 **Python 3.8.10**：Win7 能装的最后一个大版本，因此代码不能用 3.9+ 语法（海象、`dict |`、内置泛型注解等）。
- 中文检索**不依赖** FTS5 trigram（SQLite 3.34 才有，Win7 自带 3.31 没有），而是写入时自建 bigram 倒排，任何 3.31+ 都能跑。
- `lib/` 里的依赖是 vendored 的纯 Python 包，直接进版本库，这样目标机器不用联网装包：
  - pypdf 3.17.4（3.17 是最后支持 Python 3.8 的版本线）
  - xlrd 2.0.1、olefile 0.47、typing_extensions 4.12.2
- 老格式解析：`.doc` 走 OLE2 piece table，`.ppt` 读 TextCharsAtom / TextBytesAtom，`.xls` 交给 xlrd，`.wps/.et/.dps` 按 OLE2 内部流名路由。
- 界面是 tkinter + ttk（固定 `clam` 主题保证 Windows / Linux / macOS 观感一致）。外壳是「侧边栏导航 + 内容区」，一个工具一页，加工具只需在 `SearchWindow.PAGES` 登记一项并写一个 `_build_xxx_page`。
- 窗口是一整块：侧栏与内容同色，中间只用一条 1px 细线分区；Win11 上还会通过 DWM 把系统标题栏染成同一个底色
  （`DWMWA_CAPTION_COLOR` 35 / `DWMWA_TEXT_COLOR` 36），标题栏和下面的工具区不会切成两截。
  两个坑记在这里：`winfo_id()` 是内层窗口，DWM 只认外层 Toplevel，得先 `GetParent`，而 ctypes 不声明
  `restype` 会把它截成 32 位有符号数，句柄一大就变负数，之后每个 `DwmSetWindowAttribute` 都返回 E_HANDLE 而静默失败；
  另外窗口没合成之前它可能「返回成功」却在首帧被重置，所以前 1.2 秒要重设几遍。
  Win10 及更早不认这两个属性，退回系统默认色，其余不受影响。
- 圆角全部自绘：逐像素算覆盖率的 Canvas 贴图。卡片 18、输入框 14、按钮与导航 12、内嵌区块 12——
  同一个比例往下收，不会出现「搜索框的圆和别处不一样」；嵌套时内层 = 外层 − 间隙。
  覆盖率不做二维格点采样（4×4 只有 17 级灰，放大就是台阶），而是把每行竖着切 48 刀、对每个像素求「这条竖线有多长在形状里」，
  横向天然是连续分数。整张贴图只用 6~10 次 `put`：底、主体各一次矩形，四个角各一次多行字符串，
  以前逐行刷中段要几百次 Tcl 调用，换主题重建界面时能占掉一半时间。
- 圆角不是「圆弧 + 直线」拼接，而是超椭圆 `((r-dx)/r)^n + ((r-dy)/r)^n = 1`（`n≈2.6`）：曲率从角上平滑衰减到 0，弧线是渐渐变成直线的，没有接点。
  注意 dx 是「从直边往里缩」的量，必须写成 `r - r*(1-((r-dy)/r)^n)^(1/n)`；写成 `r*(1-(dy/r)^n)^(1/n)` 得到的是以角点为圆心的凹曲线，角会往里塌。
  也不能按行算「这一行从第几像素开始实心」：曲线顶部几乎是水平的，一行能横跨好几个像素，那样弧线转直线的地方会留下一整行台阶，看起来像断成两截。
- 字体走候选链，按平台排序：Windows 是 微软雅黑 → MiSans → 鸿蒙黑体 → 思源黑体 / Noto Sans SC；
  macOS 是 苹方 → MiSans → Noto；Linux 是 Noto Sans CJK / 文泉驿。
  Windows 上把雅黑放第一位是因为小字号中文只有它带 hinting，MiSans 在这类字重下笔画会发灰。
  同时把 Tk 的命名字体（TkDefaultFont 等）一起改掉，否则 Entry / Treeview 会和自绘控件不是同一种字。
- 卡片高度用 `auto_height` 按内容自适应（Canvas 默认请求尺寸是 378×265，不收敛就会撑出一大块空白）。
- 图标不用 Unicode 符号（Tk 缺字会变豆腐块），但也不用 `create_oval` / `create_line` 直接画：
  Tk 的矢量图元没有抗锯齿，十几像素下圆的边缘全是台阶。图标改成自己栅格化——把图标描述成
  「圆环 / 圆点 / 线段 / 方框」几种图元，逐像素按到边界的有符号距离算覆盖率，再贴成一张 PhotoImage（`_icon_photo`，按图标名+尺寸+颜色缓存）。
- 程序图标是运行时生成的：纯 Python 画 RGBA（连续曲率方底 + 渐变 + 放大镜），自带 PNG 与 ICO 编码器（zlib + 手写 BMP 帧），
  落地在数据目录。Windows 只挂 `.ico`（任务栏与 Alt+Tab 只认这个）；其他平台用 `iconphoto`。
  **ICO 帧的像素顺序必须是 BGRA**：写成 RGBA，Windows 读出来红蓝对调，蓝底变橙底。
  这一条是拿 LoadImage + DrawIconEx 把两种写法各画一遍、采样像素确认的，别按猜的改。
- 换深浅色：新界面先建在一个**没挂上去的容器**里，建完再一次性替换旧的。
  如果边拆边建（哪怕拆成六帧），屏幕上会连续闪过几个半成品状态——看着就是「灰影闪几下才切过来」。
  离屏建完再换，用户只会看到「旧界面 → 新界面」两帧。
  重建期间 `_ready` 为 False，快捷键与轮询让路；连点第二次直接忽略，不会叠出两套界面。
- 提示板（tooltip）不是独立窗口，而是主窗口里的一个 Canvas 浮层。无边框窗口的圆角只能靠系统
  裁轮廓，裁出来是硬边、还会把 1px 描边切掉（正圆弧的裁切线和我们画的超椭圆不是一条线）；
  浮层没有这个限制，圆角走同一套连续曲率贴图，边缘自带抗锯齿。代价是提示板不能露到窗口外面。
- 交互细节：按钮按下时内容下沉 2px；分段控件的选中块滑过去而不是瞬移（7 帧约 90ms，只改坐标不重建）；
  切页时页头标题与副标题从底色淡入（8 帧约 170ms，只改 fg）；
  结果表跟着鼠标做整行悬停高亮。明暗切换会等滑块滑完再重建界面，否则动画还没播完控件就被销毁了。
- 改完界面先跑 `dev/` 下的两个回归脚本（`verify_ui.py`、`verify_system_theme.py`），再截图肉眼确认；工具用法写在 `dev/README.md`。
  `WT_HIDDEN=1` 时两个脚本会把窗口设成全透明，逻辑照跑但不占桌面。

## 状态

已实现：索引与检索（Windows / Linux / macOS）、六种老 Office 格式、三页导航外壳、
结果预览与快捷键、环境自检脚本；界面是 macOS 观感一套，配浅色 / 深色两套配色。

未验证：麒麟实机（UKUI 下双击 `.sh` 的行为、系统中文字体名）、macOS 实机（只有代码路径，
没在 Mac 上跑过）、扫描件 PDF 的 OCR（当前只取文字层）。
