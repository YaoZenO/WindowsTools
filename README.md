# WindowsTools

两个自用 Windows 小工具，都是纯本地运行、不联网、不需要安装：

| 工具 | 干什么 | 位置 |
| --- | --- | --- |
| **file-search** 本地全文检索 | 检索文件名里看不出、正文里却有的内容（Word / Excel / PPT / PDF / WPS / 纯文本） | `file-search/` |
| **theme-switcher** 深浅色切换 | 一键在 Windows 浅色 / 深色之间切换，不用翻设置面板（也内置在检索界面右上角） | `theme-switcher/` |

两套工具都适配 **Windows 7 / 10 / 11**；全文检索额外支持 **Linux（银河麒麟、中标麒麟、UOS、Ubuntu）**。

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

首次使用：左下角「添加文件夹」选一个目录，程序会立刻建索引；以后再点「更新索引」只处理新增和改动过的文件。搜索框输入关键词，回车即出结果，右侧是命中片段预览，双击结果直接打开文件。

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

1. **在检索界面里点**：右上角第三个控件「系统浅色 / 系统深色」，点一下系统主题翻转，这个窗口也跟着换。
2. **不开界面**：双击 `theme-switcher\切换深浅色.vbs`。

想要热键就右键 `theme-switcher\创建桌面快捷方式.ps1` → 使用 PowerShell 运行，生成桌面快捷方式并绑定 `Ctrl+Alt+T`。

原理是改写 `HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize` 下的
`AppsUseLightTheme` / `SystemUsesLightTheme`，再广播 `WM_SETTINGCHANGE("ImmersiveColorSet")`，
所以任务栏、开始菜单和已适配的应用会立刻跟着变，不重启资源管理器。Win7 没有深色模式，该功能在 Win7 上自动隐藏。

## 开发说明

- 目标解释器 **Python 3.8.10**：Win7 能装的最后一个大版本，因此代码不能用 3.9+ 语法（海象、`dict |`、内置泛型注解等）。
- 中文检索**不依赖** FTS5 trigram（SQLite 3.34 才有，Win7 自带 3.31 没有），而是写入时自建 bigram 倒排，任何 3.31+ 都能跑。
- `lib/` 里的依赖是 vendored 的纯 Python 包，直接进版本库，这样目标机器不用联网装包：
  - pypdf 3.17.4（3.17 是最后支持 Python 3.8 的版本线）
  - xlrd 2.0.1、olefile 0.47、typing_extensions 4.12.2
- 老格式解析：`.doc` 走 OLE2 piece table，`.ppt` 读 TextCharsAtom / TextBytesAtom，`.xls` 交给 xlrd，`.wps/.et/.dps` 按 OLE2 内部流名路由。
- 界面是 tkinter + ttk（固定 `clam` 主题保证 Windows 与 Linux 观感一致），圆角卡片用逐像素抗锯齿的 Canvas 贴图实现。
- 改完界面先跑 `dev/` 下的两个回归脚本（`verify_ui.py`、`verify_system_theme.py`），再截图肉眼确认；容器与截图的做法写在 `dev/README.md`。

## 状态

已实现：双平台索引与检索、六种老 Office 格式、图形界面（经典 / 新式两套风格 × 浅色 / 深色两套配色）、
结果预览与快捷键、环境自检脚本。

未验证：麒麟实机（UKUI 下双击 `.sh` 的行为、系统中文字体名）、扫描件 PDF 的 OCR（当前只取文字层）。
