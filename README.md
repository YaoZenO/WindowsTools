# WindowsTools

一个 Windows 工具箱：纯本地运行、不联网、免安装依赖。左侧导航在几个工具之间切换，新工具加一页即可。

![本地全文检索](docs/screenshots/search-light.png)

| 浅色 / 深色检索页 | 系统外观页 |
| --- | --- |
| ![检索-深色](docs/screenshots/search-dark.png) | ![系统外观](docs/screenshots/appearance-light.png) |

## 目录

- [平台支持](#平台支持)
- [获取与运行](#获取与运行)
- [工具列表](#工具列表)
- [快速上手](#快速上手)
- [目录结构](#目录结构)
- [开发](#开发)
- [许可](#许可)

## 平台支持

| 平台 | 全文检索 | 深浅色切换 | 验证状态 |
| --- | --- | --- | --- |
| Windows 10 / 11 | ✅ | ✅ | 已验证 |
| Windows 7 | ✅ | 不支持（该系统无全局深浅色） | 已验证，使用 `win7` 专用包 |
| macOS 10.14+ | ✅ | ✅（改写 `AppleInterfaceStyle`） | ⚠️ 未验证：只有代码路径，没在 Mac 上跑过 |
| Linux（银河麒麟 / 中标麒麟 / UOS / Ubuntu） | ✅ | 不支持 | ⚠️ 未验证：麒麟实机的双击 `.sh` 行为、系统中文字体名 |

已知限制：扫描件 PDF 暂不支持 OCR，只提取文字层。

## 获取与运行

**方式一：下载发行版（推荐，Windows）**

到 [Releases](https://github.com/YaoZenO/WindowsTools/releases/latest) 下载最新版，按系统选择：

| 系统 | 选哪个文件 |
| --- | --- |
| Windows 10 / 11 | `*-setup.exe`（安装版）或 `*-portable.zip`（便携版，解压即用） |
| Windows 7 | `*-win7-portable.zip` |

发行版已内置运行环境，不需要另装 Python。

**方式二：从源码运行（所有平台）**

```
git clone https://github.com/YaoZenO/WindowsTools.git
```

需要 Python 3.8 及以上。Windows 上没有 Python 的话，见 `file-search/docs/安装步骤-Windows.txt`（Win7 最后支持的版本是 3.8.10）；麒麟见 `file-search/docs/安装步骤-麒麟.txt`。三个依赖已放在 `file-search/lib/`，不用 `pip install`。

## 工具列表

| 工具 | 用途 | 位置 |
| --- | --- | --- |
| **file-search** 本地全文检索 | 检索文件名里看不出、正文里却有的内容（Word / Excel / PPT / PDF / WPS / 纯文本） | `file-search/` |
| **theme-switcher** 深浅色切换 | 一键切换 Windows 浅色 / 深色，已并入工具箱的「系统外观」页，桌面快捷方式仍可用 | `theme-switcher/` |

## 快速上手

### 全文检索

Windows 双击 `file-search\启动检索.vbs`，Linux 双击 `file-search/启动检索.sh`。

窗口左边是导航栏：**文件检索 / 系统外观 / 设置**，点一下换页（`Ctrl+1/2/3` 同效）。导航栏左下角的太阳 / 月亮只切换本窗口的明暗，并且会被记住。它和系统深浅色是两件事。

首次使用：

1. 在文件检索页左栏点「添加文件夹」，选一个目录，程序会立刻建索引。
2. 以后点「更新索引」，只处理新增和改动过的文件。
3. 搜索框输入关键词，回车出结果。选中结果可在下方预览完整片段，双击直接打开文件。

命令行用法（需先 `cd file-search`）：

```
python ftsearch.py index D:\资料 E:\文档
python ftsearch.py search 论坛
python ftsearch.py stats
```

索引库位置：Windows `%LOCALAPPDATA%\FileSearch\index.db`，Linux `~/.local/share/FileSearch/index.db`。

遇到问题可运行环境自检：`file-search\体检.bat`（Linux 用 `体检.sh`）。

### 深浅色切换

两种用法，改的是同一个东西（Windows 全局主题）：

1. **在工具箱里点**：导航栏 →「系统外观」，点浅色或深色缩略图，系统和窗口一起切换。当前生效的一张有蓝色描边和勾。
2. **不开界面**：双击 `theme-switcher\切换深浅色.vbs`。

想要热键：右键 `theme-switcher\创建桌面快捷方式.ps1` → 使用 PowerShell 运行，会生成桌面快捷方式并绑定 `Ctrl+Alt+T`。

命令行：

```
powershell -File theme-switcher\ThemeSwitch.ps1 -Mode light|dark|status
```

原理：改写 `HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize` 下的 `AppsUseLightTheme` / `SystemUsesLightTheme`，再广播 `WM_SETTINGCHANGE("ImmersiveColorSet")`。任务栏、开始菜单和已适配的应用会立刻跟着变，不用重启资源管理器。

## 目录结构

```
WindowsTools/
├─ file-search/               全文检索
│  ├─ ftsearch.py             主程序（命令行 + 图形界面）
│  ├─ 启动检索.vbs / .sh       双击启动（Windows 无控制台窗口 / Linux）
│  ├─ 体检.bat / .sh           环境自检
│  ├─ lib/                    纯 Python 依赖（vendored，免 pip）
│  ├─ docs/                   使用说明与各平台安装步骤
│  └─ samples/                示例文件（doc/xls/ppt/wps），用来试检索
├─ theme-switcher/            深浅色切换
│  ├─ ThemeSwitch.ps1         切换引擎
│  ├─ 切换深浅色.vbs           双击切换
│  └─ 创建桌面快捷方式.ps1      生成快捷方式并绑定 Ctrl+Alt+T
├─ install/                   Inno Setup 安装脚本
├─ dev/                       回归脚本、截图脚本与设计笔记
└─ docs/screenshots/          README 用的截图
```

构建产物（`dist/`、`dist-win7/`、`release/`）与本地构建工具（`build/`、`tools/`）不入库。

## 开发

- 目标解释器是 **Python 3.8.10**，所以不能用 3.9+ 语法（海象运算符、`dict |`、内置泛型注解等）。
- 中文检索不依赖 FTS5 trigram，而是写入时自建 bigram 倒排，SQLite 3.31+ 即可。
- 支持 `.doc`、`.xls`、`.ppt`、`.wps`、`.et`、`.dps` 等老格式，不需要安装 Office。
- 界面是 tkinter + ttk。加工具只需在 `SearchWindow.PAGES` 登记一项，并写一个 `_build_xxx_page`。
- 改完界面先跑 `dev/` 下的 `verify_ui.py` 和 `verify_system_theme.py`，再截图确认。设置 `WT_HIDDEN=1` 时窗口全透明，不占桌面。

更多内容：

- [dev/README.md](dev/README.md)：开发工具的用法
- [dev/NOTES.md](dev/NOTES.md)：设计笔记，包括自绘圆角、图标栅格化、DWM 标题栏、ICO 的 BGRA 顺序等踩坑记录

## 许可

本项目以 [GPL-3.0](LICENSE) 发布。

`file-search/lib/` 内置了以下纯 Python 包，均为与 GPL-3.0 兼容的宽松许可证，各自遵循其原许可（许可文件在各自目录内，分发时请保留）：

| 包 | 版本 | 说明 |
| --- | --- | --- |
| 包 | 版本 | 许可证 | 说明 |
| --- | --- | --- | --- |
| pypdf | 3.17.4 | BSD-3-Clause | 3.17 是最后支持 Python 3.8 的版本线 |
| xlrd | 2.0.1 | BSD | 读取 `.xls` |
| olefile | 0.47 | BSD | 解析 OLE2 |
| typing_extensions | 4.12.2 | PSF | pypdf 的依赖 |
