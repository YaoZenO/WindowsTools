# YaoKit

一个 Windows 工具箱：纯本地运行、不联网、免安装依赖。左侧导航在几个工具之间切换，新工具加一页即可。

这个名字换过两次：`FileSearch` → `yytools` → `YaoKit`。旧名字只留在历史提交和 v0.1.1 的发行包里，程序本身、安装目录、索引库路径都已统一为 `YaoKit`。

![本地全文检索](docs/screenshots/search-light.png)

| 浅色 / 深色检索页 | 系统外观页 |
| --- | --- |
| ![检索-深色](docs/screenshots/search-dark.png) | ![系统外观](docs/screenshots/appearance-light.png) |

同一页在 Linux（Ubuntu 22.04，由 CI 渲染）上的样子，字号与间距依赖系统字体，排版与 Windows 一致：

![Linux 检索页](docs/screenshots/search-linux.png)

## 目录

- [平台支持](#平台支持)
- [获取与运行](#获取与运行)
- [工具列表](#工具列表)
- [快速上手](#快速上手)
- [目录结构](#目录结构)
- [开发](#开发)
- [许可](#许可)

## 平台支持

| 平台 | 检索 | 深浅色切换 | 验证状态 |
| --- | --- | --- | --- |
| Windows 10 / 11 | ✅ | ✅ | 已验证 |
| Windows 7 SP1 32 位 | ✅ | 不支持（该系统无全局深浅色） | 已验证：Hyper-V 真机全流程测试，需先装 [KB2533623](https://github.com/YaoZenO/YaoKit/releases/download/v0.1.1/Windows6.1-KB2533623-x86.msu) 与 KB2999226 |
| macOS 10.14+ | ✅ | ✅（改写 `AppleInterfaceStyle`） | v0.1.1 起由 CI 在 `macos-latest`（arm64）与 `macos-15-intel`（x64）上真实构建，冒烟启动通过；AppleInterfaceStyle 改写逻辑未在实机深度验证 |
| Linux（银河麒麟 / 中标麒麟 / UOS / Ubuntu） | ✅ | 不支持 | CI 在 Ubuntu 20.04 容器构建并冒烟启动；麒麟实机的双击 `.sh` 行为、系统中文字体名未验证 |

检索范围：文件名、文件夹名、文件正文三处同时匹配。选中目录后递归遍历所有层级子目录，
子文件夹本身也会进索引——只放了子文件夹、没有可读文档的目录，同样能按文件夹名搜到。

已知限制：扫描件 PDF 暂不支持 OCR，只提取文字层。

## 获取与运行

**方式一：下载发行版（推荐）**

到 [Releases](https://github.com/YaoZenO/YaoKit/releases/latest) 下载最新版，按系统选择：

| 系统 | 选哪个文件 |
| --- | --- |
| Windows 10 / 11 | `WindowsTools-Win10-11-0.1.1-setup.exe`（安装版）或 `WindowsTools-0.1.1-win10-11-portable.zip`（便携版，解压即用） |
| Windows 7 SP1 32 位 | `WindowsTools-Win7-0.1.1-setup.exe` 或 `WindowsTools-0.1.1-win7-portable.zip` |
| macOS（Apple Silicon） | `WindowsTools-0.1.1-macos-arm64.dmg` |
| macOS（Intel） | `WindowsTools-0.1.1-macos-x64.dmg` |
| Linux（Debian 系 / 银河麒麟 V10 / UOS） | `WindowsTools-0.1.1-linux-amd64.deb` 或 `WindowsTools-0.1.1-linux-portable.tar.gz` |

v0.1.1 的五类包是在改名之前构建的，文件名仍带旧品牌 `WindowsTools`；装出来的程序窗口标题和 exe 名同样是旧的。改名之后重新构建的包才会用 `YaoKit` 命名。

发行版已内置运行环境，不需要另装 Python。Linux 包基于 Ubuntu 20.04（glibc 2.31）构建，兼容麒麟 V10 / UOS 等较老发行版；更新的发行版可直接使用。macOS / Linux 包由 GitHub Actions 在真实系统上构建并通过启动冒烟测试。

**便携版怎么用**：下载 `.zip` 后**整个解压**到一个有写权限的目录，双击 `YaoKit.exe` 即可，不要只把 exe 拖出来（运行库在 `_internal\` 里，两者必须在一起），也不要在压缩软件里直接双击。包内自带 `使用说明.txt`；打不开时双击 `诊断.bat`，会生成 `诊断报告.txt`（含依赖版本、目录可写性、索引库位置），把这份文件发出来就能定位问题。索引库写在同目录的 `data\`，该目录不可写（例如放在 Program Files 或只读 U 盘）时自动改用用户数据目录。

每个便携包在打包脚本里都做过「解压 → 跑自检 → 跑界面自检」的往返验证，组件缺失会让打包直接失败，不会发出去。

**Windows 7 专用说明**：需要 SP1，并先装两个微软官方补丁，装完重启一次：KB2533623（缺它报「DLL load failed … 参数不正确」，Release 附件已提供 `Windows6.1-KB2533623-x86.msu`）、KB2999226（通用 C 运行库，缺它报缺少 `api-ms-win-crt-*.dll`）。Win7 只能用 32 位包，混用会报「不是有效的 Win32 应用程序」。

**方式二：从源码运行（所有平台）**

```
git clone https://github.com/YaoZenO/YaoKit.git
```

需要 Python 3.8 及以上。Windows 上没有 Python 的话，见 `file-search/docs/安装步骤-Windows.txt`（Win7 最后支持的版本是 3.8.10）；麒麟见 `file-search/docs/安装步骤-麒麟.txt`。三个依赖已放在 `file-search/lib/`，不用 `pip install`。

## 工具列表

| 工具 | 用途 | 位置 |
| --- | --- | --- |
| **file-search** 本地检索 | 按文件名、文件夹名、正文检索（Word / Excel / PPT / PDF / WPS / 纯文本），递归所有子目录 | `file-search/` |
| **theme-switcher** 深浅色切换 | 一键切换 Windows 浅色 / 深色，已并入工具箱的「系统外观」页，桌面快捷方式仍可用 | `theme-switcher/` |

## 快速上手

### 检索

Windows 双击 `file-search\启动检索.vbs`，Linux 双击 `file-search/启动检索.sh`。

窗口左边是导航栏：**文件检索 / 系统外观 / 设置**，点一下换页（`Ctrl+1/2/3` 同效）。导航栏左下角的太阳 / 月亮只切换本窗口的明暗，并且会被记住。它和系统深浅色是两件事。

首次使用：

1. 在文件检索页左栏点「添加文件夹」，选一个目录，程序会立刻建索引（含所有层级子目录）。
2. 以后点「更新索引」，只处理新增和改动过的文件，并清掉已删除的条目。
3. 搜索框输入关键词，回车出结果。结果表第一列标明类型：文件夹结果双击直接进入该文件夹，文件结果双击打开文件；选中后可预览片段。

命令行用法（需先 `cd file-search`）：

```
python ftsearch.py index D:\资料 E:\文档
python ftsearch.py search 论坛
python ftsearch.py stats
python ftsearch.py doctor         环境自检，打不开时先跑这个
```

索引库位置：便携版在同目录 `data\`，源码运行在 Windows `%LOCALAPPDATA%\YaoKit\index.db`、Linux `~/.local/share/YaoKit/index.db`。

遇到问题可运行环境自检：`file-search\体检.bat`（Linux 用 `体检.sh`），或 `python ftsearch.py doctor`。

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
YaoKit/
├─ file-search/               本地检索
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
├─ install/                   Inno Setup 安装脚本 + 绿色包打包校验脚本
├─ .github/workflows/         CI：macOS（双架构 dmg）/ Linux（deb + tar.gz）构建、冒烟测试并自动挂 Release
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
- 改了索引或检索逻辑，先跑 `python dev/test_search.py`（30 秒内跑完，不碰真实索引库）。
- 图标源文件是 `file-search/assets/svg/yaokit-icon-light.svg` 与 `yaokit-icon-dark.svg`，改完跑 `python dev/build_app_icons.py`，会重出两套各尺寸 PNG 和 `build/app.ico`。

打 Windows 发行版的完整流程：

```
.buildenv/Scripts/python.exe -m PyInstaller --noconfirm --distpath dist --workpath build/pyi build/yaokit.spec
.buildenv38/Scripts/python.exe -m PyInstaller --noconfirm --distpath dist-win7 --workpath build/pyi38 build/yaokit.spec
python install/package_portable.py --dist dist/YaoKit --variant win10-11
python install/package_portable.py --dist dist-win7/YaoKit --variant win7
tools/innosetup/ISCC.exe install/yaokit.iss
tools/innosetup/ISCC.exe install/yaokit-win7.iss
```

`package_portable.py` 会校验组件、内置使用说明与诊断脚本、跑一遍 doctor 与 selftest，
再把成品 zip 解到临时目录复跑一次；任何一步不过就中止，不会留下半成品包。

更多内容：

- [dev/README.md](dev/README.md)：开发工具的用法
- [dev/NOTES.md](dev/NOTES.md)：设计笔记，包括自绘圆角、图标栅格化、DWM 标题栏、ICO 的 BGRA 顺序等踩坑记录

## 许可

本项目以 [GPL-3.0](LICENSE) 发布。

`file-search/lib/` 内置了以下纯 Python 包，均为与 GPL-3.0 兼容的宽松许可证，各自遵循其原许可（许可文件在各自目录内，分发时请保留）：

| 包 | 版本 | 许可证 | 说明 |
| --- | --- | --- | --- |
| pypdf | 3.17.4 | BSD-3-Clause | 3.17 是最后支持 Python 3.8 的版本线 |
| xlrd | 2.0.1 | BSD | 读取 `.xls` |
| olefile | 0.47 | BSD | 解析 OLE2 |
| typing_extensions | 4.12.2 | PSF | pypdf 的依赖 |
