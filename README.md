# Enhanced Search for Word & WPS（Word / WPS 增强搜索插件）

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![CI](https://github.com/borisxxz/word-wps-enhanced-search/actions/workflows/ci.yml/badge.svg)](https://github.com/borisxxz/word-wps-enhanced-search/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/borisxxz/word-wps-enhanced-search?color=2563eb)](https://github.com/borisxxz/word-wps-enhanced-search/releases/latest)
[![Platform](https://img.shields.io/badge/Host-Word%20%7C%20WPS%20(x64)-2563eb.svg)](#安装与使用--quick-install)
[![Core](https://img.shields.io/badge/Core-Rust%20%2B%20WinForms%20(Zero%20Browser)-orange.svg)](#技术架构--architecture)

一款免费开源、免登录、**零浏览器内核（无 WebView2 / Electron）** 的 **Microsoft Word & WPS 文字** 高性能增强搜索、正则替换与批量清洗插件。

A fast, free, open-source, **zero-browser (Rust native core + WinForms)** add-in that brings full Regex, Chinese office macros, Boolean/NEAR proximity search, SC/TC fuzzy matching, format-aware filtering, and multi-rule batch cleaning to **Microsoft Word** and **WPS Office**.

---

## 界面预览 / Screenshots

下图包含 x64 安装向导和已发布版本的面板。Windows 原生面板和 WPS JS 面板均使用固定搜索操作栏，滚动筛选条件时仍能搜索、高亮和清除高亮。标签支持左右方向键切换。WPS JS 命中列表支持上下方向键、Home / End 移动焦点，按 Enter 或空格定位。

Windows 面板较矮时，语言切换会移到状态栏。批量清洗、提取标注和正则语法页可上下滚动，给编辑框与预览留出空间。窄窗中，快捷宏改为两列，搜索选项和格式字段会换行。部分按钮使用短标签，屏幕阅读器仍可读出完整操作名。结果区放不下完整提示时会保留关键操作，悬停可查看完整说明。

WPS JS 面板首次打开时会按宿主窗口宽度和 DPI 调整大小。拖动分隔线后，收起再展开同一面板会保留手调宽度。若查找框旁出现“点击输入”，请先点击提示或查找框再打字。两端滚动筛选条件后，按 `Ctrl+F` 或 `Ctrl+H` 可把查找框或替换框带回视野。

| 搜索替换（正则 + 中文宏 + 7 色高亮） | 批量多规则清洗 & 具体命中预演 |
| :---: | :---: |
| ![搜索替换主面板](docs/screenshots/01-search-replace.png) | ![批量清洗面板](docs/screenshots/02-batch-clean.png) |

| 内置 67 条正则语法与复合实战速查表 | Windows 安装向导（仅 x64） |
| :---: | :---: |
| ![正则语法速查表](docs/screenshots/03-regex-reference.png) | ![Windows GUI 安装向导](docs/screenshots/04-setup-wizard.png) |

---

## 安装与使用 / Quick Install

[v1.3.1 版本说明与升级注意事项](docs/releases/v1.3.1.md)涵盖逐处替换、输入法和窗口焦点修复。使用 v1.3.0 时，按住回车可能连续替换或删除多处内容。建议升级，升级前请逐次点击替换按钮。

### Windows 的 Word 与 WPS 文字

**仅支持 x64 Windows 上的 x64 版 Microsoft Word 或 WPS 文字。** 请在 Word 或 WPS 的“关于”页面核对应用位数。即使 Windows 是 64 位，32 位应用也无法使用本版插件。请先换用 x64 版应用。

向导检测到 32 位应用时会禁用对应选项。一个应用是 x64、另一个是 32 位时，只能为 x64 应用启用插件。仅检测到不兼容的应用时不能安装或升级，已有安装仍可卸载。两个应用都未检测到时，可以为之后安装的 x64 版预注册。

1. 在 [GitHub Releases](https://github.com/borisxxz/word-wps-enhanced-search/releases/latest) 或 [CNB Releases](https://cnb.cool/boris007/word-wps-enhanced-search/-/releases) 选择版本，下载 `WordEnhancedSearch-Setup-v1.3.1.exe` 和同一版本的 `SHA256SUMS.txt`。安装器未签名，请核对来源和 SHA-256 后再安装。
2. 保存文档并退出 Word 与 WPS。安装向导按当前用户注册，建议使用默认位置或单独的空目录。勾选 WPS 时会共用 Word 加载项注册并把本插件标识加入 WPS 的两处 `AddinsWL`。只使用 Word 时可以取消 WPS。
3. 重开选中的宿主，检查功能区的「增强搜索 / Enhanced Search」。若未出现，先核对该插件的加载状态和组织策略，见下方常见问题。
4. 使用本版安装器在原目录升级。默认保留自动加载状态、收藏、清洗方案及是否显示卸载入口等选择。需要换目录时，先按下方说明安全卸载。

旧版安装成功后，如果 Word 提示找不到文件，尤其是安装路径含中文、空格、`#` 或 `%` 时，请退出宿主并用本版在原目录重新安装，以修复加载路径。升级会保留已禁用的状态，重开宿主后请检查加载项列表。若向导提示有两个可能的安装目录，先备份并核对原位置，保留两处文件。

> **使用 v1.2.0 的用户请先检查安装目录。** 旧版卸载可能递归删除整个目录及其中的其他文件。如果安装目录混有文档或其他程序，先把重要文件备份到目录外。不要直接运行旧卸载程序。在 x64 Windows 上用本版向导确认原安装目录，可选择“卸载插件”。如需继续使用，请先确认应用为 x64 版，再在原位置升级。

### macOS / Linux 的 WPS 文字

使用支持本地 JSAPI 的 64 位 WPS 文字。选择 `WordEnhancedSearch-WPS-JS-v<版本>.zip`，或从源码构建 `dist/wps-js`。参照 [WPS JS 安装指南](WPS-JS.md)核对文件。准备 Bash 和 Python 3，退出 WPS，再从项目或解压包的根目录运行以下命令。

```bash
bash installers/install-wps-js.sh
# 如需卸载，退出 WPS 后执行
# bash installers/uninstall-wps-js.sh
```

保留安装时的包，卸载会据此核对文件。重复安装修复缺失文件，保留已停用的注册状态。若 `publish.xml` 损坏，脚本会停止。先备份并修复该配置，避免覆盖其他插件的记录。

---

## 核心功能 / Key Features

### 1. 四种搜索模式（Rust `fancy-regex` 原生引擎）
- **正则 + 中文办公宏 (`Regex + Macros`)**：完整支持环视（`(?=...)`、`(?<=...)`）、`\K`、非贪婪匹配、捕获组与反向引用，并内置 10 个一键中文办公快捷宏：
  `\zh`（中文字符）、`\punc`（中英标点）、`\date`（日期）、`\phone`（手机号）、`\email`（邮箱）、`\money`（金额）、`\bracket`（中英括号）、`\num`（数字）、`\url`（网址）、`\clause`（第X条/章/款）。
- **布尔 / 邻近检索 (`Boolean / NEAR`)**：支持 `AND` / `OR` / `NOT`、括号分组、短语引号及 `NEAR/N` 词距共现检索（如 `"甲方" NEAR/15 "违约金"`）。
- **宽松 / 模糊模式 (`Fuzzy / SC-TC`)**：支持 `*`/`?` 通配、忽略全半角、忽略标点空格、简繁同搜与拼写容错（Levenshtein 1–2 字符），全部匹配偏移精确映射回 Word UTF-16 Range。
- **仅按格式查找 (`Format-Only`)**：无需输入关键字，按加粗、斜体、下划线、字体颜色、高亮色、字号区间、字体名或段落样式联合检索。

### 2. 原位保格式替换、7 色高亮与批量清洗
- **逐处替换**会自动选中下一处，替换内容留空会删除当前命中。从 v1.3.1 起，在替换框或“替换选中并下一处”按钮上按住回车只改一处，松开再按才改下一处。
- **中文输入法**建议用空格或数字选词，核对上屏内容，再按回车搜索或替换。v1.3.1 增加了以下按键保护。
  - 在搜索面板按住回车时，即使焦点移到另一个按钮或结果行，连发的回车也不会触发该操作。松开再按一次即可执行。要修改多处，请逐次按键。
  - Windows 原生面板收到输入法组字通知时，确认候选词的回车不会执行搜索或替换，取消候选词的 Esc 也不会清除临时高亮。松开后再按一次才执行面板操作。在查找框中，Shift+Enter 换行，Ctrl+Enter 搜索。
  - 部分 WPS JS 窗格收不到输入法用掉的松键消息。出现“请松开回车，再按一次”时，请先核对框中的文字，尤其是取消候选词或移动焦点之后。也可直接点击相应按钮。
- **增强替换语法**：支持 `$0`、`$1`、`$U1`（大写）、`$L1`（小写）、`$i`（递增序号）、`$h(0)`（全角转半角）、`$y2z(0)`（英文标点转中文）、`$c2n(0)`（中文数字转阿拉伯数字）。
- **原位保格式替换 & 单步撤销**：采用倒序子 Range 替换保留原有字体格式，批量操作包裹在单步 `Ctrl+Z` 撤销记录中。
- **7 色高亮与标注**。可选黄、绿、青、粉、蓝、灰、红。支持高亮全部、清除临时高亮，也可以给命中结果永久高亮、加粗、标色、加批注，或导出 TXT 和 CSV。
- **批量多规则清洗方案**：支持多规则按序执行、JSON 导入导出，点击 **「预演命中」** 可直接列出具体命中片段与替换前后对照（`原文本 -> 替换后`），双击即可在文档中精准跳转。

### 3. 内置 67 条正则语法速查表 & 情境式指引
- 独立 **「正则语法 / Regex Ref」** 标签页（也可从 Ribbon 顶部一键打开），按类别整理 **67 条** 语法规则与 **10 条复合实战配方**（例如“以指定词开头到指定字/行尾”、“提取括号内容不带括号”、“匹配未后跟某词”等），支持实时筛选、双击一键插入表达式。
- 各功能区域旁内嵌就近 `?` 指南按钮，点击即看当前功能的使用要点与示例；界面支持 **中文 / English** 一键完整切换。

---

## 技术架构 / Architecture

| 层级 | 技术栈 | 说明 |
|---|---|---|
| 核心搜索引擎 | Rust (`rust-core/`, `fancy-regex`) | 编译为原生 `enhanced_search_core.dll`，零 GC、毫秒级扫描、完整 UTF-16 偏移映射 |
| Windows 宿主插件 | C# / .NET Framework 4.x WinForms COM (`win-com/`) | 零 WebView2 进程、带透明通道的 Ribbon 图标、490 DIP 自适应停靠任务窗格 |
| macOS / Linux | 零框架原生 JS + WPS JSAPI (`wps-js/`, `core/`) | 与 Windows 版功能同步的纯前端离线加载项 |
| Windows 安装程序 | 单文件自解压 GUI 向导 (`installers/gui-setup/`) | Per-Monitor V2 DPI、自动检测宿主、幂等 `AddinsWL` 写入、标准 Windows 卸载注册 |

---

## 从源码构建与测试 / Build from Source

继续开发请先读[项目交接](项目交接.md)。其中列出了从全新克隆开始的构建、测试、正式附件核验和后续发布注意事项。

### 前置依赖（Windows）

- x64 Windows、Rust MSVC 工具链、`x86_64-pc-windows-msvc` 目标、x64 C++ 链接工具和 Windows SDK。
- x64 版 Windows PowerShell 5.1、.NET Framework 4.x 及其 `csc.exe`。C# 部分直接使用命令行编译器。
- JavaScript 回归使用 Node.js 22。浏览器测试还需要 Playwright 和 Edge。

### 一次构建完整本地候选包

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build-release.ps1
```

脚本读取 [ProductInfo.cs](win-com/ProductInfo.cs)，以静态 CRT 选项编译 x64 Rust 核心，运行原生接口测试并构建安装器、WPS JS 离线包和验收包。解压两份 ZIP 后会核对来源、哈希、架构和程序版本，并在临时用户目录和隔离注册表中测试安装、升级和卸载。此命令不发布，也不在日常配置中安装插件。

默认输出为 `dist\release-v1.3.1`。目录已存在时，用 `-OutputDirectory` 指向尚不存在的新目录。传入 `-Version` 只会校验版本是否与源码一致。原生核心的 Cargo 版本和 WPS JS 注册标识独立维护。

`build-release.ps1`、`tests/build-acceptance.ps1` 和 `tests/release-smoke.ps1` 的相对路径参数均以仓库根目录为准。需要在其他位置读写时也可直接传入绝对路径。

若默认工具链缺少 x64 MSVC 目标，可用 `rustup toolchain list` 查看已有工具链。给上面的命令添加 `-RustToolchain` 和对应名称即可仅对这次编译指定工具链，无需切换全局默认版本。

| 位置 | 内容 |
| --- | --- |
| 输出目录 | Windows 安装 EXE、WPS JS 安装 ZIP、版本说明、`SHA256SUMS.txt` |
| 输出目录中的 `qa` | 对应版本的完整验收 ZIP 和独立的 `SHA256SUMS.txt` |

保留同次构建的源码和 `dist` 时，可用下列命令复核现有产物。验收包可按 [ACCEPTANCE.md](ACCEPTANCE.md) 在另一台机器独立复跑。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\release-smoke.ps1 -Directory .\dist\release-v1.3.1
```

### 编译插件与单文件 GUI 安装包
```powershell
# 1. 编译 x64 Rust 核心和 COM 插件，准备 WPS JSAPI 产物
powershell -ExecutionPolicy Bypass -File .\build.ps1

# 2. 验证 x64 原生 FFI 加载
powershell -ExecutionPolicy Bypass -File .\tests\native-arch-smoke.ps1

# 3. 打包单文件图形化安装包（输出到 dist 目录）
powershell -ExecutionPolicy Bypass -File .\installers\gui-setup\build-installer.ps1 -SkipCoreBuild
```

### 静默安装和卸载

以下参数会实际改动运行用户的配置。先核对安装包版本和校验值。静默首次安装默认注册 Word 和 WPS 并创建应用列表入口。安装器会跳过检测到的不兼容应用，所选应用均不兼容时会在写入前停止。需要指定应用时请用向导。升级时建议省略 `--dir` 沿用已注册的路径。进程退出码 0 表示成功，1 表示操作失败。

| 用途 | 传给安装程序的参数 |
| --- | --- |
| 安装或原目录升级 | `--silent` |
| 首次安装到指定目录 | `--silent --dir="D:\Tools\WordEnhancedSearch"` |
| 卸载并保留数据 | `--uninstall --silent` |
| 卸载并清除本插件的本地设置、收藏、方案、历史和日志 | `--uninstall --silent --purge` |

### 搜索结果与文档切换

在 Windows 版中，Word 的独立窗口各有一个面板，WPS 同一窗口内的文档标签共用一个面板。切换标签后，点击功能区的“增强搜索面板”可收起或展开原面板。重新展开时可带入当前选区。切换文档后请重新搜索。

修改查找表达式、范围或格式条件后，请重新搜索再替换。执行新的搜索、批量预演或清洗会重新读取段落，先前的命中不再用于跳转或写入。若某处原文已改动，插件会跳过该位置，保留同段内其他仍然有效的结果。

普通搜索可以定位内容控件内的文字。遇到锁定内容时，替换、高亮和标注会跳过受限位置，继续处理可编辑的命中。批量清洗的报告按规则列出替换和跳过次数，同一位置可能在多条规则中分别计数。如果文档整体受保护，插件会停止写入。

批量清洗期间切换文档会中止后续规则。前面已完成的替换会保留，必要时请切回原文档检查并撤销。WPS 无法显示确认框时会取消需要确认的批量修改。

开发版切换中英文时会保留正在编辑的方案名、清洗规则和已完成的预演。两种语言的内置示例都把英文圆括号转换为全角圆括号。已有方案沿用保存的规则。

在“搜索替换”页按 `Esc`，只恢复当前文档的临时高亮。下拉菜单或帮助框打开时，先按一次 `Esc` 关闭它。切窗后可回到原文档再清除。

临时标黄后，如果你手动将整处命中或其中几个字改成红色，清除时会保留红色，只恢复其余仍然标黄的部分。手工标注与临时颜色相同时无法区分，建议先清除，再标注。

**另存为后请重新搜索。** 如果另存时还带着临时高亮，请保持这份文档和面板打开，清除高亮、核对颜色后再保存一次。清除只修改当前打开的文档，已经写到磁盘的其他副本不会随之更新。

“永久高亮”使用旁边选择的颜色。执行前，插件会先恢复当前文档中临时高亮的原色。再按 `Esc` 不会撤销永久标注。替换和清洗也会先完成颜色恢复。在支持自定义撤销组的宿主中，按一次 `Ctrl+Z` 可撤销整批文字修改，不会把刚清掉的临时颜色带回来。

若面板提示“重试清除高亮”，请保持原文档和面板打开。等宿主恢复响应或内容可编辑后，再按 `Esc` 或点击清除高亮按钮。插件只重试尚未确认恢复的部分。在恢复完成前，需要先清除临时高亮的操作会中止。**确认原色恢复后再保存、关闭文档。** 关闭文档不会自动恢复原色，重新打开后也无法用上次的记录清除。

### 离线验收包

完成 x64 构建后，运行 `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\build-acceptance.ps1` 生成 `dist\EnhancedSearch-acceptance.zip`。加 `-SetupPath` 指定本次构建的 `dist` 下的安装 EXE，即可包含安装器验收。用 `-OutputPath` 指定新 ZIP 路径，旧包不会被覆盖。

按[验收说明](ACCEPTANCE.md)解压到新目录。`-Check Offline` 校验文件、原生架构、偏好和布局。完整包的 `-Check Installer` 与 `-Check Wizard` 在隔离注册表和临时目录中运行，无需安装到日常配置。`Installer` 从临时安装目录经 CLR 类工厂加载两个 COM 类，另用回调模拟启动。正式安装后的自动加载在独立 Windows 测试用户中验收。

`-Check Displays` 只测量屏幕，`-Check WordScreens` 让真实 Word 的测试窗口在两块屏幕之间往返。两者加 `-RequireMixedDpi` 时要求选到不同 DPI 的双屏，否则停止。两项都保留原系统缩放。脚本客户端位数、真实宿主位数、操作系统路径模拟和浏览器检查应分开记录。

### WPS JSAPI 高亮与标注验收（开发版）

在临时文档输入 `cat cat`，搜索 `cat`，再把第一处改成 `dog`。临时高亮和批量标注应只作用于第二处，清除临时高亮应恢复第二处原有颜色。若两处都改动，临时高亮应显示 0 处。原高亮颜色混合或无法读取时会跳过临时高亮，防止清除时覆盖原格式。建议编辑文档后重新搜索。

Node 测试和 Windows x64 冒烟测试使用合成文档核对切换、定位及替换行为。离线 Edge 测试还会加载 WPS JS 适配器，在深浅主题下核对键盘替换、Esc 恢复、取消清洗和中途切窗。

在支持 `DocID` 的 WPS JSAPI 实机中，使用隔离的测试配置，只打开一份可丢弃的空白文档。在增强搜索任务窗格的开发者控制台载入 [live-wps-jsapi.js](tests/live-wps-jsapi.js)。先运行 `runWpsRangeSmoke()`，再运行 `runWpsHighlightSmoke()`。前者返回 5 项，覆盖切窗、旧结果、混色、选区和六类页眉页脚。后者返回 12 项，覆盖整处和局部手工改色、受保护或锁定的内容、恢复重试、永久标注和批量撤销。每次只操作自己新建的两份文档，结束后应只剩初始文档。脚本放在验收包内，不装入用户插件。

### Word / WPS 实机范围验收

构建后，用 Windows PowerShell 5.1 单独运行 `tests/live-range-smoke.ps1`。脚本直接加载 `dist\win-com` 下的插件和 Rust 核心，无需安装或注册加载项。它会核对新建的隐藏宿主进程，在两个临时目录打开同名的合成文档，结束时关闭测试文档并删除临时文件。若无法确认新实例，脚本会停止。

脚本搜索 `😀甲方+甲方。`，把第二个“甲方”改为“丙方”，再用旧结果替换。预期跳过第二处，保留第一处。其他检查覆盖同路径重新打开、另存后恢复原色、整处与单字手工改色、混色保护、跨文档高亮恢复、跨段选区、首页和奇偶页的六种页眉页脚，以及批量切窗后保留首条规则且不写入第二份文档。 另在锁住第一处的合成文档中，验证第二处仍能替换和标注、原色不丢失，多条规则的文字修改可一起撤销。

### Windows Word 与 WPS 停靠面板验收

构建后可先运行 [独立布局检查](tests/pane-layout-smoke.ps1)。脚本切换七组窗口尺寸，宽度为 240 至 640 DIP，高度为 300 至 720 DIP，检查中英文按钮、焦点、编辑区、预览以及空列表和 60 行列表。它还会展开全部筛选条件，在六组尺寸间切换，核对选项、输入值和键盘操作，检查未命中提示与错误信息是否保留。矮窗聚焦查找框时保留两行输入空间和正则表、快捷宏按钮，缩短的快捷键说明可悬停查看。

直接运行布局检查会加载已构建的 DLL，在当前桌面的屏幕外测试焦点。日常开发建议用下方的 `-HostApp Layout` 命令。它从源码编译临时副本，在独立桌面模拟不同缩放和主题，退出时清理临时目录。两种方式均无需启动 Office 或注册加载项。各轮建议依次运行。

[批量布局检查](tests/pane-scale-matrix.ps1) 在 x64 Windows 上用 x64 进程检查两种配色和五档缩放，共 10 轮。每轮还在同一面板中让可用空间按 100% 至 200% 往返变化，检查查询、筛选和键盘焦点。可用 `-Theme Dark` 或 `-ScalePercent 200` 缩小范围。此项仅覆盖 WinForms 控件，真实宿主另测。

已安装 Microsoft Edge 和 Playwright 时，运行 `node tests/taskpane-smoke.cjs` 可在离线模拟文档上验证 WPS JS 面板。

在允许加载本地 COM 插件的隔离测试配置中，用 x64 版 Windows PowerShell 5.1 运行 [live-office-pane.ps1](tests/live-office-pane.ps1)。需要图形桌面。脚本在独立桌面启动新进程，单独编译插件副本并隔离插件配置和日志。它在当前用户下临时注册随机 COM 标识和 Word 加载项键，禁用自动加载，只连接测试实例。原有 [Word 命令](tests/live-word-pane.ps1) 仍可用。

WPS 测试还需明确指定 `-AllowTemporaryWpsEntry`。独立桌面仍共享当前用户的注册表。脚本只在已有的 `HKCU\Software\Kingsoft\Office\WPS\AddinsWL` 下添加本次测试标识，拒绝覆盖既有项。正常返回和捕获异常时都会清理并核对，请让脚本自行退出。此测试适用于提供中文功能区和多标签窗口的 Windows WPS，未覆盖正式插件安装和自动加载。

两种宿主都从真实功能区打开面板。脚本先选中文末的“甲方”，检查查询框自动聚焦并全选，按回车定位文首，再按向下键定位文末并核对窗口滚动。随后检查查询框、结果列表和下拉菜单的 Esc，核对两份文档的高亮提示、实际颜色及正文是否保持原样。WPS 还会验证上一标签的搜索结果不能高亮新文档中相同位置的同词，并在关闭初始文档后继续使用原面板。

默认跟随系统设置。测试副本可用 `-Theme Light` 或 `-Theme Dark` 指定配色，`-ScalePercent` 支持 100、125、150、175、200，同时模拟布局尺寸和字体像素大小。日志另列窗口实际 DPI。模拟不会更改系统缩放。宿主测试不切换用户桌面，按键只发送给已核对进程和焦点的测试控件。

双屏扩展模式可给 Word 测试加 `-CrossScreen`。脚本在独立桌面移动首个测试窗口，依次经过主屏、副屏、主屏，记录窗口与停靠控件的实际位置和 DPI，检查焦点、查询、选区、上下键定位和原色，再恢复窗口位置。两块屏幕的可用区域均须至少为 1000×680。验证不同系统缩放之间的切换时，请在已配置不同缩放的设备上省略 `-ScalePercent`，按日志中实际 DPI 判断覆盖范围。

```powershell
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\pane-scale-matrix.ps1
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-word-pane.ps1 -CrossScreen -TraceStartup
```

排查首次启动时，可为 `live-word-pane.ps1` 或 `live-office-pane.ps1` 加上 `-TraceStartup`。仅测试副本记录从功能区回调到创建窗格、读取首选项和查询框聚焦的时间，以及列表上下键、焦点行与选中行，不记录文档或查询内容。驱动报告的请求耗时还包含查找功能区按钮的时间。若宿主暂时不能接收焦点，面板会在消息循环恢复时检查，五秒后放弃。换文档、移动选区、切页、隐藏面板或移焦会取消待处理的请求。

### 运行测试
```powershell
cargo test --locked --manifest-path rust-core/Cargo.toml
node --test tests/search-engine.test.js
node tests/taskpane-smoke.cjs
powershell -ExecutionPolicy Bypass -File .\tests\native-arch-smoke.ps1
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\pane-layout-smoke.ps1
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-office-pane.ps1 -HostApp Layout -Theme Dark -ScalePercent 200
# 以下检查分别启动真实宿主
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-range-smoke.ps1 -HostApp Word
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-range-smoke.ps1 -HostApp WPS
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-word-pane.ps1
# 仅在允许临时添加单个 WPS 加载许可项的测试环境执行
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-office-pane.ps1 -HostApp WPS -AllowTemporaryWpsEntry
# 以下两项安装集成检查依赖已注册的正式插件，请在独立测试环境执行
powershell -ExecutionPolicy Bypass -File .\tests\live-com-smoke.ps1 -HostApp Word
powershell -ExecutionPolicy Bypass -File .\tests\live-com-smoke.ps1 -HostApp WPS
```

---

## 常见问题 / FAQ

<details>
<summary><b>1. 双击安装包时 Windows 弹出“Windows 已保护你的电脑（SmartScreen）”怎么办？</b></summary>

本项目的本地构建没有代码签名。先检查下载来源和组织策略，用 PowerShell 的 `Get-FileHash -Algorithm SHA256 -LiteralPath <安装包路径>` 与可信渠道提供的同版本校验值比对。来源不明或校验不符时停止安装。也可以审阅源码后自行构建。
</details>

<details>
<summary><b>2. WPS 文字安装后顶部没有出现「增强搜索」选项卡？</b></summary>

1. 保存文档，退出 WPS 后重新打开。
2. 确认向导勾选了 WPS，核对加载项列表中「增强搜索」的状态。无需为此放开所有第三方插件。若组织策略限制了加载，请联系管理员。
3. 确认 WPS 文字本身是 x64 版，且安装目录中有 `native\x64\enhanced_search_core.dll`。
</details>

<details>
<summary><b>3. Word 中插件偶发未加载或被自动禁用怎么办？</b></summary>

在 Word 的「文件 → 选项 → 加载项」中查看「COM 加载项」和「禁用项目」。当前构建升级时保留已有 `LoadBehavior`，不清除崩溃记录，也不添加强制加载例外。若宿主因崩溃停用插件，先排查原因，再决定是否重新启用。组织策略请交由管理员处理。
</details>

<details>
<summary><b>4. 没学过正则，常用高频表达式怎么快速上手？</b></summary>

打开插件第 4 个标签页 **「正则语法 / Regex Ref」**（或点击顶部功能区 **「正则语法表」**），内置 **67 条** 分类规则与 **10 条复合实战配方**。双击任意一行即可插入查找框。
- **行首指定词到指定字结尾**：`^开头词[^\r\n结尾字]*结尾字`
- **行首指定词到整行结束**：`^开头词[^\r\n]*`
- **提取中文括号内文本（不含括号）**：`(?<=（)[^）]+(?=）)`
- **匹配金额 / 日期 / 条款**：直接使用快捷宏 `\money`、`\date`、`\clause`
</details>

<details>
<summary><b>5. 如何彻底卸载？会不会影响其他已装插件？</b></summary>

先确认使用带有文件清单修复的版本。若使用旧版，请先看安装说明中的混用目录风险。当前构建可从 Windows「已安装的应用」、安装目录中的 `Uninstall.exe` 或安装向导卸载。卸载只移除登记的插件文件和本插件的注册项，保留经修改的文件和其他插件的加载许可。原位升级时，已修改的同名文件会留在带 `.setup-*` 后缀的备份中。默认保留设置和日志，选中清理数据后才删除指定数据文件。
</details>

<details>
<summary><b>6. 维护者说明：如何开启 GitHub 打标签后自动镜像发版到 CNB？</b></summary>

[发布工作流](.github/workflows/release.yml)使用本地打包脚本。版本号取自 [ProductInfo.cs](win-com/ProductInfo.cs)，发布说明位于 `docs/releases/v<版本>.md`。推送与源码匹配的版本标签，或手动选择已有版本标签，会触发发布。Windows 安装器、WPS JS 离线包、说明与校验文件会一起发布。验收包保留在 `qa` 下，未列入公开附件。

需要镜像时，在 GitHub 仓库的 Actions secrets 中配置仅用于目标仓库的 `CNB_TOKEN`，并按需设置 `CNB_REPO`。镜像步骤会先核对附件，再同步提交、标签和同一批文件。未配置令牌时跳过镜像。
</details>

---

## 开源协议 / License

本项目采用 [MIT License](LICENSE) 开源。
