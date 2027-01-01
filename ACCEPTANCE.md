# 增强搜索验收包

本文件与 `dist`、`tests` 在同一层。将整个 ZIP 解压到新目录，在该目录运行命令。仓库里运行时先完成双架构构建。验收包已带 DLL 和 WPS 离线插件，不附 Office、Python、Node 或浏览器。

### Windows 离线验收

使用有图形桌面的 Windows PowerShell 5.1。下面的命令不启动 Office，也不会把插件安装到当前用户。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Inventory
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Offline
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Layout
```

- `Inventory` 只读查看当前注册表视图中可用的宿主、版本和可执行文件架构。另一视图的注册可能不同。
- `Offline` 校验包内文件、运行 Rust 接口和文档切换测试，再用独立桌面检查深色 200% 的 WinForms 布局。64 位系统运行 x86 和 x64，32 位系统只运行 x86。原生接口和范围测试把插件诊断日志写入临时测试目录，结束后删除。
- `Layout` 在可用架构上依次运行两种配色和五档模拟缩放。64 位 Windows 共 20 轮。实际窗口 DPI 另列。系统缩放不会改变。

### 真实 32 位 Word 或 Windows WPS

在独立测试用户中先关闭其他 Office 实例，使用尚未安装正式插件的配置。测试会创建合成文档。范围测试要求新建隐藏进程，停靠面板测试会在独立桌面临时注册随机 COM 标识和 Word 加载项，关闭时删除。宿主与测试脚本均需能使用当前语言版本的功能区。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Word32
```

若有两块工作区至少 1000×680 的扩展屏，可加 `-CrossScreen`。检查往返后两处选区、查询、列表焦点、正文、颜色和窗口位置。真实不同缩放的验收须在已配置不同 DPI 的设备上完成，核对每屏日志里框架、查询框和列表的 DPI。

仅在独立测试用户明确允许新增并清理一个随机 WPS 加载许可项时，才执行下一条。独立桌面与当前用户共用 AddinsWL。脚本不会启用所有第三方插件。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check WPS32 -AllowTemporaryWpsEntry
```

两条命令都会自动进入 32 位 PowerShell，先校验宿主 PE 架构，再核对新建进程。只装有 x64 宿主时应停止，不能登记为通过。成功时应同时看到文档范围、双文档定位、独立高亮及清理通过的记录。若仅测试范围，可单独使用下列命令。将 `Word` 换成 `WPS` 可测试 WPS，无需修改 AddinsWL。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-range-smoke.ps1 -HostApp Word
```

### macOS 与 Linux 的 WPS 文字

先用 Python 3 和 Bash 在临时用户目录验证安装脚本。脚本会核对 `publish.xml`、重复注册、文件修复、卸载和其他插件保留情况。只模拟另一操作系统的路径，不会启动 WPS。可在 macOS、Linux 或 WSL 中执行。

```bash
python3 tests/wps-profile-smoke.py
```

实际 macOS 宿主需要另外验收。请用允许安装和移除测试插件的独立配置，确认没有既有增强搜索副本。

1. 退出 WPS 后运行 `bash installers/install-wps-js.sh`。启动 WPS 文字，只开一份空白的临时文档，打开增强搜索面板。
2. 记录 macOS 及 WPS 版本、处理器架构、屏幕缩放、面板初始宽度和重开后宽度。分别检查中英文窄窗。检查 ⌘F 与 ⌘H 到达面板时的焦点行为。若被系统或宿主截获，单列结果。
3. 在该任务窗格的开发者控制台载入 `tests/live-wps-jsapi.js` 后执行 `runWpsRangeSmoke()`。只在隔离配置使用。它新建两份测试文档，检查同词定位、跨文档保护、选区、批量操作、页眉页脚与原色恢复，最后应只剩原空白文档。保存返回的通过项或第一条错误。无法使用控制台时请保留待测标记。
4. 清除临时高亮。退出 WPS 后运行 `bash installers/uninstall-wps-js.sh`，重开 WPS 确认测试插件已移除。

### 可选浏览器回归

有 Node.js 22、Playwright 和 Edge 时，可执行以下离线回归。若 Playwright 不在默认模块路径，设置 `PW_LIB` 指向已安装的 Playwright 模块。浏览器检查 Meta 键事件及模拟文档，真实宿主是否分发快捷键仍需实测。

```sh
node --test tests/search-engine.test.js
node tests/taskpane-smoke.cjs --packaged-wps
```

### 留存结果

记录包的 SHA-256、操作系统、WPS 或 Word 版本和位数、测试进程位数、实测 DPI 与模拟缩放、命令、退出码、首条错误及清理结果。可把命令输出重定向到本地文本文件。包内 `ACCEPTANCE.sha256` 用于检查解压文件是否一致。请使用另行提供的整包校验值校对下载文件。没有相应设备或权限的项目应记为待测。
