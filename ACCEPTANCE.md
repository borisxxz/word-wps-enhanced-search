# 增强搜索验收包

本文件与 `dist`、`tests` 在同一层。若使用完整候选包，先进入 `qa`，用同目录的 `SHA256SUMS.txt` 核对 `WordEnhancedSearch-Acceptance-v<版本>.zip`。将整个 ZIP 解压到新目录，在该目录运行命令。仓库里运行时先完成双架构构建。验收包已带 DLL 和 WPS 离线插件，不附 Office、Python、Node 或浏览器。

### Windows 离线验收

使用有图形桌面的 Windows PowerShell 5.1。下面的命令不启动 Office，也不会把插件安装到当前用户。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Inventory
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Offline
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Layout
```

- `Inventory` 只读查看当前注册表视图中可用的宿主、版本和可执行文件架构。另一视图的注册可能不同。
- `Offline` 校验包内文件、运行 Rust 接口和文档切换测试，再用独立桌面检查深色 200% 的 WinForms 布局。64 位系统运行 x86 和 x64，32 位系统只运行 x86。原生接口、适配器和范围测试把插件诊断日志写入临时测试目录，结束后删除。
- `Layout` 在可用架构上依次运行两种配色和五档模拟缩放。64 位 Windows 共 20 轮。实际窗口 DPI 另列。系统缩放不会改变。

### Windows 安装、升级、卸载与偏好

带有 `dist\WordEnhancedSearch-Setup-v*.exe` 的完整验收包支持以下两项。只带 DLL 的包需先用匹配构建和 `tests\build-acceptance.ps1 -SetupPath` 重新打包。直接向已有包添加文件会触发清单检查。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Installer
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Wizard
```

- `Installer` 在测试进程中把 HKCU 映射到本次随机创建的测试键，核对注册表视图后再加载安装器。文件、偏好和日志使用临时目录。覆盖新装、模拟旧版、覆盖升级、占用与回滚、自卸载、保留其他文件和按需清理。也会用隔离键验证开发注册脚本，并在临时 APPDATA 下测试 Windows WPS JS 配置。测试结束会撤销映射并删除测试键。
- `Wizard` 需要图形桌面，使用相同的隔离机制。它在独立桌面运行中英文向导，实际操作安装、重开、卸载和完成页。需要留图时可另行执行 `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\installer-lifecycle.ps1 -Wizard -SnapshotDirectory ..\wizard-results`，使用尚不存在的目录。截图将安装路径替换为示例目录。
- `Offline` 和 `Layout` 的 200% 深色用例还会检查双面板偏好、收藏和方案、关闭再打开、损坏配置与写入锁。浏览器回归另测 JS 草稿、跨窗保存冲突和键盘定位。

### 正式安装后自动加载

以下操作会修改当前用户的注册表、安装目录和 WPS 加载许可。仅在允许正式安装的独立 Windows 测试用户中进行。不要在日常配置中执行。先核对整包哈希，确认没有同名安装和其他 Office 窗口，使用与宿主位数相同的 Windows PowerShell 5.1。若测试老版本，使用专用空目录，避免用旧卸载器删除混用目录。

1. 从解压后的 `dist` 启动向导。首次测试选择 Word、WPS 和应用列表入口，记录安装位置和应用列表版本号。也可在旧版原目录直接升级。退出向导后重开确认原目录和选择。
2. 依次运行下列命令中与已选宿主对应的检查。脚本核对注册路径、DLL 哈希和宿主位数，创建新的隐藏实例，等待已连接的加载项，检查功能区、图片、面板、实际文档搜索和恢复。若没有自动连接则失败。记录并调查结果，不要强制连接或放开全局信任。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check InstalledWord
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check InstalledWPS
```

3. 在可见的真实宿主中打开合成文档，检查首次点击、首键和焦点，保存一个收藏、自定义清洗方案和非默认偏好。关闭宿主，覆盖安装后重开并核对。另用宿主界面禁用自动加载，再次升级后核对 `LoadBehavior` 未重置，且原禁用记录仍在。此时不要把连接失败记为成功。
4. 从 Windows 应用列表卸载，保留数据。确认启动时不再加载，其他插件和目录中的无关文件仍在。重装后核对原偏好。仅使用可丢弃的测试数据时，再勾选清理选项卸载，核对设置和日志已移除。最后退出测试用户。

只需验证接口时，用 `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-com-smoke.ps1 -HostApp Word -AdapterOnly`，也可将 Word 换成 WPS。此模式从包中加载 DLL，启动真实宿主处理合成文档，跳过正式注册与启动加载检查。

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

先用 Python 3 和 Bash 在临时用户目录验证安装脚本。脚本会核对 `publish.xml`、停用状态、损坏配置、重复注册、文件修复、卸载和其他插件保留情况。只模拟另一操作系统的路径，不会启动 WPS。可在 macOS、Linux 或 WSL 中执行。

```bash
python3 tests/wps-profile-smoke.py
```

若要单独验证提供给用户的 WPS JS ZIP，请把它完整解压到验收目录外的空目录，并从同次构建的验收包根目录执行对应命令。示例假设解压目录名为 `WPS JS`，与当前目录同级。脚本先比对安装工具与插件文件，再运行临时配置测试，不会启动 WPS。

```bash
python3 -B tests/wps-profile-smoke.py --package-root "../WPS JS"
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\wps-profile-smoke.ps1 -PackageRoot "..\WPS JS"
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
