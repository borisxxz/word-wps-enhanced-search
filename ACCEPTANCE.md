# 增强搜索验收包

本文件与 `dist`、`tests` 在同一层。若使用完整候选包，先进入 `qa`，用同目录的 `SHA256SUMS.txt` 核对 `WordEnhancedSearch-Acceptance-v<版本>.zip`。将整个 ZIP 解压到新目录，在该目录运行命令。仓库里运行时先完成 x64 构建。验收包已带 DLL 和 WPS 离线插件，不附 Office、Python、Node 或浏览器。

### Windows 离线验收

在有图形桌面的 x64 Windows 上使用 x64 版 Windows PowerShell 5.1。仅验收 x64 版 Word 和 WPS 文字。32 位应用不受支持。下面的命令不启动 Office，也不会把插件安装到当前用户。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Inventory
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Displays
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Offline
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Layout
```

- `Inventory` 从注册表的两个视图查找宿主，读取实际可执行文件的架构和版本。若报告 `UNAVAILABLE`，请先核对宿主路径和位数。
- `Displays` 在每块屏幕上创建一个隐藏测量窗口，打印物理边界、工作区与有效 DPI。多屏优先选择 DPI 不同且工作区都至少 1000×680 的一对。使用 `-RequireMixedDpi` 可在启动 Word 之前单独确认条件，不具备时返回非零退出码。
- `Offline` 校验包内文件、运行 Rust 接口和文档切换测试，再用独立桌面检查深色 200% 的 WinForms 布局。x64 适配器运行 960 组双文档故障模拟，包括读取失败、写入被拒、写入未生效和撤销组回滚，核对只重试剩余高亮并保留后续手工改色。原生接口、适配器和范围测试把插件诊断日志写入临时测试目录，结束后删除。
- `Layout` 用 x64 进程依次运行两种配色和五档模拟缩放，共 10 轮。每轮在同一个面板模拟 100% 到 200% 再返回时的可用空间，逐步检查查询、已展开的筛选、焦点和首个方向键。实际窗口 DPI 另列。系统缩放不会改变。
- 每轮还模拟 Word 先加载、后分配窗格尺寸。宽或高为零时不应提前创建页面窗口或把焦点移入隐藏的查找框。首次获得有效尺寸后，查找框应选中原查询词。收起期间若连续请求批量清洗和正则参考，应只打开最后请求的正则参考页，取消待处理的查找聚焦。核对 `PASS empty pane waits for both dimensions`。
- 用 Ctrl+H 打开替换框，再直接回到查找框并将焦点移到结果列表。列表获得焦点时和缩窗后，查找框和旁边的按钮都应完整可见，选中文字、替换草稿、结果当前行和焦点保持不变。另测放大后滚动条仍在或已消失再缩窗，以及主动滚离查找框后转到列表、缩窗都保留滚动位置。核对 `PASS query tools and manual scroll` 和 `PASS query visibility after Ctrl+H`。

### Windows 安装、升级、卸载与偏好

带有 `dist\WordEnhancedSearch-Setup-v*.exe` 的完整验收包支持以下两项。只带 DLL 的包需先用匹配构建和 `tests\build-acceptance.ps1 -SetupPath` 重新打包。直接向已有包添加文件会触发清单检查。

验收包内 `installer-lifecycle.ps1` 的 `-SetupPath` 和 `-SnapshotDirectory`，以及 `wps-profile-smoke.ps1` 的 `-PackageRoot`，都可用绝对路径。相对路径以本文件所在的根目录为准。例如 `..\wizard-results` 会在验收包目录旁创建新目录。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Installer
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Wizard
```

- `Installer` 和 `Wizard` 用模拟的可执行文件头验证仅有 32 位应用时拒绝安装、混装时只启用 x64 应用，且已安装的插件仍可卸载。`Installer` 还会核对只安装 x64 核心，升级失败时恢复旧清单，升级成功时仅清理属于旧包且内容未改的 x86 核心。
- `Installer` 在测试进程中把 HKCU 映射到本次随机创建的测试键，核对注册表视图后再加载安装器。文件、偏好和日志使用临时目录。覆盖新装、模拟旧版、覆盖升级、占用与回滚、自卸载、保留其他文件和按需清理。也会用隔离键验证开发注册脚本，并在临时 APPDATA 下测试 Windows WPS JS 配置。测试结束会撤销映射并删除测试键。
- `Installer` 还会在带中文、空格、`#` 和字面量 `%20` 的临时目录中安装。检查旧版转义路径和新版原样路径，两个目录都存在且都有卸载器时必须停止。调用 CLR 类工厂时，仅在测试进程内将 HKCR 和 HKLM 的类查询指向同一份隔离注册，核对实际安装的两个 COM 类、程序集位置与接口。不写入系统注册表的机器配置。撤销这两处映射后，再模拟启动，验证四个功能区按钮与图标、面板和原生核心。Office 自动加载和系统 COM 解析请另按下节实测。
- `Wizard` 需要图形桌面，使用相同的隔离机制。它在独立桌面运行中英文向导，实际操作安装、重开、卸载和完成页。需要留图时可另行执行 `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\installer-lifecycle.ps1 -Wizard -SnapshotDirectory ..\wizard-results`，使用尚不存在的目录。截图将安装路径替换为示例目录。
- `Offline` 和 `Layout` 的 200% 深色用例还会检查双面板偏好、收藏和方案、关闭再打开、损坏配置与写入锁。浏览器回归另测 JS 草稿、跨窗保存冲突和键盘定位。

### 正式安装后自动加载

以下操作会修改当前用户的注册表、安装目录和 WPS 加载许可。仅在允许正式安装的独立 Windows 测试用户中进行。不要在日常配置中执行。先核对整包哈希，确认没有同名安装和其他 Office 窗口，使用 x64 版 Windows PowerShell 5.1。若测试老版本，使用专用空目录，避免用旧卸载器删除混用目录。

1. 从解压后的 `dist` 启动向导。首次测试选择 Word、WPS 和应用列表入口，记录安装位置和应用列表版本号。建议在路径含中文和空格的专用空目录再测一次。也可在旧版原目录直接升级。退出向导后重开确认原目录和选择。
2. 依次运行下列命令中与已选宿主对应的检查。脚本核对注册路径、DLL 哈希和宿主位数，创建新的隐藏实例，等待已连接的加载项，检查功能区、图片、面板、实际文档搜索和恢复。若没有自动连接则失败。记录并调查结果，不要强制连接或放开全局信任。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check InstalledWord
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check InstalledWPS
```

3. 在可见的真实宿主中打开合成文档，检查首次点击、首键和焦点，保存一个收藏、自定义清洗方案和非默认偏好。关闭宿主，覆盖安装后重开并核对。另用宿主界面禁用自动加载，再次升级后核对 `LoadBehavior` 未重置，且原禁用记录仍在。此时不要把连接失败记为成功。
4. 从 Windows 应用列表卸载，保留数据。确认启动时不再加载，其他插件和目录中的无关文件仍在。重装后核对原偏好。仅使用可丢弃的测试数据时，再勾选清理选项卸载，核对设置和日志已移除。最后退出测试用户。

只需验证接口时，用 `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-com-smoke.ps1 -HostApp Word -AdapterOnly`，也可将 Word 换成 WPS。此模式从包中加载 DLL，启动真实宿主处理合成文档，跳过正式注册与启动加载检查。

### 真实 Word 双屏往返

在允许临时注册测试加载项的独立配置中运行。脚本检查 x64 客户端和 x64 Word，先检查屏幕，再用随机 COM 标识在独立桌面启动 Word。只移动测试文档窗口，退出后核对还原窗口位置并移除测试注册。两块屏幕工作区都需至少 1000×680。以下命令任选一条。

```powershell
# 普通双屏往返，允许相同 DPI
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check WordScreens
# 真实混合 DPI 验收，需要已配置不同 DPI 的扩展屏
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check WordScreens -RequireMixedDpi
```

严格检查会对照两块屏幕独立测得的有效 DPI，要求 Word 框架 DPI 随屏幕变化并在返回时还原。查询框和列表按各自窗口的感知模式核对。系统感知控件的 DPI 可能始终相同。两种模式均检查控件可见性、列表焦点、首键、精确选区、原色和正文。真实混合 DPI 验收需看到 `PASS measured mixed DPI transition and return` 且整条命令成功。模拟倍率不能用于严格检查。

首次聚焦有三组时间。输出中的 `Word ribbon lookup` 是测试脚本查找功能区并切换选项卡的时间，`button invocation to observed focus` 从调用面板按钮开始计时。`PaneStartup` 记录插件内部的回调、面板创建和聚焦时间，可用于判断等待发生在哪一步。

### 真实 x64 版 Word 或 Windows WPS

在独立测试用户中先关闭其他 Office 实例，使用尚未安装正式插件的配置。测试会创建合成文档。范围测试要求新建隐藏进程，停靠面板测试会在独立桌面临时注册随机 COM 标识和 Word 加载项，关闭时删除。宿主与测试脚本均需能使用当前语言版本的功能区。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check Word64
```

若有两块工作区至少 1000×680 的扩展屏，可加 `-CrossScreen`。检查往返后两处选区、查询、列表焦点、正文、颜色和窗口位置。如需单独验收真实混合 DPI，再运行上方带 `-RequireMixedDpi` 的 `WordScreens`。

仅在独立测试用户明确允许新增并清理一个随机 WPS 加载许可项时，才执行下一条。独立桌面与当前用户共用 AddinsWL。脚本不会启用所有第三方插件。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\run-acceptance.ps1 -Check WPS64 -AllowTemporaryWpsEntry
```

两条命令都先校验宿主 PE 架构，再核对新建进程。客户端与宿主均须为 x64。成功时应同时看到文档范围、双文档定位、独立高亮及清理通过的记录。若宿主日志显示方向键带有 Ctrl、Shift 或 Alt，脚本会停止并保留失败信息。待按键释放后，在独立桌面重新运行整条命令。若仅测试范围，可单独使用下列命令。将 `Word` 换成 `WPS` 可测试 WPS，无需修改 AddinsWL。

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tests\live-range-smoke.ps1 -HostApp Word
```

范围测试只对合成文档加锁和解锁。先启用只读保护，再单独锁住一个内容控件。核对临时和永久高亮的数量及实际颜色。对已临时标黄的两处永久标红，再次清除应返回 0，颜色仍为 6/6。原色未恢复时，再次高亮、永久高亮和替换都应停止。解锁后只重试未恢复的位置，保留已恢复位置上的手工改色。查看 `Esc`、`Permanent` 和 `Batch` 的 `locked highlight retry` 记录。

核对 `manual colors preserved` 的颜色索引为 6/2/3。整处改红和单字改蓝都应保留，其余文字恢复原色。`Save As` 检查在测试目录内另存一份文档。旧结果必须失效，切到另一份文档不能恢复这些高亮，切回来应恢复两处且再次清除返回 0。

另一组用例在 `AAxxAA` 的第一处加锁，给第二处临时标黄。两条规则先后把可编辑的 `AA` 改成 `BB`、`CC`，第三条只命中锁定位置。核对正文为 `AAxxCC`，一次撤销后应回到 `AAxxAA` 和颜色 3/4。加粗、修改字色和插入批注应各有一处成功、一处跳过。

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

实际 macOS、Linux 宿主均可按以下步骤验收。请用允许安装和移除测试插件的独立配置，确认没有既有增强搜索副本。

1. 退出 WPS 后运行 `bash installers/install-wps-js.sh`。启动 WPS 文字，只开一份空白的临时文档，打开增强搜索面板。
2. 记录系统及 WPS 版本、处理器架构、屏幕缩放、面板初始宽度和重开后宽度。分别检查中英文窄窗。macOS 用 ⌘F 与 ⌘H，Linux 用 Ctrl+F 与 Ctrl+H。若被系统或宿主截获，单列结果。
3. 在该任务窗格的开发者控制台载入 `tests/live-wps-jsapi.js`。先执行 `runWpsRangeSmoke()`，核对 5 项范围结果和初始文档。再执行 `runWpsHighlightSmoke()`，核对 12 项高亮与编辑结果，包括整处和局部手工改色。每次新建两份文档，结束后应只剩初始文档。脚本依赖稳定的 `DocID`。第二组会在新文档中锁定内容控件、启用和解除编辑保护、创建批注并执行一次撤销。只在隔离配置中运行，期间不要切窗或编辑。保存返回的通过项或第一条错误。无法运行的部分请标为待测。
4. 在临时文档输入 `abc def abc`，搜索 `abc` 并标黄。按 `Esc` 后不移动鼠标，不再点击，确认正文黄色已消失且选区不变。再次标黄，在“提取标注”页选择红色并点击“永久高亮”。返回搜索页按 `Esc`、再点击“清高亮”，两处都应保留红色。
5. 搜索 `abc`，把替换内容设为 `XYZ`。分别点击“全部替换”后取消、按 `Esc`，两处原文应保留。再确认一次，应得到 `XYZ def XYZ`，撤销一次应恢复 `abc def abc`。锁定首处内容控件后重新搜索、确认替换，核对仅第二处变化以及中英文提示均为替换 1 处、跳过 1 处。再撤销，核对两处文字与原色。
6. 在“批量清洗”页输入 `abc => XYZ`，先取消执行，再确认执行，核对报告与正文。Linux WPS 可能用数字 `1` 表示确认，用 `0` 表示取消。无法取得明确确认时不应写入。
7. 用功能区打开“批量清洗”，手动切回搜索，重载无临时高亮的面板，应停留在搜索页。收起再展开，核对键盘实际落点。若显示“点击输入”，直接点击提示文字，提示应消失。输入 `q7k`，核对只进入查找框，正文仍是原文。
8. 在另一份临时文档中将两个同词分别标绿和标青，搜索后全部临时标黄。另存至全新测试路径，旧结果不应再能替换。保持文档和面板打开，清除应恢复绿色和青色。核对后再次保存，重开并检查磁盘上的颜色。退出前清理测试副本。
9. 放弃保存初始临时文档，退出 WPS。运行 `bash installers/uninstall-wps-js.sh`，重开 WPS 确认测试插件已移除。

### 逐处替换与中文输入法

这组检查适用于 v1.3.1 及后续版本。v1.3.0 按住回车可能连续替换或删除多处。只在可丢弃的合成文档里操作。

- `Layout` 在独立桌面用内存文档检查查找框、替换框、按钮和结果列表，分别模拟 WinForms 预处理和宿主直接派发按键。每轮应有 `PASS IME message simulation` 和 `PASS Enter and Esc repeats`。它模拟组字、中文上屏、回车与 Esc 连发、焦点切换和外层窗口的默认按钮，不切换系统输入法，也不验证真实候选窗。
- `live-range-smoke.ps1` 让原生替换框操作隐藏的 Word 或 WPS 文档，使用验收包里的 DLL。检查表情符号之后的两处命中、逐次撤销和另一份同名文档。每个宿主应有 3 行 `PASS direct Enter`。此项不加载停靠面板。
- `Word64` 和 `WordScreens` 在 Word 停靠面板中分别给替换框和按钮发送定向消息。等长替换、变长替换和删除共 6 行 `PASS docked Word`。每组在首次替换后发 6 次重复按下并松开，核对下一处选区与焦点，再次按下才改第二处，分两次撤销并核对原色。
- 下方的 Edge 测试模拟 WPS 文档、中文组合输入和按键连发。实际输入法选词和实体键盘仍需按以下步骤在 Windows 原生面板及 WPS JS 面板分别验证。

1. 准备正文 `甲方+甲方。`，用输入法选词并搜索“甲方”。确认查到两处，定位第一处。切到替换框，输入“乙方”。候选词还在组合时，确认候选词不应改动正文。
2. 确认焦点在替换框后，按住回车直至出现按键连发，再松开。正文应为 `乙方+甲方。`，剩一条结果并选中第二处。再次按回车后，正文应为 `乙方+乙方。`。记录焦点是否被宿主移走。
3. 恢复原文并重新搜索。分别在替换框和“替换选中并下一处”按钮上复测，按钮用 Tab 聚焦。把替换内容清空时，第一次按住回车后应为 `+甲方。`，松开再按才变为 `+。`。
4. 分两次撤销，每次应恢复一处。记录宿主版本、输入法和焦点变化。如宿主截获按键或没有发生连发，注明未测到的步骤。
5. 在查找框按住回车，搜索完成后继续按住并用 Tab 把焦点移到高亮按钮或结果行。应保持当前颜色和选区，松键再按才执行新操作。用 Esc 取消候选词时也试着在松键前移到清高亮按钮，临时高亮应保留。单独记录移焦前后的输入框文字、正文、选区和颜色。

在 Windows 原生面板另测以下操作，记录输入法、宿主版本、实际确认键、正文、选区及原色。

- 在查找框选词时确认没有提前定位或多出空行。松开回车再按或按 Ctrl+Enter 才搜索，Shift+Enter 仍可换行。
- 给两处命中设置不同底色，搜索并临时高亮。在查找和替换框分别用 Esc 取消候选词，持续按住时应保留临时高亮。松开后再按 Esc 才恢复两处底色。
- 清空替换框，重新定位第一处。输入拼音，在候选仍显示时按住主键盘或小键盘回车。即使上屏较晚，正文和结果都不应改变。核对上屏内容，松开再按一次应只改第一处。另测候选未确认时切换输入框再返回，正常回车应仍可用。

在 WPS JS 窗格另测以下操作。记录输入法、实际确认键、是否显示松键提示，以及每一步的正文、剩余结果和选区。

- 在查找框用空格或数字选词。选词时不应开始搜索，再按回车应命中两处。临时高亮后，在替换框输入拼音，第一次 Esc 只关候选，下一次 Esc 恢复原色。
- 在替换框输入 `bingfang`，候选仍在时按住主键盘或小键盘回车，直到按键连发。输入法可能把拼音本身送到输入框。正文和两条结果都应保持不变。若显示“请松开回车，再按一次”，先核对上屏文字。松开后再按，应只替换左侧并选中右侧。替换内容长于原词时也应能继续替换第二处。
- 用空格或数字选好替换词，按住回车期间轻点并松开 Ctrl，再继续按住回车。替换框和逐处替换按钮都只应改一处。再测替换为空、焦点转移、撤销和快速重按。Linux 可用拼音候选验证，虚拟屏幕输入与实体键盘结果分开记录。
- 在 Linux 的独立 Qt WebEngine 5.15 页面中，IBus 智能拼音曾在 Esc 取消后移焦时将首个候选词重新填入输入框。普通 HTML 输入框也复现过。实测 WPS 时请单独核对这一点，执行替换前检查上屏文字。

### 可选浏览器回归

有 Node.js 22、Playwright 和 Edge 时，先进入验收包解压根目录，再用下方相对路径执行。路径含方括号时，Node 可能把完整路径当成匹配模式。请核对实际执行的测试数，0 项不能算通过。若 Playwright 不在默认模块路径，设置 `PW_LIB` 指向已安装的 Playwright 模块。Node 覆盖 960 组双文档故障模拟，包括文档编号不可用、切窗和恢复失败。浏览器测试覆盖功能区指令去重、两面板隔离、存储恢复、窄窗输入提示、永久标注、部分写入失败、跳过锁定命中、双语计数、按 Esc 重试和 Meta 键事件。真实宿主是否分发快捷键仍需实测。

```sh
node --test tests/search-engine.test.js
node tests/taskpane-smoke.cjs --packaged-wps
```

### 留存结果

记录包的 SHA-256、操作系统、WPS 或 Word 版本和位数、测试进程位数、实测 DPI 与模拟缩放、命令、退出码、首条错误及清理结果。可把命令输出重定向到本地文本文件。包内 `ACCEPTANCE.sha256` 用于检查解压文件是否一致。请使用另行提供的整包校验值校对下载文件。支持范围内缺少设备或权限的项目应记为待测。32 位应用只验证拒绝路径，不列为待测。
