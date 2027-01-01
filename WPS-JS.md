# WPS 文字增强搜索离线包

本版只支持 64 位 WPS 文字。Windows 用户通常只需选择 Windows 安装向导，避免在同一个宿主内同时启用 JS 和 COM 两套面板。

## 安装前

1. 用可信渠道提供的同版本 `SHA256SUMS.txt` 核对下载的 ZIP。完整解压到新目录，保留 `installers` 和 `dist` 的相对位置。
2. 在解压目录中打开终端。可在 Linux 运行 `sha256sum -c SHA256SUMS.txt`，在 macOS 运行 `shasum -a 256 -c SHA256SUMS.txt`。这份包内清单可检查解压后的文件是否完整。
3. 保存文档，退出 WPS。若改动过插件文件或 `publish.xml`，先在目录外备份。不要使用管理员权限安装。

## macOS 与 Linux

需要 Bash、Python 3，以及支持本地 JSAPI 加载项的 WPS 文字。安装脚本按当前用户和操作系统选择路径。

```bash
bash installers/install-wps-js.sh
```

重新打开 WPS 文字，在空白测试文档的「增强搜索」选项卡中选择「增强搜索面板」，输入一个已知词语，按回车并核对定位。使用批量替换前请先预览。

从功能区收起再展开面板时，部分 Linux WPS 窗口不会自动接收键盘输入。若查找框旁显示“点击输入”，先点击提示或查找框再输入。功能区指令只发给对应的面板，切页后重载不会重复执行上一条指令。

全部替换、执行批量清洗、对五处及以上命中批量标注或删除清洗方案时，请先核对确认框。点击“取消”或按 `Esc` 会保留现状。若面板提示“无法确认”，操作已取消。

“搜索替换”页的高亮是临时标记。“提取标注”页的永久高亮会先清除当前文档的临时标记，再按所选颜色标注。之后按 `Esc` 不会清掉永久颜色。替换、高亮和标注遇到锁定的内容控件会跳过受限位置。请核对标注结果和批量清洗报告中的跳过数。

手动把临时高亮的部分文字改成其他颜色后，清除会保留这些改色。手动使用相同颜色时无法区分，请先清除再标注。

保存或关闭文档前请清除临时高亮，核对原色。若已带着临时高亮另存，请在同一文档和面板中清除、核对后再次保存。另存后，若要继续定位或替换，请重新搜索。如果清除未完成，请保持原文档和面板打开。等 WPS 恢复响应或内容可编辑后，在“搜索替换”页再按 `Esc` 或点击清除高亮按钮。只会重试未确认恢复的部分。关闭文档后无法再恢复。

## Windows 上的 JSAPI 版本

请确认 Windows 和 WPS 文字均为 x64 版，使用 x64 版 Windows PowerShell 5.1。完整保留解压目录内的 `installers/windows-x64.ps1` 和 `installers/WindowsArchitecture.cs`。安装时会用这两个文件检查应用架构，检测到 32 位 WPS 时会停止。卸载无需通过这项检查。仅在需要 JSAPI 且当前用户允许载入本地加载项时执行。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\installers\install-wps-js.ps1
```

## 升级和卸载

保留这个包。升级时，退出 WPS 并从新版本解压目录运行安装命令。如果手动改过插件文件，请先将改动备份到其他目录，升级会更新同名文件。两端沿用注册目录 `EnhancedSearch_1.0.0`，该名称是加载项标识，产品版本见 ZIP 文件名。脚本沿用已有的启用状态。若插件已停用，请检查 WPS 中该插件的设置和组织策略。若共享配置损坏，脚本会停止，请先备份并修复该文件。

卸载时先退出 WPS。在安装时使用的包中执行适合当前系统的命令。

```bash
bash installers/uninstall-wps-js.sh
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\installers\install-wps-js.ps1 -Uninstall
```

卸载只移除本插件的注册和可核对的文件，会保留其他插件、改动过的文件与未识别文件。脚本不清除 WPS 浏览器存储中的收藏和偏好。
