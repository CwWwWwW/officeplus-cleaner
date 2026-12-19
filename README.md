# OfficePLUS Cleaner

[![CI](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

一个只做一件事的 Windows PowerShell 清理工具：移除 Microsoft OfficePLUS 插件，阻断其通过 Office Click-to-Run 再次静默安装，并关闭 Word、Excel、PowerPoint 的 Office 起始屏幕。它不会删除或修改 Microsoft Office 本体、许可证、更新通道或账号。

> [!IMPORTANT]
> OfficePLUS 是带有微软有效签名的微软合作增值插件，商业模型包含模板、AI 功能和会员服务。它不是病毒，也不是盗版 Office。本项目处理的是不需要的组件、自动投放和重复推广。

## 适用范围

- 需要 Windows PowerShell 5.1 或更高版本。Windows 7 SP1、Windows 8.1、Windows 10 和 Windows 11 在安装 WMF/PowerShell 5.1 后可运行；Windows XP/Vista 不在支持范围。
- 需要管理员 PowerShell，因为安装目录、服务和机器级标记位于 `Program Files` 与 `HKLM`。`-WhatIf` 预演可由普通用户运行。
- 不绑定 Office 版本、系统语言、用户名、机器名或固定安装路径。脚本会动态扫描 32/64 位注册表视图、现有 Office 主版本、OfficePLUS 卸载项和微软签名文件。
- 当前仓库有一台实机完成清理与 20 秒回流观察：Windows 11 专业版 build 26100、Microsoft Office 家庭版 2024 x64 `16.0.20625.20232`、OfficePLUS `4.4.0.22563`。最终脚本随后在该清理后机器上以 `-WhatIf` 验证了 Office 15.0/16.0 发现和无残留路径；没有为了回归测试重新安装 OfficePLUS。其他 Windows 与 Office 版本按上述机制设计兼容，但没有声称逐一实机验证；详见 [兼容性说明](docs/COMPATIBILITY.md)。

## 快速开始

先下载脚本并审查，不要在管理员终端直接执行未经查看的网络内容：

```powershell
Invoke-WebRequest `
  -Uri 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1' `
  -OutFile .\Remove-OfficePlus.ps1
Unblock-File .\Remove-OfficePlus.ps1
notepad .\Remove-OfficePlus.ps1
```

预演会显示将修改的注册表值、目录、服务和加载项，不会写入状态文件：

```powershell
.\Remove-OfficePlus.ps1 -WhatIf
```

确认后，以管理员身份打开 Windows PowerShell，进入脚本目录并执行：

```powershell
Set-ExecutionPolicy Bypass -Scope Process -Force
.\Remove-OfficePlus.ps1 -LogPath .\officeplus-cleaner.log
```

脚本不会自动重启。若文件或服务被占用，它会报告失败并保留错误信息；关闭所有 Office 程序后重新运行，或重启 Windows 后重试。

## 参数

| 参数 | 作用 |
| --- | --- |
| `-WhatIf` | 标准 PowerShell 预演。不修改文件、服务或注册表，也不创建恢复状态文件。 |
| `-Confirm` | 每个变更执行前询问。 |
| `-LogPath <path>` | 使用 `Start-Transcript` 保存本次运行日志。日志仅保存在本机。 |
| `-SkipReinstallGuard` | 不写入 OfficePLUS 防回流标记。 |
| `-SkipStartScreen` | 不修改 Office 起始屏幕设置。 |
| `-Restore` | 按 `%ProgramData%\OfficePlusCleaner\state.json` 恢复脚本首次修改前的注册表值和防回流标记。已删除的 OfficePLUS 文件不会恢复。 |

## 脚本实际做什么

1. 同时检查 `HKLM`、`HKCU` 与 64/32 位注册表视图，动态发现所有 `N.0` Office 版本以及 Word、Excel、PowerPoint 等 Office 应用的 `Addins` 键。
2. 从卸载项、默认安装位置和安装命令中发现 OfficePLUS 目录；只有目录中存在有效 Microsoft Authenticode 签名时才会自动删除。名称相似但签名不明的目录会被拒绝，并作为错误报告。
3. 停止路径位于已确认 OfficePLUS 目录内的进程，停止并删除指向该目录的服务。
4. 删除各 Office 版本和应用下的 `MSOfficePLUS`/`OfficePLUS` 加载项键、OfficePLUS 程序目录、所有本地用户配置中的 OfficePLUS 数据，以及名称匹配的快捷方式。
5. 在 64/32 位机器注册表视图中写入 `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` 空字符串标记。该标记用于让现有 Click-to-Run 流程认为 OfficePLUS 已经安装/处理过。
6. 对每个实际存在的 Office 版本和应用写入 `DisableBootToOfficeStart=1`，并写入对应的用户策略值。
7. 修改前记录原注册表值，写到 `%ProgramData%\OfficePlusCleaner\state.json`；重复运行时保留第一次捕获的原值，供 `-Restore` 使用。

脚本不调用 OfficePLUS 的交互式卸载器。调研版本的 `Uninst.exe` 会复制成 `Uninst000.exe` 等进程并弹出自绘界面，不适合无人值守执行；直接清理已签名、已确认的组件更可预测。

## 安全边界

- 不删除 `C:\Program Files\Microsoft Office`、Office 主程序、许可证或 `ClickToRun` 服务。
- 不关闭 Office 自动更新；安全更新仍应正常工作。
- 不修改 Microsoft 账号、OneDrive、Connected Experiences、遥测总开关或企业策略。
- 不使用通配路径递归删除，不依赖中文窗口标题，不执行远程脚本，不需要 Python、Node.js、GitHub CLI 或第三方模块。
- 所有改动都通过 PowerShell `ShouldProcess`，因此 `-WhatIf` 与 `-Confirm` 是真实的执行路径，而不是只打印的演示模式。

## 证据与限制

完整的脱敏调查、数字签名、注册表观察与清理后验证见 [docs/INVESTIGATION.md](docs/INVESTIGATION.md)。最重要的边界是：

- `InstallSuccess` 防回流方法是 Microsoft Q&A 中问题作者接受的社区方案，网络资料与实机注册表结构相符；REA 对 `OfficeClickToRun.exe` 的原生字符串检索**没有找到**该字面量。因此它不是微软公开 API 或永久保证。微软以后改变分发逻辑时，防回流可能需要更新。
- 官方文档说明，退出个性化优惠后仍可能看到部分非个性化 Microsoft 产品建议。脚本关闭最显眼的 Office 起始屏幕，但不会破坏性关闭云连接来追求“零提示”。
- 本项目是按声明范围执行的系统清理工具。大量第三方安全软件、企业策略或损坏的注册表权限可能阻止修改；失败会报告，不会静默声称成功。

## 恢复

```powershell
.\Remove-OfficePlus.ps1 -Restore -WhatIf
.\Remove-OfficePlus.ps1 -Restore
```

`-Restore` 只恢复本项目的注册表改动，并删除状态文件。它不会重新安装 OfficePLUS；若确实需要该插件，请从官方渠道重新安装。

## 开发与测试

```powershell
Set-Location .\tests
.\Invoke-Tests.ps1
```

测试不使用 Pester 或外部模块。GitHub Actions 在 Windows 上分别运行 Windows PowerShell 5.1 和 PowerShell 7，并执行语法与行为测试。

参考的公开资料列在 [docs/REFERENCES.md](docs/REFERENCES.md)，热门仓库设计取舍见 [docs/DESIGN.md](docs/DESIGN.md)。欢迎通过 Issue 模板提交具体 Windows build、Office 版本、脚本版本与脱敏日志；不要在 Issue 中上传含用户名、机器名、许可证密钥或账号信息的原始注册表导出。

## License

[MIT](LICENSE)

---

<details>
<summary>English summary</summary>

**OfficePLUS Cleaner** removes the separately installed Microsoft OfficePLUS add-in, blocks its documented silent-install marker, and hides the Office Start screen on Windows. It preserves Microsoft Office, its license, and its update service.

Run `Remove-OfficePlus.ps1 -WhatIf` first, then run the script from an elevated Windows PowerShell 5.1+ session. The script discovers Office versions and registry views dynamically, requires a valid Microsoft signature before deleting a matching installation directory, records original registry values for `-Restore`, and contains no machine- or locale-specific paths.

Validated locally on Windows 11 build 26100 with Office Home 2024 `16.0.20625.20232` and OfficePLUS `4.4.0.22563`. Other supported Windows/Office combinations are discovered dynamically and are not claimed as individually tested. Read [docs/INVESTIGATION.md](docs/INVESTIGATION.md) for evidence and limitations, especially the non-official nature of the `InstallSuccess` workaround.

</details>
