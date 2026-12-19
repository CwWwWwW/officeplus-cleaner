# OfficePLUS Cleaner

简体中文 | [English](README.en.md)

[![CI](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

移除 Microsoft OfficePLUS、阻断其通过 Office Click-to-Run 再次静默安装，并关闭 Word、Excel、PowerPoint 的 Office 起始屏幕。Microsoft Office 本体、许可证和更新通道保持不变。

> [!IMPORTANT]
> OfficePLUS 是带有微软有效签名的微软合作增值插件，不是病毒或盗版 Office。本项目只清理不需要的组件、自动投放和重复推广。

## 使用

在普通 PowerShell 中只运行这一条命令：

```powershell
irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1' | iex
```

脚本只显示一个英文确认：

```text
Remove Microsoft OfficePLUS and disable the Office Start screen? [y/N]
```

- 输入 `y` 或 `yes`：自动请求 Windows UAC，在管理员子进程中直接执行。
- 输入 `n`、其他内容或直接回车：立即取消，不请求 UAC。
- 不需要预演、手动打开管理员终端、设置参数或确认第二次。

需要固定版本时，把 URL 中的 `main` 换成 Release 标签，例如 `v1.0.6`。运行 `main` 时，管理员子进程会改用同一脚本版本对应的不可变 `v1.0.6` 地址，避免两次下载之间内容变化。

## 脚本做什么

1. 同时扫描 `HKLM`、`HKCU` 以及 64/32 位注册表视图，动态发现所有 `N.0` Office 版本和 Office 应用的 `Addins` 键。
2. 从卸载项、默认目录和安装命令中发现 OfficePLUS。只有目录内存在有效 Microsoft Authenticode 签名时才会删除；签名不明的同名目录会被拒绝。
3. 停止 OfficePLUS 目录内的进程以及引用该目录的服务。
4. 删除 OfficePLUS 加载项、程序目录、卸载注册、本地用户数据和相关快捷方式。
5. 写入 `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` 防回流标记。
6. 为发现的 Office 版本和应用写入 `DisableBootToOfficeStart=1`，跳过 Office 起始屏幕。

## 兼容范围

- Windows 10、Windows 11 及支持 Windows PowerShell 5.1 的 Windows Server，可开箱运行这一条命令。
- Windows 7 SP1、Windows 8.1 需安装 PowerShell 5.1，并确保系统/.NET 已启用 TLS 1.2；这一条 `irm` 命令本身不包含下载前设置协议的代码。XP/Vista 不支持。
- x86/x64 Windows、32/64 位 Office、不同安装路径和系统语言均通过运行时发现处理。
- 已实机验证：Windows 11 Pro build 26100、Office Home 2024 x64 `16.0.20625.20232`、OfficePLUS `4.4.0.22563`。其他版本按发现逻辑支持，但没有声称逐一实机验证。

## 边界

- 不删除 `C:\Program Files\Microsoft Office`、Office 主程序、许可证或 `ClickToRun` 服务。
- 不关闭 Office 更新、OneDrive、Connected Experiences、遥测总开关或账号设置。
- 程序目录删除失败时保留对应卸载注册并返回非零退出码；仍有 OfficePLUS 卸载项残留时不会报告成功。
- `InstallSuccess` 是社区验证的拦截方式，不是微软公开 API。微软改变分发逻辑后可能需要更新。
- 微软仍可能显示部分非个性化升级提醒；脚本关闭最显眼的 Office 起始屏幕，不会破坏性关闭云连接。

完整证据与限制见 [docs/INVESTIGATION.md](docs/INVESTIGATION.md)，兼容细节见 [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md)，资料和设计依据见 [docs/REFERENCES.md](docs/REFERENCES.md) 与 [docs/DESIGN.md](docs/DESIGN.md)。

## 开发与测试

```powershell
Set-Location .\tests
.\Invoke-Tests.ps1
```

GitHub Actions 在 Windows 上使用 Windows PowerShell 5.1 和 PowerShell 7 运行测试。

## License

[MIT](LICENSE)
