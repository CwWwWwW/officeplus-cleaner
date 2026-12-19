# OfficePLUS Cleaner

[简体中文](README.md) | English

[![CI](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

A focused Windows PowerShell utility that does one job: removes the separately installed Microsoft OfficePLUS add-in, blocks its observed Click-to-Run silent-reinstall path, and hides the Office Start screen in Word, Excel, and PowerPoint. It does not delete or modify Microsoft Office itself, its license, its update channel, or your account.

> [!IMPORTANT]
> OfficePLUS is a Microsoft-affiliated value-added add-in with valid Microsoft signatures. Its commercial model includes templates, AI features, and membership services. It is not malware or a pirated Office build. This project removes an unwanted component, automatic delivery, and recurring promotion.

## Scope

- Requires Windows PowerShell 5.1 or newer. Windows 7 SP1, Windows 8.1, Windows 10, and Windows 11 can run it after WMF/PowerShell 5.1 is installed. Windows XP and Vista are not supported.
- Run the cleanup from an administrator PowerShell session because program files, services, and the machine-wide marker live under `Program Files` and `HKLM`. The read-only `-WhatIf` preview can run as a standard user.
- It does not hard-code an Office version, system language, username, computer name, or installation path. The script discovers Office versions, OfficePLUS uninstall records, signed files, and both 32/64-bit registry views at runtime.
- One real machine completed cleanup and a 20-second reinstall observation: Windows 11 Pro build 26100, Microsoft Office Home 2024 x64 `16.0.20625.20232`, and OfficePLUS `4.4.0.22563`. The final script was then run with `-WhatIf` on that cleaned machine to validate discovery of Office 15.0/16.0 and the no-artifact path; OfficePLUS was deliberately not reinstalled just for a destructive regression test. Other Windows and Office versions are handled by discovery rather than claimed as individually tested. See [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md).

## Quick start

### `irm` quick method

If you trust the repository's current `main` branch, load the script with `irm` and run the read-only preview from a standard PowerShell session:

```powershell
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$cleaner = irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1'
& ([scriptblock]::Create($cleaner)) -WhatIf
```

After reviewing the plan, run it from an Administrator PowerShell session:

```powershell
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
& ([scriptblock]::Create((irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1'))) -LogPath "$env:USERPROFILE\officeplus-cleaner.log"
```

`irm` only downloads the text; `[scriptblock]::Create(...)` parses it as a script. This executes the latest code on `main`. For a reproducible audit, replace `main` in the URL with a specific release tag such as `v1.0.2`.

### Download and review

Download and inspect the script first. Do not execute unreviewed network content directly in an administrator terminal:

```powershell
Invoke-WebRequest `
  -Uri 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1' `
  -OutFile .\Remove-OfficePlus.ps1
Unblock-File .\Remove-OfficePlus.ps1
notepad .\Remove-OfficePlus.ps1
```

Preview the planned registry changes, directories, services, and add-ins without writing a state file:

```powershell
.\Remove-OfficePlus.ps1 -WhatIf
```

After reviewing the plan, open Windows PowerShell as Administrator, change to the script directory, and run:

```powershell
Set-ExecutionPolicy Bypass -Scope Process -Force
.\Remove-OfficePlus.ps1 -LogPath .\officeplus-cleaner.log
```

The script does not reboot automatically. If a file or service is in use, it reports the failure and keeps the error visible. Close all Office programs and run it again, or reboot Windows and retry.

## Parameters

| Parameter | Effect |
| --- | --- |
| `-WhatIf` | Standard PowerShell preview. Changes no files, services, or registry values and creates no restore-state file. |
| `-Confirm` | Asks before every change. |
| `-LogPath <path>` | Records the run with `Start-Transcript`. The log remains on the local machine. |
| `-SkipReinstallGuard` | Does not write the OfficePLUS reinstall guard. |
| `-SkipStartScreen` | Does not change the Office Start screen setting. |
| `-Restore` | Restores the registry values and reinstall guard captured before the first cleanup from `%ProgramData%\OfficePlusCleaner\state.json`. Deleted OfficePLUS files are not restored. |

## What the script actually does

1. It checks `HKLM`, `HKCU`, and both 64/32-bit registry views for every numeric `<major>.0` Office version and for the `Addins` keys of Word, Excel, PowerPoint, and the other known Office applications.
2. It discovers OfficePLUS directories from uninstall records, default install locations, and install commands. It deletes a matching directory automatically only after finding a valid Microsoft Authenticode signature. A suspicious directory with only a similar name is refused and reported as an error.
3. It stops processes whose executable path is inside a validated OfficePLUS directory, then stops and deletes services that reference that directory.
4. It removes `MSOfficePLUS`/`OfficePLUS` add-in keys across discovered Office versions and applications, OfficePLUS program directories, OfficePLUS data under all local user profiles, and shortcuts whose names match OfficePLUS.
5. It writes an empty `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` string in both 64/32-bit machine registry views. The marker asks the observed Click-to-Run flow to treat OfficePLUS as already handled.
6. For every Office version and application found in the registry, it writes `DisableBootToOfficeStart=1` and the matching user-policy value.
7. Before changing a registry value, it records the original value under `%ProgramData%\OfficePlusCleaner\state.json`. Repeated runs preserve the first captured original for `-Restore`.

The script does not invoke the interactive OfficePLUS uninstaller. In the investigated version, `Uninst.exe` copied itself into `Uninst000.exe`-style processes and displayed custom-drawn windows, which is unsuitable for unattended use. Removing validated, signed components directly is more predictable.

## Safety boundaries

- It does not delete `C:\Program Files\Microsoft Office`, Office executables, licenses, or the `ClickToRun` service.
- It does not disable automatic Office updates; security updates should continue to work.
- It does not change Microsoft account settings, OneDrive, Connected Experiences, the global telemetry switch, or enterprise policy.
- It does not use wildcard recursive deletion, does not depend on localized window titles, does not execute remote scripts, and requires no Python, Node.js, GitHub CLI, or third-party PowerShell module.
- Every mutation goes through PowerShell `ShouldProcess`, so `-WhatIf` and `-Confirm` are real execution paths rather than a print-only demo.

## Evidence and limits

The sanitized investigation, Authenticode results, registry observations, and post-cleanup verification are in [docs/INVESTIGATION.md](docs/INVESTIGATION.md). The most important limits are:

- `InstallSuccess` is a community workaround accepted on Microsoft Q&A. Network reports and the observed registry structure agree with it, but REA's native string search of `OfficeClickToRun.exe` did **not** find that literal at the inspected layer. It is not a public Microsoft API or a permanent guarantee. A future distribution change may require an update.
- Official documentation says that opting out of personalized offers can still leave some non-personalized Microsoft product suggestions. The script hides the most prominent Office Start screen, but it does not break cloud connectivity merely to pursue zero prompts.
- This is a system-cleanup tool operating within its stated scope. Security products, enterprise policies, or damaged registry permissions may block a change; the script reports the failure instead of silently claiming success.

## Restore

```powershell
.\Remove-OfficePlus.ps1 -Restore -WhatIf
.\Remove-OfficePlus.ps1 -Restore
```

`-Restore` restores only registry changes made by this project and removes the state file. It does not reinstall OfficePLUS. If you want the add-in again, install it from its official distribution channel.

## Development and tests

```powershell
Set-Location .\tests
.\Invoke-Tests.ps1
```

The tests require no Pester or external module. GitHub Actions runs syntax and behavior tests on Windows with both Windows PowerShell 5.1 and PowerShell 7.

Sources are separated in [docs/REFERENCES.md](docs/REFERENCES.md), and the public-repository design comparison is in [docs/DESIGN.md](docs/DESIGN.md). Use the Issue forms to report the Windows build, Office version, script version, and sanitized output. Never post usernames, computer names, license keys, account addresses, personal documents, or raw registry exports.

## License

[MIT](LICENSE)
