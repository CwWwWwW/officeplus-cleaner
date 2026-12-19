# OfficePLUS Cleaner

[简体中文](README.md) | English

[![CI](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/CwWwWwW/officeplus-cleaner/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

Removes Microsoft OfficePLUS, blocks its observed click-to-run silent reinstall path, and hides the Office Start screen in Word, Excel, and PowerPoint. Microsoft Office itself, its license, and its update channel remain unchanged.

> [!IMPORTANT]
> OfficePLUS is a Microsoft-affiliated value-added add-in with valid Microsoft signatures. It is not malware or a pirated Office build. This project removes only the unwanted component, automatic delivery, and recurring promotion.

## Usage

Run only this one command from a standard PowerShell session:

```powershell
irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1' | iex
```

The script shows one English confirmation:

```text
Remove Microsoft OfficePLUS and disable the Office Start screen? [y/N]
```

- `y` or `yes`: requests Windows UAC automatically and runs directly in an elevated child process.
- `n`, anything else, or Enter: cancels immediately without a UAC prompt.
- There is no preview, manual administrator-terminal step, option list, or second confirmation.

To pin a version, replace `main` in the URL with a release tag such as `v1.0.6`. When `main` is used, the elevated child switches to the immutable `v1.0.6` URL for the same script version so content cannot change between the two downloads.

## What it does

1. Scans `HKLM`, `HKCU`, and both 64/32-bit registry views for every numeric `<major>.0` Office version and the `Addins` keys of Office applications.
2. Discovers OfficePLUS from uninstall records, default directories, and install commands. It deletes a directory only when it contains a valid Microsoft Authenticode signature; a similarly named directory with an unknown signer is refused.
3. Stops processes inside the OfficePLUS directory and services that reference it.
4. Removes OfficePLUS add-ins, program files, uninstall registration, local user data, and related shortcuts.
5. Writes the `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` reinstall guard.
6. Writes `DisableBootToOfficeStart=1` for discovered Office versions and applications to skip the Office Start screen.

## Compatibility

- Windows 10, Windows 11, and Windows Server releases supporting Windows PowerShell 5.1 can run the one command out of the box.
- Windows 7 SP1 and Windows 8.1 require PowerShell 5.1 plus a system/.NET configuration that enables TLS 1.2; the command itself contains no pre-download protocol setup. Windows XP and Vista are not supported.
- x86/x64 Windows, 32/64-bit Office, alternate install paths, and system languages are handled through runtime discovery.
- Real-machine validation: Windows 11 Pro build 26100, Office Home 2024 x64 `16.0.20625.20232`, and OfficePLUS `4.4.0.22563`. Other versions are supported by discovery rather than claimed as individually tested.

## Boundaries

- Does not delete `C:\Program Files\Microsoft Office`, Office executables, licenses, or the `ClickToRun` service.
- Does not disable Office updates, OneDrive, Connected Experiences, the global telemetry switch, or account settings.
- If program-directory deletion fails, the matching uninstall registration is retained and the process returns a non-zero exit code. Remaining OfficePLUS uninstall entries are never reported as success.
- `InstallSuccess` is a community-verified interception method, not a public Microsoft API. A future distribution change may require an update.
- Microsoft may still show some non-personalized upgrade reminders. The script hides the most prominent Office Start screen without disruptively disabling cloud connectivity.

See [docs/INVESTIGATION.md](docs/INVESTIGATION.md) for evidence and limits, [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md) for compatibility details, and [docs/REFERENCES.md](docs/REFERENCES.md) plus [docs/DESIGN.md](docs/DESIGN.md) for sources and design rationale.

## Development and tests

```powershell
Set-Location .\tests
.\Invoke-Tests.ps1
```

GitHub Actions runs the tests on Windows with Windows PowerShell 5.1 and PowerShell 7.

## License

[MIT](LICENSE)
