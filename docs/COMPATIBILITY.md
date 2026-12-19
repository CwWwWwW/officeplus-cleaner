# Compatibility

## Supported runtime

- Windows PowerShell 5.1 or newer.
- x86 and x64 Windows; registry access requests `Registry64` and `Registry32` separately and skips an unavailable view.
- Windows 7 SP1, Windows 8.1, Windows 10, Windows 11, and supported Windows Server releases that can run PowerShell 5.1.
- No PowerShell 7-only syntax, external modules, Python/Node.js, or runtime network access.
- The documented `irm` command downloads the text into memory. After the user enters `y` or `yes`, the script writes that exact current source to a temporary `.ps1` file, requests UAC, launches an elevated Windows PowerShell child with `-Confirmed` and `-NoElevate`, and removes the temporary file after the child exits.

## Discovery

| Target | Method |
| --- | --- |
| OfficePLUS uninstall records | `HKLM`/`HKCU`, 64/32-bit views, standard Uninstall keys; English/localized names containing `OfficePLUS`, plus path and command matching |
| Program directory | Parsed from `InstallLocation`, `DisplayIcon`, and `UninstallString`, plus `ProgramW6432`, `ProgramFiles`, and `ProgramFiles(x86)` candidates |
| Deletion safety | At least one relevant `.exe`/`.dll` must have `Authenticode Status=Valid` and a Microsoft Corporation signer subject |
| Services | `HKLM\SYSTEM\CurrentControlSet\Services`; display name, service name, or image path must match OfficePLUS or a validated root |
| Processes | Executable path beneath a validated root, or the specific `MSOfficePLUS.exe`/`MSOfficePLUSService.exe` name |
| Office versions | Numeric `<major>.0` subkeys under `Software\Microsoft\Office`; `16.0` is also recognized from Click-to-Run `Configuration` |
| Add-ins | Known Office app names plus every discovered numeric Office version, both views and hives |
| User data | Profile paths from `ProfileList`, plus the current profile; exact `OfficePLUS` subdirectories only |
| Start screen | Per discovered app/version `Options` and corresponding Office user-policy keys |

## Verified matrix

### Real-machine validation

- Windows 11 Pro build 26100.
- Microsoft Office Home 2024 x64, Click-to-Run, `16.0.20625.20232` during investigation.
- Microsoft OfficePLUS `4.4.0.22563` before cleanup.
- Windows PowerShell 5.1.
- Investigation removal and the 20-second no-return observation are recorded in [INVESTIGATION.md](INVESTIGATION.md).
- A non-elevated in-memory scriptblock run on the cleaned machine showed the single English `y/N` prompt. Entering `y` requested UAC, completed in the elevated child, and left no `OfficePlusCleaner-*.ps1` temporary file. Entering `n` canceled before elevation.

### Automated tests

- PowerShell 5.1 parsing.
- English, localized, and binary OfficePLUS matching.
- Microsoft signer matching and third-party rejection.
- Quoted/unquoted command parsing.
- Root resolution and sibling-prefix path protection.
- Numeric Office-version discovery and ordering.
- `y`, `YES`, `n`, and empty confirmation handling.
- `y`/`yes`-only continuation and `n`/empty cancellation.
- Idempotent DWORD registry writes on a temporary HKCU test key.

### Not individually validated

- Office 2016/2019/2021/365, 32-bit Office, Windows 7/8.1/10, non-English Windows, offline multi-user profiles, and future Office versions follow the discovery rules but were not physically run for every combination.

If a combination fails, open an issue with script version, Office name/version, architecture, Windows build, PowerShell version, and sanitized console output.

## Failure behavior

- Matching directory without a valid Microsoft signature: refused and reported.
- Locked file or service: reported; close Office, reboot if needed, and run again.
- Missing OfficePLUS: cleanup remains idempotent and still applies the guard/Start screen settings.
- User enters anything other than `y` or `yes`: exits immediately without UAC or changes.
- UAC canceled: stops before cleanup.
