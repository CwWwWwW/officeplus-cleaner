# Compatibility

## Supported runtime

- Windows PowerShell 5.1 or newer.
- x86 and x64 Windows; registry access is requested separately for `Registry64` and `Registry32` views, with unavailable views skipped.
- Windows 7 SP1, Windows 8.1, Windows 10, Windows 11, and supported Windows Server releases that can run PowerShell 5.1.
- No PowerShell 7-only syntax, no external modules, no Python/Node.js, and no network access at runtime.
- The documented `irm` entry downloads once to memory. A real cleanup writes that exact in-memory source to a temporary `.ps1` file and starts an elevated Windows PowerShell child through UAC, forwarding `-LogPath`, `-Restore`, and the skip switches. The temporary file is removed after the child exits.

Windows XP and Vista are not supported because PowerShell 5.1 and the observed Click-to-Run distribution model do not apply to them.

## What is discovered dynamically

| Target | Discovery method |
| --- | --- |
| OfficePLUS uninstall records | `HKLM`/`HKCU`, 64/32-bit views, standard Uninstall keys; English and localized display names containing `OfficePLUS`, plus path/command matching |
| Program directory | Parsed from `InstallLocation`, `DisplayIcon`, and `UninstallString`, plus `ProgramW6432`, `ProgramFiles`, and `ProgramFiles(x86)` candidates |
| Whether deletion is safe | At least one relevant `.exe`/`.dll` in the directory must have `Authenticode Status=Valid` and a Microsoft Corporation signer subject |
| Services | Scanned under `HKLM\SYSTEM\CurrentControlSet\Services`; display name, service name, or image path must match OfficePLUS or a validated root |
| Processes | Executable path must be beneath a validated root, or the process name must be the specific `MSOfficePLUS.exe`/`MSOfficePLUSService.exe` |
| Office versions | Numeric `<major>.0` subkeys under `Software\Microsoft\Office` in both hives and views; `16.0` is also recognized from Click-to-Run `Configuration` |
| Add-ins | Known Office app names plus every discovered numeric Office version, both registry views and hives |
| User data | Profile paths from `ProfileList`, plus the current profile; exact `OfficePLUS` subdirectories only |
| Start screen | Per installed app/version `Options` keys and the corresponding Office user policy key |

## Verified matrix

### Real-machine validation

- Windows 11 Pro build 26100.
- Microsoft Office Home 2024 x64, Click-to-Run, `16.0.20625.20232` during the investigation.
- Microsoft OfficePLUS `4.4.0.22563` before cleanup.
- Windows PowerShell 5.1.
- The investigation removed that OfficePLUS installation and verified no return after Office app launches. The final generalized script was then run with `-WhatIf` on the cleaned machine and discovered Office 15.0/16.0 with no OfficePLUS artifacts. OfficePLUS was deliberately not reinstalled solely to re-run the destructive path.
- A non-elevated in-memory scriptblock run on the cleaned Windows 11 machine requested UAC, completed in an elevated child, forwarded a `-LogPath` containing spaces, produced the expected transcript markers, and left no `OfficePlusCleaner-*.ps1` temporary file.

### Automated tests in this repository

The dependency-free test runner checks:

- PowerShell 5.1 parsing.
- English, localized, and binary OfficePLUS name matching.
- Microsoft signer subject matching and third-party rejection.
- Quoted/unquoted command path parsing.
- Root resolution and sibling-prefix path protection.
- Numeric Office-version discovery.
- State merge behavior under repeated runs.
- Actual `-WhatIf` non-mutation behavior.
- DWORD registry write on a temporary HKCU test key.

### Not individually validated

- Office 2016/2019/2021/365, 32-bit Office, Windows 7/8.1/10, non-English Windows, multi-user machines with offline profiles, and future Office versions are supported by the discovery design but have not been physically run for every combination.

If a combination fails, open an issue with the script version, Office marketing name/version, architecture, Windows build, and sanitized `-WhatIf` output.

## Refusal and failure behavior

- Matching directory without a valid Microsoft signature: refused and reported.
- Locked file or service: reported; reboot and rerun after closing Office.
- Missing OfficePLUS: cleanup is idempotent and continues with optional Start screen/reinstall-guard actions.
- Non-admin normal run: requests UAC elevation automatically. Canceling UAC stops before cleanup; `-WhatIf` remains non-elevated and read-only.
- `-NoElevate` is an internal recursion guard used by the elevated child; running it directly without administrator rights causes the normal administrator-rights error.
- Existing malformed state file: stops instead of overwriting the previous restore data.
