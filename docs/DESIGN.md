# Design rationale from comparable public repositories

Repository metadata and READMEs were read through the GitHub API on 2026-12-19. Star counts are snapshots and will change. No code or prose was copied; this document records which observable repository patterns influenced this project's structure.

## References examined

| Repository | GitHub API snapshot | Observed public structure |
| --- | --- | --- |
| [Raphire/Win11Debloat](https://github.com/Raphire/Win11Debloat) | ~66,110 stars, MIT, active | Clear warning and problem statement; Quick, Traditional, and Advanced usage paths; command-line interface documentation; separate `Scripts`, `Regfiles`, `Tests`, `Tools`, `.github` issue templates, security policy, and test/release workflows |
| [ChrisTitusTech/winutil](https://github.com/ChrisTitusTech/winutil) | ~68,246 stars, MIT, active | Quick Start near the top; explicit statement that Administrator is required for system-wide changes; separation of functions/config/docs/tests and release automation |
| [xM4ddy/OFGB](https://github.com/xM4ddy/OFGB) | ~7,515 stars, Unlicense, active | Narrow single-purpose tool; starts with the specific observed problem; credits registry-key research before downloads/build instructions; short Downloads, Building, Contributions, and Notes sections |
| [Disassembler0/Win10-Initial-Setup-Script](https://github.com/Disassembler0/Win10-Initial-Setup-Script) | ~4,618 stars, MIT, archived | Explicit contribution rules for repeatable functions, opposite/revert functions, registry key handling, input hiding, presets, and transcript logging |

## Patterns adopted

### 1. State the problem and non-goals first

OFGB and Win11Debloat put the concrete problem near the top and do not present the script as a general Windows optimizer. OfficePLUS Cleaner therefore says immediately that OfficePLUS is a signed Microsoft-affiliated add-in, that the tool removes it, and that Office, licensing, updates, and account settings remain intact.

### 2. Make safe preview the first command

OFGB documents what registry changes the tool makes, and Disassembler0 emphasizes predictable, idempotent functions. This repository exposes native PowerShell `-WhatIf` through `ShouldProcess` before any mutation and performs read-only discovery first. The preview can run as a standard user; actual changes require elevation.

### 3. Keep one direct user entry without hiding privilege escalation

Win11Debloat separates Quick, Traditional, and Advanced methods, and several popular Windows tools expose a PowerShell bootstrap. This project keeps one user-facing `irm` entry as requested: `irm` downloads the text, `[scriptblock]::Create(...)` preserves real script parameters, and `-WhatIf` still provides a readable preview before execution. A real run automatically requests UAC, saves the exact current source to a temporary `.ps1`, runs it in an elevated Windows PowerShell child, forwards parameters, and removes the temporary file. Pinning a release tag in the URL gives an auditable fixed version without keeping a second download workflow in the README.

### 4. Use real PowerShell parameters and idempotence

Win11Debloat and winutil expose documented automation parameters. This script provides `-Restore`, `-SkipReinstallGuard`, `-SkipStartScreen`, `-LogPath`, plus standard `-WhatIf` and `-Confirm`. Repeated runs read current state first; an existing value is not rewritten as a no-op; the first original value is preserved in the restore snapshot.

### 5. Provide a rollback boundary

Disassembler0 requires revert functions and repeatability. File deletion cannot be undone by this tool, but registry changes can. The script records each modified value before the first mutation, stores it under `%ProgramData%\OfficePlusCleaner\state.json`, and implements `-Restore` without pretending to reinstall OfficePLUS.

### 6. Separate code, evidence, tests, and public metadata

Win11Debloat keeps scripts, tests, templates, and workflows in distinct paths, while winutil separates functions/config/docs. This repository uses:

- the repository root for the single runnable artifact.
- `docs/` for evidence, compatibility, sources, and design decisions.
- `tests/` for dependency-free tests.
- `.github/` for CI, issue forms, and security reporting.

### 7. Treat evidence levels explicitly

OFGB credits external registry research. OfficePLUS Cleaner distinguishes:

- Direct local observations: signatures, registry keys, services, add-ins, REA metadata/CIL.
- Official product documentation: Office options and Microsoft recommendation behavior.
- Community workaround: the `InstallSuccess` marker, including the fact that REA did not find a literal match in `OfficeClickToRun.exe`.
- Compatibility-by-design: dynamic discovery and architecture, not a claim of universal physical testing.

## Project-specific choices not copied from the references

- **Signature gate:** directories matching `OfficePLUS` are not deleted unless an Authenticode-valid Microsoft Corporation signer is found.
- **No updater shutdown:** unlike blunt debloat recipes, the script preserves Office Click-to-Run updates and instead sets the documented community marker for OfficePLUS only.
- **No disabled connected experiences:** cloud recommendations are separated from the plugin. The tool does not break activation, OneDrive, Copilot, or other connected features to chase every Microsoft prompt.
- **No GUI automation:** the observed uninstaller creates renamed interactive processes, so the script uses deterministic component removal rather than clicking custom-drawn windows.
- **No machine-specific constants:** Office versions, install roots, profiles, and registry views are discovered at runtime.

## Material limitations of this comparison

The referenced projects cover broader Windows customization surfaces and have large contributor/testing communities. OfficePLUS Cleaner starts narrower and has one recorded real-machine validation matrix. Star count is not used as evidence of correctness; it only establishes that these are widely used public references with inspectable repository practices.
