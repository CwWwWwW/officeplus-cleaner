# Changelog

All notable changes are documented here. The project follows [Semantic Versioning](https://semver.org/).

## [1.0.7] - 2026-12-19

### Changed

- Made English the default GitHub `README.md`.
- Moved the complete Chinese documentation to `README.zh-CN.md`.
- Changed language navigation order to `English | 简体中文`.
- Updated release archives to include the English and Chinese README files.

## [1.0.6] - 2026-12-19

### Fixed

- Fixed automatic elevation for the literal `irm '...' | iex` command. The script extracts the invoked URL and has the elevated child re-download the same fixed URL with a process-local already-confirmed flag, so the `y/N` prompt appears only once.
- Tightened product-name matching to `OfficePLUS` without whitespace, preventing unrelated `Office Plus` services from matching.
- Services outside a validated OfficePLUS directory are now removed only when their executable carries a valid Microsoft signature.
- Directory deletion returns success or failure; failed program-directory removal retains the matching uninstall entry and produces a non-zero exit.
- Orphaned OfficePLUS uninstall entries are cleaned, and any remaining uninstall entry is now a hard failure instead of a false success.
- Official `main` execution maps the elevated child to the immutable `v1.0.6` release URL, avoiding code changes between confirmation and elevation.
- Removed an assignment to PowerShell's automatic `$profile` variable and added reparse-point refusal before recursive deletion.

### Changed

- The README usage is now exactly one command: `irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/main/Remove-OfficePlus.ps1' | iex`.
- Removed the TLS setup line and `[scriptblock]::Create(...)` wrapper from user instructions.
- Corrected compatibility documentation: Windows 10/11 work out of the box; Windows 7 SP1/8.1 require an existing system/.NET TLS 1.2 configuration for the exact one-line command.

### Added

- Source-URL extraction tests for literal `irm ... | iex` invocation.
- Local-HTTP end-to-end validation of `n` cancellation, `y` UAC elevation, child re-download, and single-prompt execution.

## [1.0.4] - 2026-12-19

### Changed

- Simplified the entire user flow to one `irm` command.
- Replaced previews, options, logging arguments, skip switches, and restore commands with one English `y/N` confirmation.
- `y` or `yes` now directly requests UAC and runs the cleanup; `n`, other input, or Enter cancels without elevation.
- Removed the state/restore subsystem, `-WhatIf`, `-Confirm`, `-LogPath`, `-Restore`, and skip parameters from the script surface.

### Added

- Confirmation parsing tests for `y`, `YES`, `n`, and empty input.

## [1.0.3] - 2026-12-19

### Added

- Automatic UAC elevation for `irm`/in-memory script execution and local script execution.
- Parameter forwarding for `-Restore`, skip switches, `-Confirm`, `-Verbose`, and an absolute `-LogPath` across the elevation boundary.

### Changed

- User instructions now keep a single `irm` entry path in both Chinese and English.
- Real cleanup runs from a standard PowerShell window and automatically opens an elevated child process; `-WhatIf` remains non-elevated and read-only.

## [1.0.2] - 2026-12-19

### Added

- `irm` preview and execution examples in both the Chinese and English READMEs.
- TLS 1.2 setup and release-tag pinning guidance for compatible Windows PowerShell environments.

## [1.0.1] - 2026-12-19

### Added

- A complete English README with matching usage, parameters, safety boundaries, evidence, and limitations.
- Language navigation between the Chinese and English README files.

### Changed

- Release archives now include both README files.
- Contribution guidance now requires the two READMEs to remain materially equivalent.

## [1.0.0] - 2026-12-19

### Added

- Cross-version, 32/64-bit registry discovery for OfficePLUS installations, services, add-ins, and Office versions.
- Microsoft Authenticode validation before deleting an OfficePLUS-looking installation directory.
- `-WhatIf`, `-Confirm`, `-LogPath`, `-SkipReinstallGuard`, `-SkipStartScreen`, and `-Restore`.
- Registry state capture for reversible setting changes.
- Automatic Office Start screen suppression for discovered installed Office apps.
- Dependency-free test runner and Windows GitHub Actions CI.
- Sanitized investigation report, compatibility notes, references, and design rationale.

[1.0.0]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.0
[1.0.1]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.1
[1.0.2]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.2
[1.0.3]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.3
[1.0.4]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.4
[1.0.6]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.6
[1.0.7]: https://github.com/CwWwWwW/officeplus-cleaner/releases/tag/v1.0.7
