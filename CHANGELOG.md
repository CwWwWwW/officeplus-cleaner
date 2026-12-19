# Changelog

All notable changes are documented here. The project follows [Semantic Versioning](https://semver.org/).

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
