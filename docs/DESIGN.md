# Design rationale from comparable public repositories

Repository metadata and READMEs were inspected through the GitHub API on 2026-12-19. Star counts are snapshots and change over time. No code or prose was copied.

## References examined

| Repository | Snapshot | Observed practice |
| --- | --- | --- |
| [Raphire/Win11Debloat](https://github.com/Raphire/Win11Debloat) | ~66,110 stars, MIT, active | Warning/problem first; short quick path; separate tests, regfiles, issue templates, security policy, and workflows |
| [ChrisTitusTech/winutil](https://github.com/ChrisTitusTech/winutil) | ~68,246 stars, MIT, active | Quick Start near the top; explicit Administrator requirement; modular functions/config/docs/tests |
| [xM4ddy/OFGB](https://github.com/xM4ddy/OFGB) | ~7,515 stars, Unlicense, active | One narrow problem; credits and sources before usage; concise project description |
| [Disassembler0/Win10-Initial-Setup-Script](https://github.com/Disassembler0/Win10-Initial-Setup-Script) | ~4,618 stars, MIT, archived | Repeatable functions, explicit registry handling, input/output discipline, automated syntax checks |

## Patterns applied

### Problem and non-goals first

OFGB and Win11Debloat put the concrete problem near the top. OfficePLUS Cleaner states immediately that OfficePLUS is a Microsoft-signed add-in and that Office, licensing, updates, and account settings are left intact.

### One direct user path

The repository provides one literal usage command: `irm '<url>' | iex`. There is no preview command, manual download step, administrator-terminal instruction, option list, or restore command. The script asks a single English `y/N` question. Only `y`/`yes` continues.

### Elevation is automatic but explicit

After the user answers `y`, the script requests Windows UAC. Because `Invoke-Expression` does not expose the downloaded body directly as text, the script extracts the URL from the outer `irm ... | iex` command, maps the official mutable `main` URL to the immutable release URL, starts an elevated Windows PowerShell child, and has that child download that fixed URL. A process-local global flag marks confirmation as already given, so the question is not repeated. The original PowerShell window stays open.

### Idempotence and safety replace extra interaction

Disassembler0 emphasizes repeatable PowerShell functions and careful registry access. This script performs no-op detection before writing values, uses exact paths and keys, scans both registry views, and requires a valid Microsoft signature before deleting a matching install directory. Those checks replace additional confirmation screens while keeping failures explicit.

### Small project layout

The runnable script remains at the repository root. Evidence, compatibility notes, tests, CI, issue forms, and security reporting stay separate so the user has one command while contributors still have an auditable project.

### Evidence levels are stated

The documentation separates:

- Direct observations: signatures, registry keys, services, add-ins, REA metadata/CIL.
- Official product documentation: Office options and Microsoft recommendation behavior.
- Community workaround: the `InstallSuccess` marker, including the fact that REA did not find a literal match in `OfficeClickToRun.exe`.
- Compatibility-by-design: dynamic discovery and architecture, not universal physical testing.

## Project-specific choices

- Signature gate before directory deletion.
- Office updates remain enabled; only the OfficePLUS community marker is written.
- Connected Experiences and account privacy are not disabled.
- No GUI automation; the observed custom uninstaller is not invoked.
- No machine-specific paths, versions, usernames, or locale-dependent window titles.

Star count is not treated as evidence of correctness. The references establish which maintainable practices are common in widely used public Windows cleanup projects.
