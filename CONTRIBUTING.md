# Contributing

Thank you for helping improve compatibility.

## Before opening an issue

Run the latest script and attach only sanitized console output. Do not include usernames, computer names, Microsoft account addresses, product keys, full registry exports, or screenshots of personal documents.

Useful details:

- Windows edition, version, architecture, and PowerShell version.
- Office marketing name/version and whether it is Click-to-Run, MSI, 32-bit, or 64-bit.
- OfficePLUS version and source (Office update, official website, preinstalled).
- Exact script version/commit and sanitized error output.

## Pull requests

1. Keep the tool single-purpose: remove OfficePLUS, prevent its observed reinstall path, and suppress the Office Start screen.
2. Do not add destructive guesses for paths or registry keys. Every new deletion target needs evidence and an idempotent guard.
3. Preserve PowerShell 5.1 compatibility and ASCII-only runtime messages.
4. Do not add user steps or parameters: the only interaction is one English `y/N` prompt, followed by automatic UAC when the user accepts.
5. Add or update tests for parsing, matching, path safety, confirmation, elevation arguments, and idempotent registry writes.
6. Update `docs/INVESTIGATION.md` or `docs/REFERENCES.md` when behavior relies on a new version or external source.
7. Keep the English `README.md` and Chinese `README.zh-CN.md` materially equivalent when changing usage, safety boundaries, or limitations.
8. Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Invoke-Tests.ps1`.

By contributing, you agree that your contribution is licensed under the repository's MIT License.
