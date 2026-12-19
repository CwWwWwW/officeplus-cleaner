## Problem and evidence

Describe the Windows/Office version or cleanup behavior being changed and link the evidence.

## Safety

- [ ] No unverified wildcard deletion or machine-specific path was added.
- [ ] The only user interaction remains one English `y/N` prompt and automatic UAC.
- [ ] New mutations are idempotent and stay behind signature/path safety checks.
- [ ] Runtime messages remain ASCII and PowerShell 5.1 compatible.

## Validation

List the exact tests and sanitized real-machine checks performed. State what was not tested.
