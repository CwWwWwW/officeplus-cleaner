#requires -Version 5.1
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$cleanerPath = Join-Path $repoRoot 'Remove-OfficePlus.ps1'
$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Name)
    if ($Condition) {
        $script:Passed++
        Write-Host "PASS  $Name"
    } else {
        $script:Failed++
        Write-Host "FAIL  $Name" -ForegroundColor Red
    }
}

function Assert-Equal {
    param($Expected, $Actual, [string]$Name)
    Assert-True -Condition ($Expected -eq $Actual) -Name $Name
}

$tokens = $null
$parseErrors = $null
[System.Management.Automation.Language.Parser]::ParseFile($cleanerPath, [ref]$tokens, [ref]$parseErrors) | Out-Null
Assert-Equal -Expected 0 -Actual @($parseErrors).Count -Name 'Cleaner script parses with PowerShell 5.1'

$env:OFFICEPLUS_CLEANER_TEST_MODE = '1'
try {
    . $cleanerPath
} finally {
    Remove-Item Env:OFFICEPLUS_CLEANER_TEST_MODE -ErrorAction SilentlyContinue
}

Assert-True -Condition (Test-MicrosoftSignerSubject 'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US') -Name 'Recognizes Microsoft signer subject'
Assert-True -Condition (-not (Test-MicrosoftSignerSubject 'CN=Example Ltd, O=Example Ltd')) -Name 'Rejects third-party signer subject'
Assert-True -Condition (Test-OfficePlusText 'Microsoft OfficePLUS') -Name 'Matches English product name'
Assert-True -Condition (Test-OfficePlusText ([string]([char]0x5FAE) + [char]0x8F6F + 'OfficePLUS')) -Name 'Matches localized product name containing OfficePLUS'
Assert-True -Condition (Test-OfficePlusText 'MSOfficePLUSService.exe') -Name 'Matches service binary name'
Assert-True -Condition (-not (Test-OfficePlusText 'Microsoft Office')) -Name 'Does not classify Microsoft Office itself'
Assert-True -Condition (-not (Test-OfficePlusText 'WPS Office')) -Name 'Does not classify other Office suites'

$entry = [pscustomobject]@{
    DisplayName = 'Microsoft OfficePLUS'
    InstallLocation = 'C:\Program Files\Microsoft OfficePLUS'
    UninstallString = '"C:\Program Files\Microsoft OfficePLUS\4.0\Uninst.exe"'
    DisplayIcon = ''
}
Assert-True -Condition (Test-OfficePlusUninstallEntry $entry) -Name 'Recognizes OfficePLUS uninstall entry'

Assert-Equal -Expected 'C:\Program Files\OfficePLUS\Uninst.exe' -Actual (Get-CommandExecutablePath '"C:\Program Files\OfficePLUS\Uninst.exe" /quiet') -Name 'Parses quoted executable path'
Assert-Equal -Expected 'C:\Program Files\OfficePLUS\Uninst.exe' -Actual (Get-CommandExecutablePath 'C:\Program Files\OfficePLUS\Uninst.exe /quiet') -Name 'Parses unquoted executable path'
Assert-Equal -Expected 'C:\Program Files\Microsoft OfficePLUS' -Actual (Get-OfficePlusRootFromPath 'C:\Program Files\Microsoft OfficePLUS\4.4\addin\MSOfficePLUSService.exe') -Name 'Resolves OfficePLUS root from a nested binary'
Assert-Equal -Expected '"C:\Program Files\Office Plus\script.ps1"' -Actual (ConvertTo-ProcessArgument 'C:\Program Files\Office Plus\script.ps1') -Name 'Quotes paths passed to the elevated PowerShell process'

Assert-True -Condition (Test-PathEqualOrUnder -Path 'C:\Program Files\Microsoft OfficePLUS\4.0\x.exe' -Root 'C:\Program Files\Microsoft OfficePLUS') -Name 'Accepts paths beneath the target root'
Assert-True -Condition (-not (Test-PathEqualOrUnder -Path 'C:\Program Files\Microsoft OfficePLUSBackup\x.exe' -Root 'C:\Program Files\Microsoft OfficePLUS')) -Name 'Rejects sibling paths sharing a prefix'

$versions = @(Get-InstalledOfficeVersions)
Assert-True -Condition (@($versions | Where-Object { $_ -notmatch '^\d+\.0$' }).Count -eq 0) -Name 'Office version discovery returns only numeric version keys'
Assert-True -Condition ([string]::IsNullOrWhiteSpace(($versions -join '')) -or $versions.Count -eq 1 -or ([version]$versions[0] -ge [version]$versions[1])) -Name 'Office versions are sorted newest first'

$tempDir = Join-Path ([IO.Path]::GetTempPath()) ('officeplus-cleaner-tests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
$oldStatePath = $script:StatePath
$oldState = $script:State
try {
    $script:StatePath = Join-Path $tempDir 'state.json'
    $script:State = [pscustomobject]@{ SchemaVersion = 1; CreatedUtc = [DateTime]::UtcNow.ToString('o'); RegistryEntries = @() }
    $info = [pscustomobject]@{ KeyExists = $true; ValueExists = $true; Kind = 'DWord'; Value = 0 }
    Record-RegistryOriginal -Hive HKCU -ViewName Registry64 -SubKey 'Software\Example\Options' -Name 'Flag' -Info $info
    $info2 = [pscustomobject]@{ KeyExists = $true; ValueExists = $true; Kind = 'DWord'; Value = 1 }
    Record-RegistryOriginal -Hive HKCU -ViewName Registry64 -SubKey 'Software\Example\Options' -Name 'Flag' -Info $info2
    Assert-Equal -Expected 1 -Actual @($script:State.RegistryEntries).Count -Name 'State keeps the first original value when a value is changed twice'
    Assert-Equal -Expected 0 -Actual $script:State.RegistryEntries[0].Value -Name 'State does not overwrite the captured original with a later value'

    # Start a clean snapshot before exercising real temporary registry values.
    $script:State.RegistryEntries = @()
    if (Test-Path -LiteralPath $script:StatePath) { Remove-Item -LiteralPath $script:StatePath -Force }

    $testSubKey = 'Software\OfficePlusCleanerTests\' + [Guid]::NewGuid().ToString('N')
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, [Microsoft.Win32.RegistryView]::Registry64)
    try {
        $WhatIfPreference = $true
        Set-RegistryValue -Hive HKCU -ViewName Registry64 -SubKey $testSubKey -Name 'Flag' -Kind DWord -Value 1
        $WhatIfPreference = $false
        $key = $root.OpenSubKey($testSubKey, $false)
        Assert-True -Condition ($null -eq $key) -Name 'WhatIf does not create a registry value'
        if ($null -ne $key) { $key.Dispose() }

        Set-RegistryValue -Hive HKCU -ViewName Registry64 -SubKey $testSubKey -Name 'Flag' -Kind DWord -Value 1
        $check = Get-RegistryValueInfo -BaseKey $root -SubKey $testSubKey -Name 'Flag'
        Assert-True -Condition ($check.ValueExists -and $check.Value -eq 1) -Name 'Set-RegistryValue writes the requested DWORD value'
        Assert-True -Condition (Test-Path -LiteralPath $script:StatePath) -Name 'State file is created after the first real mutation'

        Restore-OriginalRegistry
        $restored = Get-RegistryValueInfo -BaseKey $root -SubKey $testSubKey -Name 'Flag'
        Assert-True -Condition (-not $restored.ValueExists) -Name 'Restore removes a value that did not exist before cleanup'
        $restoredKey = $root.OpenSubKey($testSubKey, $false)
        Assert-True -Condition ($null -eq $restoredKey) -Name 'Restore removes a key that did not exist before cleanup'
        if ($null -ne $restoredKey) { $restoredKey.Dispose() }
    } finally {
        $WhatIfPreference = $false
        try { $root.DeleteSubKeyTree('Software\OfficePlusCleanerTests', $false) } catch { }
        $root.Dispose()
    }
} finally {
    $script:StatePath = $oldStatePath
    $script:State = $oldState
    if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force }
}

Write-Host ""
Write-Host "Tests: $script:Passed passed, $script:Failed failed"
if ($script:Failed -gt 0) { exit 1 }
exit 0
