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
Assert-True -Condition (Test-OfficePlusText 'OfficePLUS') -Name 'Matches exact no-space product token'
Assert-True -Condition (-not (Test-OfficePlusText 'Microsoft Office')) -Name 'Does not classify Microsoft Office itself'
Assert-True -Condition (-not (Test-OfficePlusText 'WPS Office')) -Name 'Does not classify other Office suites'
Assert-True -Condition (-not (Test-OfficePlusText 'Acme Office Plus Service')) -Name 'Does not match unrelated Office Plus text with a space'
Assert-True -Condition (Test-OfficePlusServiceImageName 'C:\Program Files\Microsoft OfficePLUS\MSOfficePLUSService.exe') -Name 'Recognizes the observed OfficePLUS service image name'
Assert-True -Condition (-not (Test-OfficePlusServiceImageName 'C:\Windows\System32\svchost.exe')) -Name 'Rejects a signed host executable as an orphan OfficePLUS service image'

$entry = [pscustomobject]@{
    DisplayName = 'Microsoft OfficePLUS'
    InstallLocation = 'C:\Program Files\Microsoft OfficePLUS'
    UninstallString = '"C:\Program Files\Microsoft OfficePLUS\4.0\Uninst.exe"'
    DisplayIcon = ''
}
Assert-True -Condition (Test-OfficePlusUninstallEntry $entry) -Name 'Recognizes OfficePLUS uninstall entry'
$unrelatedEntry = [pscustomobject]@{ DisplayName = 'Acme Office Plus'; InstallLocation = 'C:\Tools\Office Plus'; UninstallString = ''; DisplayIcon = '' }
Assert-True -Condition (-not (Test-OfficePlusUninstallEntry $unrelatedEntry)) -Name 'Rejects unrelated Office Plus uninstall entries'

Assert-Equal -Expected 'C:\Program Files\OfficePLUS\Uninst.exe' -Actual (Get-CommandExecutablePath '"C:\Program Files\OfficePLUS\Uninst.exe" /quiet') -Name 'Parses quoted executable path'
Assert-Equal -Expected 'C:\Program Files\OfficePLUS\Uninst.exe' -Actual (Get-CommandExecutablePath 'C:\Program Files\OfficePLUS\Uninst.exe /quiet') -Name 'Parses unquoted executable path'
Assert-Equal -Expected 'C:\Program Files\Microsoft OfficePLUS' -Actual (Get-OfficePlusRootFromPath 'C:\Program Files\Microsoft OfficePLUS\4.4\addin\MSOfficePLUSService.exe') -Name 'Resolves OfficePLUS root from a nested binary'
Assert-Equal -Expected '"C:\Program Files\Office Plus\script.ps1"' -Actual (ConvertTo-ProcessArgument 'C:\Program Files\Office Plus\script.ps1') -Name 'Quotes paths passed to the elevated PowerShell process'
Assert-Equal -Expected 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/v1.0.5/Remove-OfficePlus.ps1' -Actual (Get-InvocationScriptUrl -Text "irm 'https://raw.githubusercontent.com/CwWwWwW/officeplus-cleaner/v1.0.5/Remove-OfficePlus.ps1' | iex") -Name 'Extracts the script URL from literal irm pipeline invocation'
Assert-Equal -Expected $script:ReleaseScriptUrl -Actual (Get-InvocationScriptUrl -Text "irm '$script:CanonicalScriptUrl' | iex") -Name 'Maps mutable main URL to the immutable release URL for elevation'
Assert-Equal -Expected $script:ReleaseScriptUrl -Actual (Get-InvocationScriptUrl -Text 'Get-Content .\Remove-OfficePlus.ps1 | iex') -Name 'Falls back to the immutable release URL when no source URL is present'
$elevatedIex = Get-ElevatedIexCommand -Url 'https://example.test/Remove-OfficePlus.ps1'
Assert-True -Condition ($elevatedIex.StartsWith('$global:__OfficePlusCleanerConfirmed = $true;')) -Name 'Elevated IEX command carries the already-confirmed flag'
Assert-True -Condition ($elevatedIex.EndsWith("irm 'https://example.test/Remove-OfficePlus.ps1' | iex")) -Name 'Elevated IEX command re-downloads the exact source URL'

Assert-True -Condition (Test-PathEqualOrUnder -Path 'C:\Program Files\Microsoft OfficePLUS\4.0\x.exe' -Root 'C:\Program Files\Microsoft OfficePLUS') -Name 'Accepts paths beneath the target root'
Assert-True -Condition (-not (Test-PathEqualOrUnder -Path 'C:\Program Files\Microsoft OfficePLUSBackup\x.exe' -Root 'C:\Program Files\Microsoft OfficePLUS')) -Name 'Rejects sibling paths sharing a prefix'
$normalTree = Join-Path ([IO.Path]::GetTempPath()) ('officeplus-reparse-test-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path (Join-Path $normalTree 'child') -Force | Out-Null
Set-Content -LiteralPath (Join-Path $normalTree 'child\file.txt') -Value 'test'
try {
    Assert-True -Condition (-not (Test-DirectoryTreeHasReparsePoint -Path $normalTree)) -Name 'Accepts a normal directory tree without reparse points'
} finally {
    Remove-Item -LiteralPath $normalTree -Recurse -Force
}
$missingTree = Join-Path ([IO.Path]::GetTempPath()) ('officeplus-missing-' + [Guid]::NewGuid().ToString('N'))
Assert-True -Condition (Remove-DirectorySafe -Path $missingTree -Description 'a nonexistent test directory') -Name 'Treats an already-absent directory as successfully removed'

$versions = @(Get-InstalledOfficeVersions)
Assert-True -Condition (@($versions | Where-Object { $_ -notmatch '^\d+\.0$' }).Count -eq 0) -Name 'Office version discovery returns only numeric version keys'
Assert-True -Condition ([string]::IsNullOrWhiteSpace(($versions -join '')) -or $versions.Count -eq 1 -or ([version]$versions[0] -ge [version]$versions[1])) -Name 'Office versions are sorted newest first'

Assert-True -Condition (Test-IsConfirmationAccepted 'y') -Name 'Accepts lowercase y confirmation'
Assert-True -Condition (Test-IsConfirmationAccepted 'YES') -Name 'Accepts uppercase YES confirmation'
Assert-True -Condition (-not (Test-IsConfirmationAccepted 'n')) -Name 'Rejects n confirmation'
Assert-True -Condition (-not (Test-IsConfirmationAccepted '')) -Name 'Defaults empty confirmation to no'

$testSubKey = 'Software\OfficePlusCleanerTests\' + [Guid]::NewGuid().ToString('N')
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, [Microsoft.Win32.RegistryView]::Registry64)
try {
    Set-RegistryValue -Hive HKCU -ViewName Registry64 -SubKey $testSubKey -Name 'Flag' -Kind DWord -Value 1
    $check = Get-RegistryValueInfo -BaseKey $root -SubKey $testSubKey -Name 'Flag'
    Assert-True -Condition ($check.ValueExists -and $check.Value -eq 1) -Name 'Set-RegistryValue writes the requested DWORD value'
    Set-RegistryValue -Hive HKCU -ViewName Registry64 -SubKey $testSubKey -Name 'Flag' -Kind DWord -Value 1
    $checkAgain = Get-RegistryValueInfo -BaseKey $root -SubKey $testSubKey -Name 'Flag'
    Assert-True -Condition ($checkAgain.ValueExists -and $checkAgain.Value -eq 1) -Name 'Set-RegistryValue is idempotent for an existing value'
    Set-RegistryValue -Hive HKCU -ViewName Registry64 -SubKey $testSubKey -Name 'Marker' -Kind String -Value ''
    $marker = Get-RegistryValueInfo -BaseKey $root -SubKey $testSubKey -Name 'Marker'
    Assert-True -Condition ($marker.ValueExists -and $marker.Kind -eq 'String' -and $marker.Value -eq '') -Name 'Set-RegistryValue writes an empty REG_SZ guard value'
} finally {
    try { $root.DeleteSubKeyTree('Software\OfficePlusCleanerTests', $false) } catch { }
    $root.Dispose()
}

Write-Host ""
Write-Host "Tests: $script:Passed passed, $script:Failed failed"
if ($script:Failed -gt 0) { exit 1 }
exit 0
