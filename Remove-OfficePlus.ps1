#requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$NoElevate,
    [switch]$Confirmed
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:InvocationScriptPath = $PSCommandPath
$script:InvocationSourceText = $null
if ([string]::IsNullOrWhiteSpace($script:InvocationScriptPath)) {
    try { $script:InvocationSourceText = $MyInvocation.MyCommand.ScriptBlock.ToString() } catch { }
}

$script:OfficeApps = @(
    'Access', 'Excel', 'OneNote', 'Outlook', 'PowerPoint',
    'Project', 'Publisher', 'Visio', 'Word'
)
$script:Failures = New-Object 'System.Collections.Generic.List[string]'

function Write-Info {
    param([Parameter(Mandatory = $true)][string]$Message)
    Write-Host "[officeplus-cleaner] $Message"
}

function Add-Failure {
    param([Parameter(Mandatory = $true)][string]$Message)
    $script:Failures.Add($Message) | Out-Null
    Write-Host "[officeplus-cleaner] ERROR: $Message" -ForegroundColor Red
}

function Test-IsConfirmationAccepted {
    param([AllowNull()][string]$Response)
    if ([string]::IsNullOrWhiteSpace($Response)) { return $false }
    return [bool]($Response.Trim() -match '^(?i:y|yes)$')
}

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Convert-ToRegistryView {
    param([Parameter(Mandatory = $true)][string]$Name)
    switch ($Name) {
        'Registry64' { return [Microsoft.Win32.RegistryView]::Registry64 }
        'Registry32' { return [Microsoft.Win32.RegistryView]::Registry32 }
        default { return [Microsoft.Win32.RegistryView]::Default }
    }
}

function Convert-ToRegistryHive {
    param([Parameter(Mandatory = $true)][string]$Hive)
    switch ($Hive) {
        'HKLM' { return [Microsoft.Win32.RegistryHive]::LocalMachine }
        'HKCU' { return [Microsoft.Win32.RegistryHive]::CurrentUser }
        'HKCR' { return [Microsoft.Win32.RegistryHive]::ClassesRoot }
        'HKU'  { return [Microsoft.Win32.RegistryHive]::Users }
        default { throw "Unsupported registry hive: $Hive" }
    }
}

function Get-RegistryContexts {
    param([string[]]$Hives = @('HKLM', 'HKCU'))
    $contexts = @()
    foreach ($hive in $Hives) {
        foreach ($viewName in @('Registry64', 'Registry32')) {
            try {
                $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
                    (Convert-ToRegistryHive $hive),
                    (Convert-ToRegistryView $viewName)
                )
                $contexts += [pscustomobject]@{
                    Hive = $hive
                    ViewName = $viewName
                    Base = $base
                }
            } catch {
                Write-Verbose "Registry view $viewName is unavailable for ${hive}: $($_.Exception.Message)"
            }
        }
    }
    return $contexts
}

function Close-RegistryContexts {
    param([object[]]$Contexts)
    foreach ($context in $Contexts) {
        if ($null -ne $context -and $null -ne $context.Base) {
            try { $context.Base.Dispose() } catch { }
        }
    }
}

function Get-RegistryValueInfo {
    param(
        [Parameter(Mandatory = $true)]$BaseKey,
        [Parameter(Mandatory = $true)][string]$SubKey,
        [Parameter(Mandatory = $true)][string]$Name
    )
    $key = $null
    try {
        $key = $BaseKey.OpenSubKey($SubKey, $false)
        if ($null -eq $key) {
            return [pscustomobject]@{ KeyExists = $false; ValueExists = $false; Kind = $null; Value = $null }
        }
        $exists = @($key.GetValueNames()) -contains $Name
        if (-not $exists) {
            return [pscustomobject]@{ KeyExists = $true; ValueExists = $false; Kind = $null; Value = $null }
        }
        return [pscustomobject]@{
            KeyExists = $true
            ValueExists = $true
            Kind = $key.GetValueKind($Name).ToString()
            Value = $key.GetValue($Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        }
    } finally {
        if ($null -ne $key) { $key.Dispose() }
    }
}

function Set-RegistryValue {
    param(
        [Parameter(Mandatory = $true)][string]$Hive,
        [Parameter(Mandatory = $true)][string]$ViewName,
        [Parameter(Mandatory = $true)][string]$SubKey,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$Kind,
        [AllowNull()]$Value
    )
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
        (Convert-ToRegistryHive $Hive),
        (Convert-ToRegistryView $ViewName)
    )
    $key = $null
    try {
        $info = Get-RegistryValueInfo -BaseKey $root -SubKey $SubKey -Name $Name
        if ($info.ValueExists -and $info.Kind -eq $Kind -and $info.Value -eq $Value) { return }
        $display = $Hive + ':\' + $SubKey + '\' + $Name
        $key = $root.CreateSubKey($SubKey)
        $registryKind = [Microsoft.Win32.RegistryValueKind]::$Kind
        $key.SetValue($Name, $Value, $registryKind)
        Write-Info "Set $display = '$Value'"
    } finally {
        if ($null -ne $key) { $key.Dispose() }
        $root.Dispose()
    }
}
function Remove-RegistryKeyTree {
    param(
        [Parameter(Mandatory = $true)][string]$Hive,
        [Parameter(Mandatory = $true)][string]$ViewName,
        [Parameter(Mandatory = $true)][string]$ParentSubKey,
        [Parameter(Mandatory = $true)][string]$ChildName
    )
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey((Convert-ToRegistryHive $Hive), (Convert-ToRegistryView $ViewName))
    $parent = $null
    try {
        $parent = $root.OpenSubKey($ParentSubKey, $true)
        if ($null -eq $parent) { return }
        if (-not (@($parent.GetSubKeyNames()) -contains $ChildName)) { return }
        $display = "${Hive}:\$ParentSubKey\$ChildName"
        $parent.DeleteSubKeyTree($ChildName, $false)
        Write-Info "Removed $display"
    } finally {
        if ($null -ne $parent) { $parent.Dispose() }
        $root.Dispose()
    }
}

function Test-OfficePlusText {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    return [bool]($Text -match '(?i)Office\s*PLUS|MSOfficePLUS|MSOP(?:Word|Excel|PowerPoint)Addin')
}

function Test-OfficePlusUninstallEntry {
    param([Parameter(Mandatory = $true)]$Entry)
    $fields = @(
        $Entry.DisplayName,
        $Entry.InstallLocation,
        $Entry.UninstallString,
        $Entry.DisplayIcon
    ) -join ' '
    return (Test-OfficePlusText $fields)
}

function Test-MicrosoftSignerSubject {
    param([AllowNull()][string]$Subject)
    if ([string]::IsNullOrWhiteSpace($Subject)) { return $false }
    return [bool]($Subject -match '(?i)(^|,\s*)(CN|O)=Microsoft Corporation(,|$)')
}

function Get-CommandExecutablePath {
    param([AllowNull()][string]$CommandLine)
    if ([string]::IsNullOrWhiteSpace($CommandLine)) { return $null }
    $text = $CommandLine.Trim()
    if ($text.StartsWith('"')) {
        $end = $text.IndexOf('"', 1)
        if ($end -gt 1) { return $text.Substring(1, $end - 1) }
    }
    $match = [regex]::Match($text, '(?i)^(.+?\.(?:exe|dll))(?=\s|$)')
    if ($match.Success) { return $match.Groups[1].Value }
    return $text
}

function Get-OfficePlusRootFromPath {
    param([AllowNull()][string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    try {
        $full = [IO.Path]::GetFullPath($Path.Trim().Trim('"'))
    } catch {
        return $null
    }
    $current = $full
    if (-not (Test-Path -LiteralPath $current -PathType Container)) {
        $current = Split-Path -Parent $current
    }
    while (-not [string]::IsNullOrWhiteSpace($current)) {
        $leaf = Split-Path -Leaf $current
        if ($leaf -match '(?i)^(Microsoft )?OfficePLUS$') { return $current.TrimEnd('\') }
        $parent = Split-Path -Parent $current
        if ($parent -eq $current) { break }
        $current = $parent
    }
    return $null
}

function Test-PathEqualOrUnder {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Root
    )
    try {
        $pathFull = [IO.Path]::GetFullPath($Path).TrimEnd('\')
        $rootFull = [IO.Path]::GetFullPath($Root).TrimEnd('\')
    } catch {
        return $false
    }
    if ([string]::Equals($pathFull, $rootFull, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    return $pathFull.StartsWith($rootFull + '\', [StringComparison]::OrdinalIgnoreCase)
}

function Get-OfficePlusUninstallEntries {
    $entries = @()
    $contexts = Get-RegistryContexts -Hives @('HKLM', 'HKCU')
    try {
        foreach ($context in $contexts) {
            $uninstallPath = 'Software\Microsoft\Windows\CurrentVersion\Uninstall'
            $parent = $context.Base.OpenSubKey($uninstallPath, $false)
            if ($null -eq $parent) { continue }
            try {
                foreach ($childName in @($parent.GetSubKeyNames())) {
                    $child = $parent.OpenSubKey($childName, $false)
                    if ($null -eq $child) { continue }
                    try {
                        $entry = [pscustomobject]@{
                            Hive = $context.Hive
                            ViewName = $context.ViewName
                            ParentSubKey = $uninstallPath
                            KeyName = $childName
                            DisplayName = [string]$child.GetValue('DisplayName', '')
                            Publisher = [string]$child.GetValue('Publisher', '')
                            InstallLocation = [string]$child.GetValue('InstallLocation', '')
                            UninstallString = [string]$child.GetValue('UninstallString', '')
                            DisplayIcon = [string]$child.GetValue('DisplayIcon', '')
                        }
                        if (Test-OfficePlusUninstallEntry $entry) { $entries += $entry }
                    } finally { $child.Dispose() }
                }
            } finally { $parent.Dispose() }
        }
    } finally { Close-RegistryContexts $contexts }
    return $entries
}

function Get-OfficePlusCandidateRoots {
    param([object[]]$UninstallEntries)
    $roots = New-Object 'System.Collections.Generic.List[string]'
    foreach ($entry in @($UninstallEntries)) {
        foreach ($raw in @($entry.InstallLocation, $entry.DisplayIcon, $entry.UninstallString)) {
            $candidatePath = Get-CommandExecutablePath $raw
            $root = Get-OfficePlusRootFromPath $candidatePath
            if ($null -ne $root) { $roots.Add($root) | Out-Null }
        }
    }
    foreach ($base in @($env:ProgramW6432, $env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not [string]::IsNullOrWhiteSpace($base)) {
            $roots.Add((Join-Path $base 'Microsoft OfficePLUS')) | Out-Null
        }
    }
    $unique = @()
    foreach ($root in $roots) {
        if (Test-Path -LiteralPath $root -PathType Container) {
            $full = (Resolve-Path -LiteralPath $root).Path.TrimEnd('\')
            if (-not ($unique | Where-Object { $_ -ieq $full })) { $unique += $full }
        }
    }
    return $unique
}

function Test-TrustedOfficePlusDirectory {
    param([Parameter(Mandatory = $true)][string]$Root)
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { return $false }
    $preferred = @(Get-ChildItem -LiteralPath $Root -Recurse -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '(?i)^(Uninst\.exe|MSOfficePLUSService\.exe|MSOfficePLUS\.exe|MSOP(?:Word|Excel|PowerPoint)Addin\.dll)$' } |
        Select-Object -First 40)
    $files = $preferred
    if ($files.Count -eq 0) {
        $files = @(Get-ChildItem -LiteralPath $Root -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -match '(?i)^\.(exe|dll)$' } |
            Select-Object -First 60)
    }
    foreach ($file in $files) {
        try {
            $signature = Get-AuthenticodeSignature -LiteralPath $file.FullName
            if ($signature.Status -eq 'Valid' -and $null -ne $signature.SignerCertificate -and
                (Test-MicrosoftSignerSubject $signature.SignerCertificate.Subject)) {
                return $true
            }
        } catch { }
    }
    return $false
}

function Get-InstalledOfficeVersions {
    $versions = New-Object 'System.Collections.Generic.List[string]'
    $contexts = Get-RegistryContexts -Hives @('HKLM', 'HKCU')
    try {
        foreach ($context in $contexts) {
            $office = $context.Base.OpenSubKey('Software\Microsoft\Office', $false)
            if ($null -eq $office) { continue }
            try {
                foreach ($name in @($office.GetSubKeyNames())) {
                    if ($name -match '^\d+\.0$' -and -not ($versions -contains $name)) { $versions.Add($name) | Out-Null }
                }
                $clickToRun = $office.OpenSubKey('ClickToRun\Configuration', $false)
                if ($null -ne $clickToRun) {
                    if (-not ($versions -contains '16.0')) { $versions.Add('16.0') | Out-Null }
                    $clickToRun.Dispose()
                }
            } finally { $office.Dispose() }
        }
    } finally { Close-RegistryContexts $contexts }
    return @($versions | Sort-Object { [version]$_ } -Descending)
}

function Get-OfficePlusServices {
    param([string[]]$Roots)
    $results = @()
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Default)
    $servicesKey = $null
    try {
        $servicesKey = $root.OpenSubKey('SYSTEM\CurrentControlSet\Services', $false)
        if ($null -eq $servicesKey) { return @() }
        foreach ($name in @($servicesKey.GetSubKeyNames())) {
            $serviceKey = $servicesKey.OpenSubKey($name, $false)
            if ($null -eq $serviceKey) { continue }
            try {
                $display = [string]$serviceKey.GetValue('DisplayName', '')
                $image = [string]$serviceKey.GetValue('ImagePath', '')
                $imagePath = Get-CommandExecutablePath ($image -replace '(?i)^(\\\?\\)', '')
                $underRoot = $false
                foreach ($candidateRoot in @($Roots)) {
                    if ($null -ne $imagePath -and (Test-PathEqualOrUnder $imagePath $candidateRoot)) { $underRoot = $true; break }
                }
                if ((Test-OfficePlusText $display) -or (Test-OfficePlusText $name) -or $underRoot) {
                    $results += [pscustomobject]@{ Name = $name; DisplayName = $display; ImagePath = $image }
                }
            } finally { $serviceKey.Dispose() }
        }
    } finally {
        if ($null -ne $servicesKey) { $servicesKey.Dispose() }
        $root.Dispose()
    }
    return $results
}

function Get-OfficePlusProcesses {
    param([string[]]$Roots)
    $results = @()
    foreach ($process in @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue)) {
        $path = $null
        if ($null -ne $process.ExecutablePath) { $path = [string]$process.ExecutablePath }
        $underRoot = $false
        foreach ($root in @($Roots)) {
            if ($null -ne $path -and (Test-PathEqualOrUnder $path $root)) { $underRoot = $true; break }
        }
        if ($underRoot -or $process.Name -match '(?i)^(MSOfficePLUSService|MSOfficePLUS)\.exe$') {
            $results += [pscustomobject]@{ Name = [string]$process.Name; ProcessId = [int]$process.ProcessId; ExecutablePath = $path }
        }
    }
    return $results
}

function Stop-OfficePlusProcess {
    param($Process)
    $display = "$($Process.Name) (PID $($Process.ProcessId))"
    try {
        Stop-Process -Id $Process.ProcessId -Force -ErrorAction Stop
        Write-Info "Stopped $display"
    } catch {
        if ($null -eq (Get-Process -Id $Process.ProcessId -ErrorAction SilentlyContinue)) { return }
        Add-Failure "Could not stop ${display}: $($_.Exception.Message)"
    }
}

function Remove-OfficePlusService {
    param($Service)
    $display = "service '$($Service.Name)'"
    try {
        $svc = Get-Service -Name $Service.Name -ErrorAction SilentlyContinue
        if ($null -ne $svc -and $svc.Status -ne 'Stopped') {
            Stop-Service -Name $Service.Name -Force -ErrorAction Stop
            for ($i = 0; $i -lt 30; $i++) {
                $svc = Get-Service -Name $Service.Name -ErrorAction SilentlyContinue
                if ($null -eq $svc -or $svc.Status -eq 'Stopped') { break }
                Start-Sleep -Milliseconds 500
            }
        }
        & sc.exe delete $Service.Name | Out-Null
        $deleteExit = $LASTEXITCODE
        if ($deleteExit -ne 0 -and $deleteExit -ne 1060) {
            Remove-RegistryKeyTree -Hive HKLM -ViewName Registry64 -ParentSubKey 'SYSTEM\CurrentControlSet\Services' -ChildName $Service.Name
        }
        Write-Info "Removed $display"
    } catch {
        Add-Failure "Could not remove ${display}: $($_.Exception.Message)"
    }
}

function Remove-OfficePlusAddInKeys {
    param([string[]]$OfficeVersions)
    $contexts = Get-RegistryContexts -Hives @('HKLM', 'HKCU')
    try {
        foreach ($context in $contexts) {
            $parents = @()
            foreach ($app in $script:OfficeApps) {
                $parents += "Software\Microsoft\Office\$app\Addins"
                foreach ($version in @($OfficeVersions)) {
                    $parents += "Software\Microsoft\Office\$version\$app\Addins"
                }
            }
            foreach ($parentPath in ($parents | Select-Object -Unique)) {
                $parent = $context.Base.OpenSubKey($parentPath, $false)
                if ($null -eq $parent) { continue }
                try {
                    foreach ($childName in @($parent.GetSubKeyNames())) {
                        if ($childName -match '(?i)MSOfficePLUS|OfficePLUS') {
                            Remove-RegistryKeyTree -Hive $context.Hive -ViewName $context.ViewName -ParentSubKey $parentPath -ChildName $childName
                        }
                    }
                } finally { $parent.Dispose() }
            }
        }
    } finally { Close-RegistryContexts $contexts }
}

function Get-UserProfilePaths {
    $profiles = New-Object 'System.Collections.Generic.List[string]'
    if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) { $profiles.Add($env:USERPROFILE) | Out-Null }
    try {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64)
    } catch {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Default)
    }
    $profileList = $null
    try {
        $profileList = $root.OpenSubKey('Software\Microsoft\Windows NT\CurrentVersion\ProfileList', $false)
        if ($null -ne $profileList) {
            foreach ($sid in @($profileList.GetSubKeyNames())) {
                $sidKey = $profileList.OpenSubKey($sid, $false)
                if ($null -eq $sidKey) { continue }
                try {
                    $path = [string]$sidKey.GetValue('ProfileImagePath', '')
                    if (-not [string]::IsNullOrWhiteSpace($path) -and $path -match '^[A-Za-z]:\\') { $profiles.Add($path) | Out-Null }
                } finally { $sidKey.Dispose() }
            }
        }
    } catch { } finally {
        if ($null -ne $profileList) { $profileList.Dispose() }
        $root.Dispose()
    }
    return @($profiles | Select-Object -Unique)
}

function Remove-DirectorySafe {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Description
    )
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { return }
    try {
        $resolved = (Resolve-Path -LiteralPath $Path).Path.TrimEnd('\')
        if ($resolved.Length -le 3 -or $resolved -match '^[A-Za-z]:\\?$') {
            throw "Refusing unsafe path: $resolved"
        }
        Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction Stop
        Write-Info "Removed $resolved"
    } catch {
        Add-Failure "Could not remove $Description at ${Path}: $($_.Exception.Message)"
    }
}

function Remove-OfficePlusUserData {
    foreach ($profile in @(Get-UserProfilePaths)) {
        $candidates = @(
            (Join-Path $profile 'AppData\Local\OfficePLUS'),
            (Join-Path $profile 'AppData\Local\Microsoft\OfficePLUS'),
            (Join-Path $profile 'AppData\Roaming\OfficePLUS'),
            (Join-Path $profile 'AppData\LocalLow\OfficePLUS')
        )
        foreach ($path in $candidates) { Remove-DirectorySafe -Path $path -Description 'OfficePLUS user data' }
    }
    Remove-DirectorySafe -Path (Join-Path $env:ProgramData 'OfficePLUS') -Description 'OfficePLUS machine data'
}

function Remove-OfficePlusShortcuts {
    $searchRoots = @(
        [Environment]::GetFolderPath('StartMenu'),
        [Environment]::GetFolderPath('CommonStartMenu'),
        [Environment]::GetFolderPath('Desktop'),
        [Environment]::GetFolderPath('CommonDesktopDirectory')
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
    foreach ($searchRoot in $searchRoots) {
        $items = @(Get-ChildItem -LiteralPath $searchRoot -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '(?i)OfficePLUS|MSOfficePLUS' })
        foreach ($item in $items) {
            try { Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop; Write-Info "Removed $($item.FullName)" }
            catch { Add-Failure "Could not remove shortcut $($item.FullName): $($_.Exception.Message)" }
        }
    }
}

function Set-ReinstallGuard {
    foreach ($viewName in @('Registry64', 'Registry32')) {
        try {
            Set-RegistryValue -Hive HKLM -ViewName $viewName -SubKey 'Software\Microsoft\MSOfficePLUS' -Name 'InstallSuccess' -Kind String -Value ''
        } catch [PlatformNotSupportedException] { }
    }
}

function Disable-OfficeStartScreen {
    param([string[]]$OfficeVersions)
    if ($null -eq $OfficeVersions -or $OfficeVersions.Count -eq 0) {
        Write-Info 'No Office version registry keys were found; Start screen settings were not changed.'
        return
    }
    $contexts = Get-RegistryContexts -Hives @('HKCU')
    try {
        foreach ($context in $contexts) {
            foreach ($version in $OfficeVersions) {
                $versionKey = $context.Base.OpenSubKey("Software\Microsoft\Office\$version", $false)
                if ($null -eq $versionKey) { continue }
                try {
                    foreach ($app in $script:OfficeApps) {
                        $appKey = $versionKey.OpenSubKey($app, $false)
                        if ($null -ne $appKey) {
                            $appKey.Dispose()
                            Set-RegistryValue -Hive HKCU -ViewName $context.ViewName -SubKey "Software\Microsoft\Office\$version\$app\Options" -Name 'DisableBootToOfficeStart' -Kind DWord -Value 1
                        }
                    }
                } finally { $versionKey.Dispose() }
            }
            foreach ($version in @($OfficeVersions | Select-Object -Unique)) {
                Set-RegistryValue -Hive HKCU -ViewName $context.ViewName -SubKey "Software\Policies\Microsoft\Office\$version\Common\General" -Name 'DisableBootToOfficeStart' -Kind DWord -Value 1
            }
        }
    } finally { Close-RegistryContexts $contexts }
}

function ConvertTo-ProcessArgument {
    param([AllowNull()][string]$Value)
    if ($null -eq $Value) { return '""' }
    return '"' + ($Value -replace '"', '\"') + '"'
}

function Invoke-ElevatedRun {
    if ($NoElevate -or (Test-IsAdministrator)) { return $false }

    $temporaryScript = $null
    $scriptPath = $script:InvocationScriptPath
    if ([string]::IsNullOrWhiteSpace($scriptPath)) {
        if ([string]::IsNullOrWhiteSpace($script:InvocationSourceText)) {
            throw 'The current script text is unavailable, so elevation cannot preserve the code being executed.'
        }
        $temporaryScript = Join-Path ([IO.Path]::GetTempPath()) ('OfficePlusCleaner-' + [Guid]::NewGuid().ToString('N') + '.ps1')
        $encoding = New-Object System.Text.UTF8Encoding($false)
        [IO.File]::WriteAllText($temporaryScript, $script:InvocationSourceText, $encoding)
        $scriptPath = $temporaryScript
    }

    $arguments = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', (ConvertTo-ProcessArgument $scriptPath),
        '-NoElevate',
        '-Confirmed'
    )

    try {
        Write-Info 'Requesting Windows UAC elevation...'
        $process = Start-Process -FilePath 'powershell.exe' -ArgumentList $arguments -Verb RunAs -PassThru -Wait
        if ($process.ExitCode -ne 0) {
            throw "The elevated cleanup process exited with code $($process.ExitCode)."
        }
        return $true
    } catch {
        $nativeCode = $null
        if ($_.Exception -is [System.ComponentModel.Win32Exception]) {
            $nativeCode = $_.Exception.NativeErrorCode
        } elseif ($_.Exception.InnerException -is [System.ComponentModel.Win32Exception]) {
            $nativeCode = $_.Exception.InnerException.NativeErrorCode
        }
        if ($nativeCode -eq 1223) {
            throw 'Elevation was canceled. No administrator changes were made.'
        }
        throw
    } finally {
        if ($null -ne $temporaryScript -and (Test-Path -LiteralPath $temporaryScript)) {
            [IO.File]::Delete($temporaryScript)
        }
    }
}

function Invoke-Cleanup {
    if (-not (Test-IsAdministrator)) {
        throw 'Administrator rights are required to run the cleanup.'
    }

    $uninstallEntries = @(Get-OfficePlusUninstallEntries)
    $candidateRoots = @(Get-OfficePlusCandidateRoots -UninstallEntries $uninstallEntries)
    $trustedRoots = @()
    $untrustedRoots = @()
    foreach ($root in $candidateRoots) {
        if (Test-TrustedOfficePlusDirectory -Root $root) { $trustedRoots += $root }
        else { $untrustedRoots += $root }
    }
    foreach ($root in $untrustedRoots) {
        Add-Failure "Refused an OfficePLUS-looking directory without a valid Microsoft signature: $root"
    }

    $officeVersions = @(Get-InstalledOfficeVersions)
    $services = @(Get-OfficePlusServices -Roots $trustedRoots)
    $processes = @(Get-OfficePlusProcesses -Roots $trustedRoots)
    Write-Info "Trusted OfficePLUS roots: $(@($trustedRoots).Count); services: $(@($services).Count); processes: $(@($processes).Count); Office versions: $(@($officeVersions) -join ', ')"

    foreach ($process in $processes) { Stop-OfficePlusProcess -Process $process }
    foreach ($service in $services) { Remove-OfficePlusService -Service $service }

    Remove-OfficePlusAddInKeys -OfficeVersions $officeVersions
    foreach ($root in $trustedRoots) { Remove-DirectorySafe -Path $root -Description 'OfficePLUS program files' }

    foreach ($entry in $uninstallEntries) {
        $entryPath = Get-CommandExecutablePath ($entry.UninstallString + ' ' + $entry.DisplayIcon)
        $entryRoot = Get-OfficePlusRootFromPath $entryPath
        $entryIsTrusted = $false
        foreach ($root in $trustedRoots) {
            if ($null -ne $entryRoot -and $root -ieq $entryRoot) { $entryIsTrusted = $true; break }
        }
        if (@($trustedRoots).Count -gt 0 -and ($entryIsTrusted -or $null -eq $entryRoot)) {
            Remove-RegistryKeyTree -Hive $entry.Hive -ViewName $entry.ViewName -ParentSubKey $entry.ParentSubKey -ChildName $entry.KeyName
        }
    }

    Remove-OfficePlusUserData
    Remove-OfficePlusShortcuts
    Set-ReinstallGuard
    Disable-OfficeStartScreen -OfficeVersions $officeVersions

    Write-Info 'Verification summary:'
    foreach ($root in $trustedRoots) { Write-Info "  Program directory removed: $(-not (Test-Path -LiteralPath $root))" }
    $remainingAddins = @(Get-OfficePlusUninstallEntries)
    Write-Info "  OfficePLUS uninstall entries remaining: $(@($remainingAddins).Count)"
    if ($script:Failures.Count -gt 0) { throw ($script:Failures -join '; ') }
    Write-Info 'Cleanup completed. Restart Windows if a locked file or service could not be removed.'
}

if (-not $env:OFFICEPLUS_CLEANER_TEST_MODE) {
    if (-not $Confirmed) {
        $answer = Read-Host 'Remove Microsoft OfficePLUS and disable the Office Start screen? [y/N]'
        if (-not (Test-IsConfirmationAccepted $answer)) {
            Write-Host 'Cancelled.'
            return
        }
    }

    $elevated = Invoke-ElevatedRun
    if ($elevated) { return }

    Import-Module CimCmdlets -ErrorAction SilentlyContinue
    Invoke-Cleanup
}
