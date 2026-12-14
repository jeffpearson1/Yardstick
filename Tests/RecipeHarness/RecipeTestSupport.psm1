<#
.SYNOPSIS
Helper functions for the local recipe install/uninstall test harness.

.DESCRIPTION
These functions evaluate Intune-style detection rules locally, run installer
command lines with timeouts and full output capture, and snapshot machine state
so that leftovers from an uninstall can be reported.

Every function here is self-contained. Nothing in this module reads variables
from the caller's scope, which keeps it safe to import from any harness script.
#>

Set-StrictMode -Version Latest

$script:UninstallKeyPaths = @(
    @{ Hive = 'LocalMachine'; View = 'Registry64'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
    @{ Hive = 'LocalMachine'; View = 'Registry32'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
    @{ Hive = 'CurrentUser';  View = 'Registry64'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
)

function Test-IsElevated {
    [CmdletBinding()]
    param()
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal $identity).IsInRole(
        [Security.Principal.WindowsBuiltinRole]::Administrator)
}

function Expand-RecipeString {
    [CmdletBinding()]
    param([AllowNull()][string] $Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $Value }
    return [Environment]::ExpandEnvironmentVariables($Value.Trim("'").Trim('"'))
}

function Expand-RecipeToken {
    <#
    .SYNOPSIS
    Replaces the Yardstick <filename>, <version>, and <productcode> placeholders.
    Mirrors Set-ScriptPlaceholders in Yardstick.ps1.
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][string] $Value,
        [string] $FileName,
        [string] $Version,
        [AllowNull()][string] $ProductCode
    )
    if ([string]::IsNullOrWhiteSpace($Value)) { return $Value }
    $result = $Value
    if ($FileName) { $result = $result.Replace('<filename>', $FileName) }
    if ($Version) { $result = $result.Replace('<version>', $Version) }
    if ($ProductCode) { $result = $result.Replace('<productcode>', $ProductCode) }
    return $result
}


function ConvertTo-ComparableVersion {
    <#
    .SYNOPSIS
    Best-effort conversion of a version string to [version] for comparison.
    Falls back to string comparison data when the value is not version shaped.
    #>
    [CmdletBinding()]
    param([AllowNull()][string] $Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $candidate = ($Value.Trim() -replace '[^0-9.].*$', '').Trim('.')
    if ([string]::IsNullOrWhiteSpace($candidate)) { return $null }
    $parts = @($candidate -split '\.' | Where-Object { $_ -ne '' } | Select-Object -First 4)
    if ($parts.Count -eq 0) { return $null }
    # Pad to four parts: [version]'1.0.9273' has Revision -1 and would sort
    # below '1.0.9273.0', failing an equal version (Intune treats them as one).
    while ($parts.Count -lt 4) { $parts += '0' }
    $normalized = ($parts | ForEach-Object { [int]$_ }) -join '.'
    $parsed = $null
    if ([version]::TryParse($normalized, [ref]$parsed)) { return $parsed }
    return $null
}

function Compare-DetectionValue {
    <#
    .SYNOPSIS
    Applies an Intune detection operator to two values.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowNull()] $Actual,
        [Parameter(Mandatory)][AllowNull()] $Expected,
        [string] $Operator = 'greaterThanOrEqual',
        [ValidateSet('version', 'integer', 'string', 'datetime')][string] $Kind = 'version'
    )

    if ($null -eq $Actual) { return $false }

    switch ($Kind) {
        'version' {
            $left = ConvertTo-ComparableVersion ([string]$Actual)
            $right = ConvertTo-ComparableVersion ([string]$Expected)
            if ($null -eq $left -or $null -eq $right) {
                # Not version shaped on at least one side; only equality is meaningful.
                $equal = ([string]$Actual).Trim() -eq ([string]$Expected).Trim()
                return $(if ($Operator -eq 'notEqual') { -not $equal } else { $equal })
            }
            $comparison = $left.CompareTo($right)
        }
        'integer' {
            $left = 0; $right = 0
            if (-not [long]::TryParse([string]$Actual, [ref]$left)) { return $false }
            if (-not [long]::TryParse([string]$Expected, [ref]$right)) { return $false }
            $comparison = $left.CompareTo($right)
        }
        'datetime' {
            $left = [datetime]::MinValue; $right = [datetime]::MinValue
            if (-not [datetime]::TryParse([string]$Actual, [ref]$left)) { return $false }
            if (-not [datetime]::TryParse([string]$Expected, [ref]$right)) { return $false }
            $comparison = $left.CompareTo($right)
        }
        default {
            $comparison = [string]::Compare([string]$Actual, [string]$Expected, $true)
        }
    }

    switch ($Operator) {
        'equal' { return $comparison -eq 0 }
        'notEqual' { return $comparison -ne 0 }
        'greaterThan' { return $comparison -gt 0 }
        'greaterThanOrEqual' { return $comparison -ge 0 }
        'lessThan' { return $comparison -lt 0 }
        'lessThanOrEqual' { return $comparison -le 0 }
        default { return $comparison -ge 0 }
    }
}

function Get-InstalledPackage {
    <#
    .SYNOPSIS
    Enumerates Add/Remove Programs entries from HKLM (64 and 32 bit) and HKCU.
    #>
    [CmdletBinding()]
    param()

    $packages = [Collections.Generic.List[psobject]]::new()
    foreach ($location in $script:UninstallKeyPaths) {
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($location.Hive, $location.View)
            $root = $base.OpenSubKey($location.Path)
            if (-not $root) { continue }
            foreach ($name in $root.GetSubKeyNames()) {
                $key = $root.OpenSubKey($name)
                if (-not $key) { continue }
                $displayName = [string]$key.GetValue('DisplayName')
                if ([string]::IsNullOrWhiteSpace($displayName)) { continue }
                $packages.Add([PSCustomObject]@{
                        KeyId           = "$($location.Hive)/$($location.View)/$name"
                        SubKeyName      = $name
                        DisplayName     = $displayName
                        DisplayVersion  = [string]$key.GetValue('DisplayVersion')
                        Publisher       = [string]$key.GetValue('Publisher')
                        InstallLocation = [string]$key.GetValue('InstallLocation')
                        UninstallString = [string]$key.GetValue('UninstallString')
                        Scope           = $location.Hive
                        View            = $location.View
                    })
                $key.Dispose()
            }
            $root.Dispose()
            $base.Dispose()
        } catch {
            Write-Verbose "Could not read $($location.Hive)/$($location.View): $_"
        }
    }
    return $packages
}

function Get-SystemSnapshot {
    <#
    .SYNOPSIS
    Captures the machine state that an install is expected to change.
    #>
    [CmdletBinding()]
    param()

    $directoryRoots = @(
        $env:ProgramFiles
        ${env:ProgramFiles(x86)}
        (Join-Path $env:LOCALAPPDATA 'Programs')
        (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs')
        (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs')
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique

    $directories = [Collections.Generic.List[string]]::new()
    foreach ($root in $directoryRoots) {
        try {
            foreach ($child in [IO.Directory]::EnumerateFileSystemEntries($root)) {
                $directories.Add($child)
            }
        } catch {
            Write-Verbose "Could not enumerate '$root': $_"
        }
    }

    [PSCustomObject]@{
        TakenAt     = (Get-Date).ToString('o')
        Packages    = @(Get-InstalledPackage)
        Directories = @($directories)
    }
}

function Compare-SystemSnapshot {
    <#
    .SYNOPSIS
    Reports what a snapshot pair says was added or removed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)] $Before,
        [Parameter(Mandatory)] $After
    )

    $beforeKeys = @($Before.Packages | ForEach-Object { $_.KeyId })
    $afterKeys = @($After.Packages | ForEach-Object { $_.KeyId })
    $beforeDirs = @($Before.Directories)
    $afterDirs = @($After.Directories)

    [PSCustomObject]@{
        AddedPackages     = @($After.Packages | Where-Object { $_.KeyId -notin $beforeKeys })
        RemovedPackages   = @($Before.Packages | Where-Object { $_.KeyId -notin $afterKeys })
        AddedDirectories  = @($afterDirs | Where-Object { $_ -notin $beforeDirs })
        RemovedDirectories = @($beforeDirs | Where-Object { $_ -notin $afterDirs })
    }
}

function Invoke-TestProcess {
    <#
    .SYNOPSIS
    Runs a process with a timeout and captures stdout, stderr, and exit code.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $FilePath,
        [string[]] $ArgumentList = @(),
        [string] $WorkingDirectory = (Get-Location).ProviderPath,
        [int] $TimeoutSeconds = 1800,
        [Parameter(Mandatory)][string] $LogDirectory,
        [Parameter(Mandatory)][string] $LogName
    )

    New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
    $stdoutPath = Join-Path $LogDirectory "$LogName.out.log"
    $stderrPath = Join-Path $LogDirectory "$LogName.err.log"

    $startParams = @{
        FilePath               = $FilePath
        WorkingDirectory       = $WorkingDirectory
        RedirectStandardOutput = $stdoutPath
        RedirectStandardError  = $stderrPath
        PassThru               = $true
        WindowStyle            = 'Hidden'
    }
    if ($ArgumentList.Count -gt 0) { $startParams['ArgumentList'] = $ArgumentList }

    $stopwatch = [Diagnostics.Stopwatch]::StartNew()
    $timedOut = $false

    # Intune runs install command lines from the package directory, where a bare
    # "setup.exe" resolves. Some shells set NoDefaultCurrentDirectoryInExePath,
    # which breaks that resolution, so it is cleared for the child process only.
    $noCurrentDir = $env:NoDefaultCurrentDirectoryInExePath
    if ($null -ne $noCurrentDir) { Remove-Item Env:\NoDefaultCurrentDirectoryInExePath -ErrorAction SilentlyContinue }
    try {
        $process = Start-Process @startParams
        # Reading .Handle caches the native handle on the Process object. Without
        # it, Windows PowerShell 5.1 hands back a process whose .ExitCode reads as
        # $null once the child exits, so every phase would report "exit=" and fail.
        $null = $process.Handle
        if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
            $timedOut = $true
            try {
                Stop-Process -Id $process.Id -Force -ErrorAction Stop
                $process.WaitForExit(30000) | Out-Null
            } catch {
                Write-Warning "Could not stop timed-out process $($process.Id): $_"
            }
        }
    } finally {
        if ($null -ne $noCurrentDir) { $env:NoDefaultCurrentDirectoryInExePath = $noCurrentDir }
        $stopwatch.Stop()
    }

    $exitCode = if ($timedOut) { $null } else { $process.ExitCode }
    $stdout = if (Test-Path -LiteralPath $stdoutPath) { (Get-Content -LiteralPath $stdoutPath -Raw -ErrorAction SilentlyContinue) } else { '' }
    $stderr = if (Test-Path -LiteralPath $stderrPath) { (Get-Content -LiteralPath $stderrPath -Raw -ErrorAction SilentlyContinue) } else { '' }

    [PSCustomObject]@{
        FilePath    = $FilePath
        Arguments   = ($ArgumentList -join ' ')
        ExitCode    = $exitCode
        TimedOut    = $timedOut
        DurationSec = [math]::Round($stopwatch.Elapsed.TotalSeconds, 1)
        StdOut      = [string]$stdout
        StdErr      = [string]$stderr
        StdOutPath  = $stdoutPath
        StdErrPath  = $stderrPath
    }
}

function Invoke-CommandLine {
    <#
    .SYNOPSIS
    Runs a Yardstick install/uninstall command line the way Intune does, through
    cmd.exe, so that quoting and %ENVVAR% expansion behave identically.

    .DESCRIPTION
    The command line is written to a generated .cmd file rather than passed as
    cmd.exe arguments. PowerShell re-quotes arguments that contain embedded
    double quotes, which corrupts command lines such as
    "%LocalAppData%\...\Uninstall App.exe" /S. A batch file receives the text
    verbatim and still expands %ENVVAR% references.

    .PARAMETER AgentBitness
    Which cmd.exe hosts the command line. The Intune Management Extension is a
    32-bit process, so everything it launches inherits WOW64 redirection: a bare
    "powershell.exe" resolves to SysWOW64, %ProgramFiles% is the x86 tree, and
    HKLM\SOFTWARE\...\Uninstall is redirected into WOW6432Node. 'x86' is the
    default because reproducing that is the whole point - a recipe that only
    works under a native 64-bit host passes here and then fails in Intune.
    Use 'x64' to confirm that a failure really is a bitness problem.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $CommandLine,
        [Parameter(Mandatory)][string] $WorkingDirectory,
        [int] $TimeoutSeconds = 1800,
        [Parameter(Mandatory)][string] $LogDirectory,
        [Parameter(Mandatory)][string] $LogName,
        [ValidateSet('x86', 'x64')]
        [string] $AgentBitness = 'x86'
    )

    New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
    $batchPath = Join-Path $LogDirectory "$LogName.cmd"
    $batchLines = @(
        '@echo off'
        "cd /d `"$WorkingDirectory`""
        $CommandLine
        'exit /b %ERRORLEVEL%'
    )
    Set-Content -LiteralPath $batchPath -Value $batchLines -Encoding ASCII

    # SysWOW64\cmd.exe is the 32-bit binary and is addressable by that literal
    # path from a 64-bit process. Going the other way needs sysnative, which only
    # exists inside a 32-bit process - hence the branch rather than a lookup.
    $cmdPath = if ($AgentBitness -eq 'x86' -and [Environment]::Is64BitOperatingSystem) {
        Join-Path $env:SystemRoot 'SysWOW64\cmd.exe'
    } elseif ($AgentBitness -eq 'x64' -and -not [Environment]::Is64BitProcess -and [Environment]::Is64BitOperatingSystem) {
        Join-Path $env:SystemRoot 'sysnative\cmd.exe'
    } else {
        Join-Path $env:SystemRoot 'System32\cmd.exe'
    }
    if (-not (Test-Path -LiteralPath $cmdPath)) {
        Write-Warning "cmd.exe for '$AgentBitness' was not found at '$cmdPath'; falling back to the host's native cmd.exe."
        $cmdPath = Join-Path $env:SystemRoot 'System32\cmd.exe'
    }

    $run = Invoke-TestProcess -FilePath $cmdPath `
        -ArgumentList @('/d', '/c', $batchPath) `
        -WorkingDirectory $WorkingDirectory `
        -TimeoutSeconds $TimeoutSeconds `
        -LogDirectory $LogDirectory `
        -LogName $LogName

    $run | Add-Member -NotePropertyName CommandLine -NotePropertyValue $CommandLine -Force
    $run | Add-Member -NotePropertyName BatchFile -NotePropertyValue $batchPath -Force
    $run | Add-Member -NotePropertyName AgentBitness -NotePropertyValue $AgentBitness -Force
    return $run
}

function Invoke-DetectionScript {
    <#
    .SYNOPSIS
    Runs a detection script under Windows PowerShell and applies Intune rules:
    detected means exit code 0 *and* non-empty STDOUT.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $ScriptContent,
        [Parameter(Mandatory)][string] $LogDirectory,
        [Parameter(Mandatory)][string] $LogName,
        [switch] $RunAs32Bit,
        [int] $TimeoutSeconds = 300
    )

    New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
    $scriptPath = Join-Path $LogDirectory "$LogName.ps1"
    Set-Content -LiteralPath $scriptPath -Value $ScriptContent -Encoding UTF8

    $powerShell = if ($RunAs32Bit) {
        "$env:SystemRoot\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
    } else {
        "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    }
    if (-not (Test-Path -LiteralPath $powerShell)) {
        $powerShell = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    }

    $run = Invoke-TestProcess -FilePath $powerShell `
        -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $scriptPath) `
        -WorkingDirectory $LogDirectory `
        -TimeoutSeconds $TimeoutSeconds `
        -LogDirectory $LogDirectory `
        -LogName $LogName

    $detected = ($run.ExitCode -eq 0) -and (-not [string]::IsNullOrWhiteSpace($run.StdOut))
    [PSCustomObject]@{
        Detected = $detected
        Detail   = "exit=$($run.ExitCode) stdout='$(($run.StdOut -replace '\s+', ' ').Trim())'"
        Run      = $run
    }
}

function Get-RegistryValueForDetection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $KeyPath,
        [AllowNull()][string] $ValueName,
        [switch] $Check32BitOn64System
    )

    $normalized = $KeyPath.Trim().TrimEnd('\')
    $hiveMap = @{
        'HKEY_LOCAL_MACHINE'  = [Microsoft.Win32.RegistryHive]::LocalMachine
        'HKLM'                = [Microsoft.Win32.RegistryHive]::LocalMachine
        'HKEY_CURRENT_USER'   = [Microsoft.Win32.RegistryHive]::CurrentUser
        'HKCU'                = [Microsoft.Win32.RegistryHive]::CurrentUser
        'HKEY_CLASSES_ROOT'   = [Microsoft.Win32.RegistryHive]::ClassesRoot
        'HKEY_USERS'          = [Microsoft.Win32.RegistryHive]::Users
        'HKEY_CURRENT_CONFIG' = [Microsoft.Win32.RegistryHive]::CurrentConfig
    }

    $segments = $normalized -split '\\', 2
    $hiveName = $segments[0].TrimEnd(':').ToUpperInvariant()
    if (-not $hiveMap.ContainsKey($hiveName)) {
        return [PSCustomObject]@{ KeyExists = $false; ValueExists = $false; Value = $null; Error = "Unsupported registry hive '$($segments[0])'." }
    }
    $subPath = if ($segments.Count -gt 1) { $segments[1] } else { '' }
    $view = if ($Check32BitOn64System) { [Microsoft.Win32.RegistryView]::Registry32 } else { [Microsoft.Win32.RegistryView]::Registry64 }

    try {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hiveMap[$hiveName], $view)
        $key = if ($subPath) { $base.OpenSubKey($subPath) } else { $base }
        if (-not $key) {
            return [PSCustomObject]@{ KeyExists = $false; ValueExists = $false; Value = $null; Error = $null }
        }
        if ([string]::IsNullOrWhiteSpace($ValueName)) {
            return [PSCustomObject]@{ KeyExists = $true; ValueExists = $false; Value = $null; Error = $null }
        }
        $value = $key.GetValue($ValueName)
        return [PSCustomObject]@{
            KeyExists   = $true
            ValueExists = ($null -ne $value)
            Value       = $value
            Error       = $null
        }
    } catch {
        return [PSCustomObject]@{ KeyExists = $false; ValueExists = $false; Value = $null; Error = "$_" }
    }
}

function Test-RecipeDetection {
    <#
    .SYNOPSIS
    Evaluates a recipe's detection rules against the local machine.

    .DESCRIPTION
    Evaluates the primary rule (the recipe's top-level detection fields) and then
    every entry in additionalDetectionRules. Like Intune, the recipe is detected
    only when every rule matches. Rule and Detail join all evaluated rules with
    ' + ' / ' | ' so a failure shows which rule missed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable] $Recipe,
        [Parameter(Mandatory)][string] $Version,
        [AllowNull()][string] $ProductCode,
        [AllowNull()][string] $FileName,
        [Parameter(Mandatory)][string] $LogDirectory,
        [Parameter(Mandatory)][string] $LogName
    )

    $ruleArgs = @{
        Version      = $Version
        ProductCode  = $ProductCode
        FileName     = $FileName
        LogDirectory = $LogDirectory
    }
    $results = @(Test-RecipeDetectionRule -Recipe $Recipe @ruleArgs -LogName $LogName)

    $index = 0
    foreach ($entry in @($Recipe['additionalDetectionRules'] | Where-Object { $_ })) {
        # Yardstick's Update-ScriptPlaceholders expands tokens in these fields of an
        # additional rule (unlike the primary rule's file fields), so do the same here.
        $rule = @{}
        foreach ($key in $entry.Keys) { $rule[$key] = $entry[$key] }
        foreach ($field in 'fileDetectionPath', 'fileDetectionName', 'fileDetectionVersion', 'registryDetectionValue') {
            if ($rule[$field] -is [string]) {
                $rule[$field] = Expand-RecipeToken -Value $rule[$field] -FileName $FileName -Version $Version -ProductCode $ProductCode
            }
        }
        if ($Recipe.ContainsKey('is32BitApp')) { $rule['is32BitApp'] = $Recipe['is32BitApp'] }
        $result = Test-RecipeDetectionRule -Recipe $rule @ruleArgs -LogName "$LogName-rule$($index + 1)"
        $results += $result
        $index++
    }

    if ($results.Count -eq 1) { return $results[0] }
    return [PSCustomObject]@{
        Detected = -not ($results | Where-Object { -not $_.Detected })
        Rule     = ($results | ForEach-Object { $_.Rule }) -join ' + '
        Detail   = ($results | ForEach-Object { "$(if ($_.Detected) { 'PASS' } else { 'FAIL' }) $($_.Detail)" }) -join ' | '
    }
}

function Test-RecipeDetectionRule {
    <#
    .SYNOPSIS
    Evaluates a single detection rule against the local machine.

    .DESCRIPTION
    Supports the file, msi, registry, and script detection types used by
    Yardstick recipes, matching Intune's evaluation semantics as closely as a
    local harness can. $Recipe is either the whole recipe (primary rule) or one
    additionalDetectionRules entry.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable] $Recipe,
        [Parameter(Mandatory)][string] $Version,
        [AllowNull()][string] $ProductCode,
        [AllowNull()][string] $FileName,
        [Parameter(Mandatory)][string] $LogDirectory,
        [Parameter(Mandatory)][string] $LogName
    )

    function Get-RecipeValue([hashtable] $Table, [string] $Key) {
        if ($Table.ContainsKey($Key) -and $null -ne $Table[$Key] -and "$($Table[$Key])" -ne '') { return $Table[$Key] }
        return $null
    }

    $detectionType = [string](Get-RecipeValue $Recipe 'detectionType')
    $expectedVersion = [string](Get-RecipeValue $Recipe 'fileDetectionVersion')
    if ([string]::IsNullOrWhiteSpace($expectedVersion)) { $expectedVersion = $Version }
    $is32Bit = [bool](Get-RecipeValue $Recipe 'is32BitApp')

    # Yardstick's Set-ScriptPlaceholders substitutes <filename>, <version>, and
    # <productcode> in the install, uninstall, and detection scripts and in
    # registryDetectionKey only. The file detection fields are passed through
    # verbatim, so expanding tokens in them here would let a recipe pass the lab
    # and then fail in Intune.
    switch ($detectionType) {
        'file' {
            $path = Expand-RecipeString ([string](Get-RecipeValue $Recipe 'fileDetectionPath'))
            $name = Expand-RecipeString ([string](Get-RecipeValue $Recipe 'fileDetectionName'))
            $method = [string](Get-RecipeValue $Recipe 'fileDetectionMethod')
            $operator = [string](Get-RecipeValue $Recipe 'fileDetectionOperator')
            if (-not $operator) { $operator = 'greaterThanOrEqual' }
            $target = if ($name) { Join-Path $path $name } else { $path }
            $exists = Test-Path -LiteralPath $target

            if (-not $exists) {
                return [PSCustomObject]@{ Detected = $false; Rule = "file/$method"; Detail = "'$target' does not exist" }
            }

            switch ($method) {
                'exists' {
                    return [PSCustomObject]@{ Detected = $true; Rule = 'file/exists'; Detail = "'$target' exists" }
                }
                'version' {
                    $item = Get-Item -LiteralPath $target
                    $actual = [string]$item.VersionInfo.FileVersion
                    if ([string]::IsNullOrWhiteSpace($actual)) { $actual = [string]$item.VersionInfo.ProductVersion }
                    $ok = Compare-DetectionValue -Actual $actual -Expected $expectedVersion -Operator $operator -Kind version
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'file/version'; Detail = "'$target' version '$actual' $operator '$expectedVersion'" }
                }
                'size' {
                    $sizeMb = [math]::Round((Get-Item -LiteralPath $target).Length / 1MB, 4)
                    $expected = [string](Get-RecipeValue $Recipe 'fileDetectionValue')
                    $ok = Compare-DetectionValue -Actual $sizeMb -Expected $expected -Operator $operator -Kind integer
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'file/size'; Detail = "'$target' size ${sizeMb}MB $operator ${expected}MB" }
                }
                { $_ -in 'modified', 'created' } {
                    $item = Get-Item -LiteralPath $target
                    $actual = if ($method -eq 'modified') { $item.LastWriteTime } else { $item.CreationTime }
                    $expected = [string](Get-RecipeValue $Recipe 'fileDetectionDateTime')
                    $ok = Compare-DetectionValue -Actual $actual -Expected $expected -Operator $operator -Kind datetime
                    return [PSCustomObject]@{ Detected = $ok; Rule = "file/$method"; Detail = "'$target' $method '$actual' $operator '$expected'" }
                }
                default {
                    return [PSCustomObject]@{ Detected = $exists; Rule = "file/$method"; Detail = "Unknown fileDetectionMethod '$method'; fell back to existence of '$target'" }
                }
            }
        }
        'msi' {
            if ([string]::IsNullOrWhiteSpace($ProductCode)) {
                return [PSCustomObject]@{ Detected = $false; Rule = 'msi'; Detail = 'No MSI product code was resolved from the installer' }
            }
            $match = @(Get-InstalledPackage | Where-Object { $_.SubKeyName -ieq $ProductCode })
            if ($match.Count -eq 0) {
                return [PSCustomObject]@{ Detected = $false; Rule = 'msi'; Detail = "Product code '$ProductCode' is not registered" }
            }
            $installed = [string]$match[0].DisplayVersion
            $ok = Compare-DetectionValue -Actual $installed -Expected $expectedVersion -Operator 'greaterThanOrEqual' -Kind version
            return [PSCustomObject]@{ Detected = $ok; Rule = 'msi'; Detail = "Product code '$ProductCode' version '$installed' >= '$expectedVersion'" }
        }
        'registry' {
            $keyPath = Expand-RecipeString ([string](Expand-RecipeToken -Value ([string](Get-RecipeValue $Recipe 'registryDetectionKey')) -FileName $FileName -Version $Version -ProductCode $ProductCode))
            $valueName = [string](Get-RecipeValue $Recipe 'registryDetectionValueName')
            $method = [string](Get-RecipeValue $Recipe 'registryDetectionMethod')
            $operator = [string](Get-RecipeValue $Recipe 'registryDetectionOperator')
            if (-not $operator) { $operator = 'greaterThanOrEqual' }
            $expected = [string](Get-RecipeValue $Recipe 'registryDetectionValue')
            if ([string]::IsNullOrWhiteSpace($expected) -and $method -eq 'version') { $expected = $expectedVersion }

            $lookup = Get-RegistryValueForDetection -KeyPath $keyPath -ValueName $valueName -Check32BitOn64System:$is32Bit
            if ($lookup.Error) {
                return [PSCustomObject]@{ Detected = $false; Rule = "registry/$method"; Detail = $lookup.Error }
            }
            switch ($method) {
                'exists' {
                    $ok = if ($valueName) { $lookup.ValueExists } else { $lookup.KeyExists }
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'registry/exists'; Detail = "'$keyPath' value '$valueName' exists=$ok" }
                }
                'version' {
                    $ok = Compare-DetectionValue -Actual $lookup.Value -Expected $expected -Operator $operator -Kind version
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'registry/version'; Detail = "'$keyPath\$valueName' = '$($lookup.Value)' $operator '$expected'" }
                }
                'integer' {
                    $ok = Compare-DetectionValue -Actual $lookup.Value -Expected $expected -Operator $operator -Kind integer
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'registry/integer'; Detail = "'$keyPath\$valueName' = '$($lookup.Value)' $operator '$expected'" }
                }
                'string' {
                    $ok = Compare-DetectionValue -Actual $lookup.Value -Expected $expected -Operator $operator -Kind string
                    return [PSCustomObject]@{ Detected = $ok; Rule = 'registry/string'; Detail = "'$keyPath\$valueName' = '$($lookup.Value)' $operator '$expected'" }
                }
                default {
                    return [PSCustomObject]@{ Detected = $lookup.KeyExists; Rule = "registry/$method"; Detail = "Unknown registryDetectionMethod '$method'; fell back to key existence" }
                }
            }
        }
        'script' {
            $content = [string](Get-RecipeValue $Recipe 'detectionScript')
            if ([string]::IsNullOrWhiteSpace($content)) {
                return [PSCustomObject]@{ Detected = $false; Rule = 'script'; Detail = 'detectionType is script but detectionScript is empty' }
            }
            $content = Expand-RecipeToken -Value $content -FileName $FileName -Version $Version -ProductCode $ProductCode
            $runAs32 = [bool](Get-RecipeValue $Recipe 'detectionScriptRunAs32Bit')
            $result = Invoke-DetectionScript -ScriptContent $content -LogDirectory $LogDirectory -LogName $LogName -RunAs32Bit:$runAs32
            return [PSCustomObject]@{ Detected = $result.Detected; Rule = 'script'; Detail = $result.Detail }
        }
        default {
            return [PSCustomObject]@{ Detected = $false; Rule = "unknown/$detectionType"; Detail = "Unsupported detectionType '$detectionType'" }
        }
    }
}

function Sync-RecipeHarnessSharedContent {
    <#
    .SYNOPSIS
    Syncs icons and recipe overrides with the shared location, as a Yardstick run
    does, when syncSharedContent is on in the Yardstick preferences.

    .DESCRIPTION
    Needs the Yardstick module (Yardstick.psd1) to be imported first. Never
    throws: an unreachable share, a malformed file or a missing preferences file
    is a warning, and the harness carries on with what it already has.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string] $YardstickDevPath)

    try {
        $preferences = Import-YardstickPreferences -ProjectRoot $YardstickDevPath -AllowMissing
        if ($preferences.syncSharedContent -ne $true) { return }
        $messages = Invoke-YardstickSharedContentSync -Preferences $preferences `
            -LocalOverridesPath (Get-YardstickRecipeOverridesPath -ProjectRoot $YardstickDevPath) `
            -SharedOverridesCachePath (Get-YardstickSharedRecipeOverridesCachePath -ProjectRoot $YardstickDevPath)
    } catch {
        Write-Warning "Shared icons and recipe overrides were not synced: $($_.Exception.Message)"
        return
    }
    foreach ($message in $messages) {
        switch ($message.Level) {
            'Warning' { Write-Warning $message.Message }
            'Info' { Write-Host $message.Message }
            default { Write-Verbose $message.Message }
        }
    }
}

function Import-RecipeHarnessCustomModule {
    <#
    .SYNOPSIS
    Imports every module in Modules\Custom into the global scope, as a Yardstick
    run does, so recipe scripts can call their functions without importing them.

    .DESCRIPTION
    Invoke-YardstickRun imports Modules\Custom\*.psm1 with -Scope Global -Force
    before it processes any recipe. The harness does the same at startup. A module
    that fails to import stops the harness, because it would break a Yardstick run.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string] $YardstickDevPath)

    $folder = Join-Path $YardstickDevPath 'Modules\Custom'
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return }
    foreach ($module in Get-ChildItem -LiteralPath $folder -Filter '*.psm1' -File | Sort-Object Name) {
        Import-Module $module.FullName -Scope Global -Force -ErrorAction Stop
    }
}

function Get-RecipeHarnessSoftwareDropbox {
    <#
    .SYNOPSIS
    Returns the SoftwareDropbox folder from the Yardstick preferences, resolved
    as a Yardstick run resolves it, or an empty string when none is set.

    .DESCRIPTION
    Environment variables are expanded and a relative path is anchored to the
    Yardstick root. Needs the Yardstick module (Yardstick.psd1) to be imported first.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string] $YardstickDevPath)

    [string](Import-YardstickPreferences -ProjectRoot $YardstickDevPath -AllowMissing)['SoftwareDropbox']
}

function Format-RecipeHarnessSize {
    param([double] $Bytes)
    if ($Bytes -ge 1GB) { return '{0:N1} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N0} MB' -f ($Bytes / 1MB) }
    return '{0:N0} KB' -f ($Bytes / 1KB)
}

function Format-RecipeHarnessDuration {
    param([TimeSpan] $Duration)
    if ($Duration.TotalMinutes -ge 1) { return '{0}m {1:00}s' -f [int][Math]::Floor($Duration.TotalMinutes), $Duration.Seconds }
    return '{0:N1}s' -f $Duration.TotalSeconds
}

function Get-RecipeHarnessFileManifest {
    <#
    .SYNOPSIS
    Every file under a folder, keyed by relative path, with its size and
    last-write time: enough to tell that two trees hold the same copy.
    Sub-folders (relative paths) go to -Folders when given.

    .DESCRIPTION
    Lists the tree once. On PowerShell 7 that is one .NET enumeration, about
    six times faster than Get-ChildItem on a network share (11s against 64s
    for the ZEN media's 2,500 entries).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $Path,
        [System.Collections.Generic.List[string]] $Folders
    )

    $root = (Get-Item -LiteralPath $Path -Force).FullName.TrimEnd('\')
    $entries = if ('System.IO.EnumerationOptions' -as [type]) {
        $options = [IO.EnumerationOptions]::new()
        $options.RecurseSubdirectories = $true
        $options.AttributesToSkip = 0   # include hidden and system files, as Copy-Item -Force would
        [IO.DirectoryInfo]::new($root).EnumerateFileSystemInfos('*', $options)
    } else {
        Get-ChildItem -LiteralPath $root -Recurse -Force
    }
    $manifest = [ordered]@{}
    foreach ($entry in $entries) {
        $relative = $entry.FullName.Substring($root.Length + 1)
        if ($entry -is [IO.DirectoryInfo]) {
            if ($null -ne $Folders) { $Folders.Add($relative) }
            continue
        }
        $manifest[$relative] = [pscustomobject]@{
            Length = $entry.Length
            LastWriteTimeUtc = $entry.LastWriteTimeUtc
        }
    }
    $manifest
}

function Test-RecipeHarnessManifestMatch {
    param([Parameter(Mandatory)] $Expected, [Parameter(Mandatory)] $Actual)

    if ($Expected.Count -ne $Actual.Count) { return $false }
    foreach ($key in $Expected.Keys) {
        if (-not $Actual.Contains($key)) { return $false }
        $e = $Expected[$key]; $a = $Actual[$key]
        # Copies keep the source's last-write time; allow FAT/SMB's 2-second granularity.
        if ($e.Length -ne $a.Length -or [Math]::Abs(($e.LastWriteTimeUtc - $a.LastWriteTimeUtc).TotalSeconds) -gt 2) { return $false }
    }
    $true
}

function Copy-RecipeHarnessStagedMedia {
    <#
    .SYNOPSIS
    Puts a copy of staged media (a manual-download recipe's software dropbox
    folder) into an empty build folder, printing progress as it goes.

    .DESCRIPTION
    Staged media can be gigabytes on a network share, and Copy-Item prints
    nothing while it works. This prints the size up front, progress while it
    copies, and the time it took.

    When one of -ReuseFrom (earlier runs' build folders, newest first) holds
    exactly the same files as the source (relative path, size, last-write
    time), its files are hard-linked instead of copied again: instant, and no
    extra disk. Only earlier harness copies are linked, never the source, so
    the staged media itself is never shared with a build folder. If linking
    fails (another volume, a file system without hard links), it copies.

    Returns Mode ('Copied' or 'Linked'), Files, Bytes, ReusedFrom and Elapsed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $Source,
        [Parameter(Mandatory)][string] $Destination,
        [string[]] $ReuseFrom = @()
    )

    $clock = [Diagnostics.Stopwatch]::StartNew()
    $sourceRoot = (Get-Item -LiteralPath $Source -Force).FullName.TrimEnd('\')
    $destinationRoot = (New-Item -ItemType Directory -Path $Destination -Force).FullName.TrimEnd('\')
    Write-Host "Reading the staged media in $sourceRoot..."
    $folders = [System.Collections.Generic.List[string]]::new()
    $manifest = Get-RecipeHarnessFileManifest -Path $sourceRoot -Folders $folders
    $totalBytes = [long]0
    foreach ($entry in $manifest.Values) { $totalBytes += $entry.Length }
    $sizeText = Format-RecipeHarnessSize $totalBytes

    $result = [ordered]@{ Mode = 'Copied'; Files = $manifest.Count; Bytes = $totalBytes; ReusedFrom = $null; Elapsed = $null }

    $reuse = $null
    foreach ($candidate in $ReuseFrom) {
        if (-not $candidate -or -not (Test-Path -LiteralPath $candidate -PathType Container)) { continue }
        if (Test-RecipeHarnessManifestMatch -Expected $manifest -Actual (Get-RecipeHarnessFileManifest -Path $candidate)) {
            $reuse = (Get-Item -LiteralPath $candidate -Force).FullName.TrimEnd('\')
            break
        }
    }

    foreach ($folder in $folders) {
        New-Item -ItemType Directory -Path (Join-Path $destinationRoot $folder) -Force | Out-Null
    }

    $linked = 0
    if ($reuse) {
        Write-Host "Linking $($manifest.Count) files ($sizeText) from the identical copy in $reuse instead of copying them again..."
        try {
            foreach ($relative in $manifest.Keys) {
                New-Item -ItemType HardLink -Path (Join-Path $destinationRoot $relative) -Target (Join-Path $reuse $relative) -ErrorAction Stop | Out-Null
                $linked++
            }
            $result.Mode = 'Linked'
            $result.ReusedFrom = $reuse
        } catch {
            Write-Host "Could not link from the earlier copy ($($_.Exception.Message)); copying instead."
            # Drop the links made so far: copying over a hard link would write
            # into the earlier run's file.
            if ($linked) {
                foreach ($relative in @($manifest.Keys)[0..($linked - 1)]) {
                    Remove-Item -LiteralPath (Join-Path $destinationRoot $relative) -Force
                }
            }
        }
    }

    if ($result.Mode -eq 'Copied') {
        Write-Host "Copying $($manifest.Count) files ($sizeText) from $sourceRoot..."
        $copied = [long]0
        $lastReport = [Diagnostics.Stopwatch]::StartNew()
        $nextPercent = 10
        foreach ($relative in $manifest.Keys) {
            $length = $manifest[$relative].Length
            $target = Join-Path $destinationRoot $relative
            if ($length -ge 1GB) {
                Write-Host "  Copying $relative ($(Format-RecipeHarnessSize $length))..."
            }
            # File.Copy keeps the last-write time, as Copy-Item does.
            [IO.File]::Copy((Join-Path $sourceRoot $relative), $target, $true)
            $copied += $length
            $percent = if ($totalBytes) { [int][Math]::Floor(100 * $copied / $totalBytes) } else { 100 }
            if ($percent -ge $nextPercent -or $lastReport.Elapsed.TotalSeconds -ge 30) {
                Write-Host ("  {0}% · {1} of {2} · {3}" -f $percent, (Format-RecipeHarnessSize $copied), $sizeText, (Format-RecipeHarnessDuration $clock.Elapsed))
                $nextPercent = ([int][Math]::Floor($percent / 10) + 1) * 10
                $lastReport.Restart()
            }
        }
    }

    $result.Elapsed = $clock.Elapsed
    $verb = if ($result.Mode -eq 'Linked') { 'Linked' } else { 'Copied' }
    Write-Host "$verb $($manifest.Count) files ($sizeText) in $(Format-RecipeHarnessDuration $clock.Elapsed)."
    [pscustomobject]$result
}

Export-ModuleMember -Function Test-IsElevated, Expand-RecipeString, Expand-RecipeToken,
ConvertTo-ComparableVersion, Compare-DetectionValue, Get-InstalledPackage,
Get-SystemSnapshot, Compare-SystemSnapshot, Invoke-TestProcess, Invoke-CommandLine,
Invoke-DetectionScript, Get-RegistryValueForDetection, Test-RecipeDetection,
Sync-RecipeHarnessSharedContent, Import-RecipeHarnessCustomModule, Get-RecipeHarnessSoftwareDropbox, Copy-RecipeHarnessStagedMedia
