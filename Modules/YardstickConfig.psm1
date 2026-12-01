# Yardstick preferences: one loader shared by every entry script.
#
# A preferences file used to have to spell out every folder as an absolute path and
# every default* key, because the runner had no fallback for most of them - a missing
# defaultInstallExperience only surfaced as a parameter-binding error at upload time.
# This module supplies a built-in default for each of those keys, resolves relative
# folder paths against the Yardstick root, and validates the result up front, so a
# preferences file only has to carry what is genuinely site-specific.

. (Join-Path (Split-Path -Parent $PSScriptRoot) 'ProjectLayout.ps1')

# Folder keys that always have a value. Each maps to a property of the layout
# manifest (Yardstick.Project.psd1) or, for folders the manifest does not name, to a
# path relative to the Yardstick root.
$Script:DefaultedFolderKeys = [ordered]@{
    Recipes    = 'RecipesPath'
    Icons      = 'IconsPath'
    Buildspace = 'BuildSpace'
    Published  = 'Published'
    Temp       = 'Temp'
    Scripts    = 'Scripts'
    Tools      = 'Tools'
    Secrets    = 'Secrets'
}

# Folder keys that are off unless set. A blank value is meaningful here (it disables
# the feature), so these are resolved when present but never defaulted.
$Script:OptionalFolderKeys = @('SoftwareDropbox', 'SoftwareArchive', 'Backup', 'SharedIcons')

# File keys that are off unless set. Resolved like the optional folders, but checked
# as files.
$Script:OptionalFileKeys = @('SharedRecipeOverrides')

# Folders the runner writes into and therefore creates when they are missing.
# Recipes is deliberately absent: an empty recipe folder is a misconfiguration, not
# something to paper over.
$Script:CreatedFolderKeys = @('Temp', 'Buildspace', 'Published', 'Scripts', 'Icons', 'Tools')

# Mirrors the ValidateSet attributes on Add-YardstickWin32App and
# New-YardstickWin32AppRequirementRule (Modules\YardstickIntune.psm1). A unit test
# keeps the two in step.
$Script:AllowedValues = @{
    defaultInstallExperience = @('system', 'user')
    defaultRestartBehavior   = @('basedOnReturnCode', 'allow', 'suppress', 'force')
    defaultArchitecture      = @('none', 'x64', 'x86', 'arm64', 'x64x86', 'AllWithARM64')
    defaultMinOSVersion      = @('W10_1607', 'W10_1703', 'W10_1709', 'W10_1803', 'W10_1809', 'W10_1903', 'W10_1909', 'W10_2004', 'W10_20H2', 'W10_21H1', 'W10_21H2', 'W10_22H2', 'W11_21H2', 'W11_22H2', 'W11_23H2', 'W11_24H2')
}

# Preference lists that Yardstick sends to Graph as Entra group object IDs.
$Script:GroupIdListKeys = @('defaultDeploymentGroups', 'defaultGroupsSkipAutoUpdates')

# Keys that were renamed. A file that still uses the old name keeps working, and
# Test-YardstickPreferences asks for it to be renamed.
$Script:RenamedKeys = [ordered]@{
    dependentApplicationBlacklist = 'dependentApplicationBlocklist'
}


function Get-YardstickDefaultPreferences {
    <#
    .SYNOPSIS
    Returns the built-in value for every preference that has a safe default.

    .DESCRIPTION
    Only keys whose absence used to break a run, or that already had a hard-coded
    fallback in the runner, are listed. Keys where "unset" has its own meaning -
    Backup, SoftwareDropbox, adminEmailRecipient, credentialExpirationEmailEnabled -
    are deliberately left out so an omitted key behaves exactly as it always has.

    .PARAMETER ProjectRoot
    The Yardstick root folder. Default folder paths are resolved against it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ProjectRoot
    )

    $layout = Get-YardstickProjectLayout -ProjectRoot $ProjectRoot

    $defaults = [ordered]@{}
    foreach ($key in $Script:DefaultedFolderKeys.Keys) {
        $layoutKey = $Script:DefaultedFolderKeys[$key]
        $defaults[$key] = if ($layout.PSObject.Properties[$layoutKey]) {
            $layout.$layoutKey
        } else {
            Join-Path $layout.ProjectRoot $layoutKey
        }
    }

    # Installations that predate the Local\ layout keep their secret vaults in the
    # root Secrets folder. Get-Secrets makes the same choice.
    $legacySecrets = Join-Path $layout.ProjectRoot 'Secrets'
    if (-not (Test-Path -LiteralPath $defaults.Secrets -PathType Container) -and
        (Test-Path -LiteralPath $legacySecrets -PathType Container)) {
        $defaults.Secrets = $legacySecrets
    }

    $builtIn = [ordered]@{
        backupVersionsToKeep                        = 3
        credentialTarget                            = 'Yardstick:IntuneGraph'
        credentialExpirationWarningDays             = 30
        credentialExpirationEmailIntervalHours      = 24

        defaultNumVersionsToKeep                    = 2
        defaultSupersedence                         = $true
        defaultUninstallPreviousVersion             = $false
        defaultAutoUpdate                           = $true
        useDetectAnchor                             = $true
        autoHealInterruptedUploads                  = $true
        defaultMaximumInstallationTimeInMinutes     = 60
        defaultMinOSVersion                         = 'W10_20H2'
        defaultInstallExperience                    = 'system'
        defaultRestartBehavior                      = 'suppress'
        defaultAllowUserUninstall                   = $true
        defaultIs32BitApp                           = $false
        defaultArchitecture                         = 'none'
        defaultRequiresApproval                     = $false
        defaultDetectionScriptFileExtension         = 'ps1'
        defaultDetectionScriptRunAs32Bit            = $false
        defaultDetectionScriptEnforceSignatureCheck = $false
        defaultAllowDependentLinkUpdates            = $true
        defaultDeadlineDateOffset                   = 0
        defaultAvailableDateOffset                  = 0

        webRequestTimeoutSeconds                    = 120
        recipeStageTimeoutMinutes                   = 60
        packagingTimeoutMinutes                     = 30
        bitsStallTimeoutMinutes                     = 15

        syncSharedContent                           = $false
        syncOverrideDeletions                       = $false
        developmentOnly                             = $false

        syncRecipes                                 = $false
        recipeRepository                            = 'jeffpearson1/Yardstick@main'
        additionalRecipeRepositories                = @()
        requireRecipeEvidence                       = $false

        emailNotificationEnabled                    = $false
        emailDeliveryMethod                         = 'outlook'
        emailSubject                                = 'Yardstick Application Update Report'
        emailSenderName                             = 'Yardstick Automation'
        emailPromptBeforeSending                    = $false
        smtpPort                                    = 25
        smtpUseSsl                                  = $false
        smtpCredentialTarget                        = 'Yardstick:Smtp'

        dependentLinkUpdateEnabled                  = $true
        dependentLinkUpdateRetryCount               = 3
        dependentLinkUpdateRetryDelaySeconds        = 5
        dependentLinkUpdateTimeoutSeconds           = 60
    }
    foreach ($key in $builtIn.Keys) {
        $defaults[$key] = $builtIn[$key]
    }

    $defaults
}


function Test-YardstickBlankValue {
    param($Value)
    $null -eq $Value -or ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value))
}


function ConvertFrom-YardstickQuotedPath {
    <#
    .SYNOPSIS
    Trims a path and removes one pair of quotes around it, as Explorer's
    "Copy as path" adds.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Path)

    if ($null -eq $Path) { return '' }
    $value = $Path.Trim()
    if ($value.Length -ge 2) {
        $first = $value[0]
        if (($first -eq [char]'"' -or $first -eq [char]"'") -and $value[-1] -eq $first) {
            $value = $value.Substring(1, $value.Length - 2).Trim()
        }
    }
    $value
}


function Resolve-YardstickPreferencePath {
    <#
    .SYNOPSIS
    Expands environment variables in a folder preference and anchors a relative
    path to the Yardstick root. Absolute and UNC paths pass through unchanged, and
    quotes around the path are dropped.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ProjectRoot
    )

    $expanded = [Environment]::ExpandEnvironmentVariables((ConvertFrom-YardstickQuotedPath $Path))
    if ($expanded -match '<REPLACE_') {
        # Leave template placeholders untouched so validation can name them.
        return $expanded
    }
    if ([IO.Path]::IsPathRooted($expanded)) {
        return $expanded
    }
    [IO.Path]::GetFullPath((Join-Path $ProjectRoot $expanded))
}


function Import-YardstickPreferences {
    <#
    .SYNOPSIS
    Loads preferences.yaml, fills in built-in defaults and resolves folder paths.

    .DESCRIPTION
    Returns the same hashtable the runner has always used as $Prefs. A key set in
    the file always wins; a key that is absent or blank takes its built-in default.
    Relative folder paths are anchored to the Yardstick root, so a preferences file
    can say "Temp: Artifacts\Temp" instead of an absolute path.

    .PARAMETER ProjectRoot
    The Yardstick root folder.

    .PARAMETER Path
    Read this preferences file instead of the one the project layout points at.

    .PARAMETER AllowMissing
    Return the built-in defaults when no preferences file exists, instead of
    throwing. For helper scripts that can run before setup is complete.

    .PARAMETER CreateFolders
    Create the working folders (Temp, Buildspace, Published, Scripts, Icons, Tools)
    when they do not exist.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ProjectRoot,

        [string]$Path,

        [switch]$AllowMissing,

        [switch]$CreateFolders
    )

    $root = (Resolve-Path -LiteralPath $ProjectRoot -ErrorAction Stop).ProviderPath
    if (-not $Path) {
        $Path = Get-YardstickPreferencesPath -ProjectRoot $root
    }

    $prefs = $null
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        if (-not (Get-Command ConvertFrom-Yaml -ErrorAction SilentlyContinue)) {
            throw "The PowerShell module 'powershell-yaml' is required to read '$Path'. Install it with: Install-Module powershell-yaml -Scope CurrentUser (or run .\Install-Yardstick.ps1)."
        }
        $prefs = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Yaml
    } elseif (-not $AllowMissing) {
        throw "No Yardstick preferences file was found at '$Path'. Run .\Install-Yardstick.ps1 to create one, or copy Config\Preferences.example.yaml to that location."
    }

    # An empty file parses to $null; a hashtable from ConvertFrom-Yaml is already
    # case-insensitive, which the runner has always relied on.
    if ($prefs -isnot [hashtable]) {
        $prefs = @{}
    }

    foreach ($oldKey in $Script:RenamedKeys.Keys) {
        $newKey = $Script:RenamedKeys[$oldKey]
        if ($prefs.ContainsKey($oldKey) -and (Test-YardstickBlankValue $prefs[$newKey])) {
            $prefs[$newKey] = $prefs[$oldKey]
        }
    }

    $defaults = Get-YardstickDefaultPreferences -ProjectRoot $root
    foreach ($key in $defaults.Keys) {
        if (-not $prefs.ContainsKey($key) -or (Test-YardstickBlankValue $prefs[$key])) {
            $prefs[$key] = $defaults[$key]
        }
    }

    foreach ($key in @($Script:DefaultedFolderKeys.Keys) + $Script:OptionalFolderKeys + $Script:OptionalFileKeys) {
        if (-not (Test-YardstickBlankValue $prefs[$key])) {
            $prefs[$key] = Resolve-YardstickPreferencePath -Path ([string]$prefs[$key]) -ProjectRoot $root
        }
    }

    if ($CreateFolders) {
        Initialize-YardstickFolders -Preferences $prefs | Out-Null
    }

    $prefs
}


function Initialize-YardstickFolders {
    <#
    .SYNOPSIS
    Creates the working folders a run writes into. Returns the folders it created.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Preferences
    )

    foreach ($key in $Script:CreatedFolderKeys) {
        $folder = [string]$Preferences[$key]
        if ([string]::IsNullOrWhiteSpace($folder) -or $folder -match '<REPLACE_') {
            continue
        }
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
            if ($PSCmdlet.ShouldProcess($folder, "Create $key folder")) {
                New-Item -ItemType Directory -Path $folder -Force | Out-Null
                $folder
            }
        }
    }
}


function Get-YardstickPreferenceAllowedValues {
    <#
    .SYNOPSIS
    Returns the values a preference key accepts, or nothing when it is free-form.
    #>
    param([Parameter(Mandatory)][string]$Key)
    foreach ($name in $Script:AllowedValues.Keys) {
        if ($name -eq $Key) { return $Script:AllowedValues[$name] }
    }
}


function Get-YardstickFolderProblem {
    <#
    .SYNOPSIS
    Returns why a folder cannot be opened, or nothing when it can.

    .DESCRIPTION
    Test-Path says only $false, which reads the same for a mistyped path and a
    share that refused the account's credentials. Listing the folder surfaces
    Windows' own reason.
    #>
    param([Parameter(Mandatory)][string]$Path)
    try {
        $entries = [System.IO.Directory]::EnumerateFileSystemEntries($Path).GetEnumerator()
        try { [void]$entries.MoveNext() } finally { $entries.Dispose() }
    } catch {
        $_.Exception.GetBaseException().Message.Trim()
    }
}


function Resolve-YardstickSharedRecipeOverridesPath {
    <#
    .SYNOPSIS
    Returns the shared recipe overrides file a SharedRecipeOverrides value means.

    .DESCRIPTION
    A folder means the recipeOverrides.yaml file in it. So does a path without a
    .yaml or .yml extension that is not an existing file, because a folder that
    does not exist yet, or sits on a share that is offline, cannot be told apart
    from a file any other way. Anything else is returned unchanged.

    Sync-YardstickSharedRecipeOverrides applies the same rule; YardstickSupport
    does not load this module.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return [string]$Path }
    if ((Test-Path -LiteralPath $Path -PathType Container) -or
        ([IO.Path]::GetExtension($Path) -notin '.yaml', '.yml' -and -not (Test-Path -LiteralPath $Path -PathType Leaf))) {
        return Join-Path $Path 'recipeOverrides.yaml'
    }
    $Path
}


function ConvertTo-YardstickUncPath {
    <#
    .SYNOPSIS
    Replaces a mapped network drive letter in a path with the share it maps to.

    .DESCRIPTION
    Drive mappings belong to the signed-in session. Elevated processes and the
    scheduled task do not see them (unless EnableLinkedConnections is set), so
    a stored Z:\ path would not resolve there. Local drives, unmapped letters and
    paths without a drive letter are returned unchanged.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Path)

    if ([string]$Path -notmatch '^([A-Za-z]):([\\/].*)?$') { return [string]$Path }
    $rest = ([string]$Matches[2]).Replace('/', '\')
    $drive = Get-PSDrive -Name $Matches[1] -PSProvider FileSystem -ErrorAction SilentlyContinue
    $root = if ($drive) { [string]$drive.DisplayRoot }
    if (-not $root -or -not $root.StartsWith('\\')) { return $Path }
    $root.TrimEnd('\') + $(if ($rest) { $rest } else { '\' })
}


function ConvertTo-YardstickComparablePath {
    <#
    .SYNOPSIS
    Writes a resolved path in one form, so two ways of writing the same location
    compare equal.

    .DESCRIPTION
    For a fully qualified path, forward slashes become backslashes and . and ..
    segments and doubled separators collapse. A trailing separator is dropped
    except after a drive root (C:\), so \\server\share and \\server\share\ are the
    same. Case is left alone: PowerShell's -eq and -ne ignore it. Anything else (a
    template placeholder, a relative path) only loses its trailing separator.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    $value = $Path
    if ($value -match '^([A-Za-z]:[\\/]|[\\/]{2}[^\\/?.])') {
        try { $value = [IO.Path]::GetFullPath($value) } catch { $value = $Path }
    }
    if ($value -match '^[A-Za-z]:[\\/]?$') { return $value }
    $value.TrimEnd('\', '/')
}


function Test-YardstickPreferences {
    <#
    .SYNOPSIS
    Validates a loaded preferences hashtable.

    .DESCRIPTION
    Errors are settings that would make every recipe fail - a value Intune will
    reject, a template placeholder that was never filled in, a missing recipe
    folder. Warnings are settings that only affect an optional feature such as
    email or backups.

    .OUTPUTS
    PSCustomObject with IsValid, Errors and Warnings, the same shape as
    Test-Prerequisites.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Preferences
    )

    $errors = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    foreach ($key in @($Preferences.Keys)) {
        foreach ($item in @($Preferences[$key])) {
            if ($item -is [string] -and $item -match '<REPLACE_[A-Z_]*>') {
                $errors.Add("Preference '$key' still contains the template placeholder '$($Matches[0])'. Replace it with a real value, or delete the key to use the default.")
                break
            }
        }
    }

    foreach ($oldKey in $Script:RenamedKeys.Keys) {
        if ($Preferences.ContainsKey($oldKey)) {
            $warnings.Add("Preference '$oldKey' has been renamed to '$($Script:RenamedKeys[$oldKey])'. It still works for now; rename it in your preferences file.")
        }
    }

    $recipes = [string]$Preferences.Recipes
    if ([string]::IsNullOrWhiteSpace($recipes) -or -not (Test-Path -LiteralPath $recipes -PathType Container)) {
        $errors.Add("The Recipes folder '$recipes' does not exist.")
    }

    foreach ($key in $Script:AllowedValues.Keys) {
        $value = $Preferences[$key]
        if (-not (Test-YardstickBlankValue $value) -and ([string]$value -notin $Script:AllowedValues[$key])) {
            $errors.Add("Preference '$key' is '$value', which Intune does not accept. Use one of: $($Script:AllowedValues[$key] -join ', ').")
        }
    }

    foreach ($key in $Script:GroupIdListKeys) {
        foreach ($item in @($Preferences[$key])) {
            if (Test-YardstickBlankValue $item) { continue }
            $guid = [guid]::Empty
            if (-not [guid]::TryParse([string]$item, [ref]$guid)) {
                $errors.Add("Preference '$key' contains '$item', which is not an Entra group object ID (a GUID).")
            }
        }
    }

    $numVersions = $Preferences.defaultNumVersionsToKeep -as [int]
    if ($null -eq $numVersions -or $numVersions -lt 1) {
        $errors.Add("Preference 'defaultNumVersionsToKeep' is '$($Preferences.defaultNumVersionsToKeep)'. It must be a whole number of at least 1.")
    }

    foreach ($key in 'defaultDeadlineDateOffset', 'defaultAvailableDateOffset', 'defaultMaximumInstallationTimeInMinutes') {
        $value = $Preferences[$key]
        if (-not (Test-YardstickBlankValue $value) -and $null -eq ($value -as [int])) {
            $errors.Add("Preference '$key' is '$value'. It must be a whole number.")
        }
    }

    if ($Preferences.emailNotificationEnabled -eq $true) {
        $method = ([string]$Preferences.emailDeliveryMethod).ToLowerInvariant()
        if ($method -notin 'outlook', 'smtp') {
            $warnings.Add("emailDeliveryMethod '$($Preferences.emailDeliveryMethod)' is not 'outlook' or 'smtp'. Outlook will be used.")
        }
        if ($method -eq 'smtp') {
            foreach ($key in 'smtpServer', 'emailSendFromAddress') {
                if (Test-YardstickBlankValue $Preferences[$key]) {
                    $warnings.Add("emailDeliveryMethod is smtp but '$key' is not set, so the email report cannot be sent.")
                }
            }
        }
        if ((Test-YardstickBlankValue $Preferences.emailRecipient) -and (Test-YardstickBlankValue $Preferences.adminEmailRecipient)) {
            $warnings.Add("Email notifications are enabled but neither 'emailRecipient' nor 'adminEmailRecipient' is set.")
        }
    }

    $syncShared = $Preferences.syncSharedContent -eq $true
    foreach ($key in $Script:OptionalFolderKeys) {
        # The shared paths are read only when sync is on, so an offline share does
        # not matter while it is off.
        if ($key -eq 'SharedIcons' -and -not $syncShared) { continue }
        $folder = [string]$Preferences[$key]
        if (-not [string]::IsNullOrWhiteSpace($folder) -and $folder -notmatch '<REPLACE_' -and
            ($problem = Get-YardstickFolderProblem -Path $folder)) {
            $warnings.Add("The $key folder '$folder' is not reachable: $problem")
        }
    }

    if ($syncShared) {
        if ((Test-YardstickBlankValue $Preferences.SharedIcons) -and (Test-YardstickBlankValue $Preferences.SharedRecipeOverrides)) {
            $warnings.Add("syncSharedContent is on but neither 'SharedIcons' nor 'SharedRecipeOverrides' is set, so there is nothing to sync.")
        }
        $sharedOverrides = [string]$Preferences.SharedRecipeOverrides
        if (-not [string]::IsNullOrWhiteSpace($sharedOverrides) -and $sharedOverrides -notmatch '<REPLACE_') {
            # Setup used to store a folder that did not exist yet as the file. The
            # sync uses the recipeOverrides.yaml file in it instead.
            $sharedFile = Resolve-YardstickSharedRecipeOverridesPath -Path $sharedOverrides
            if ($sharedFile -ne $sharedOverrides) {
                $warnings.Add("SharedRecipeOverrides '$sharedOverrides' is a folder (or has no .yaml extension), so the recipeOverrides.yaml file in it is used. Set SharedRecipeOverrides to '$sharedFile' to make that explicit.")
                $sharedOverrides = $sharedFile
            }
            if (-not (Test-Path -LiteralPath $sharedOverrides -PathType Leaf)) {
                # A missing file in a reachable folder is created by the first sync.
                $parent = Split-Path -Parent $sharedOverrides
                if (-not $parent -or ($problem = Get-YardstickFolderProblem -Path $parent)) {
                    $warnings.Add("The SharedRecipeOverrides file '$sharedOverrides' is not reachable. Runs will use the last synced copy, if there is one.")
                }
            }
        }
    }

    # Recipe repositories are owner/name or owner/name@branch. The same check as
    # ConvertFrom-YardstickRecipeRepositorySpec, which the sync uses.
    $repositorySpecs = @(@($Preferences.recipeRepository) + @($Preferences.additionalRecipeRepositories) |
        Where-Object { -not (Test-YardstickBlankValue $_) })
    foreach ($spec in $repositorySpecs) {
        if ([string]$spec -notmatch '^\s*[A-Za-z0-9][A-Za-z0-9-]*/[A-Za-z0-9._-]+(@[^\s@]+)?\s*$') {
            $errors.Add("Recipe repository '$spec' is not a GitHub repository. Use owner/name, or owner/name@branch.")
        }
    }
    if ($Preferences.syncRecipes -eq $true -and $repositorySpecs.Count -eq 0) {
        $warnings.Add("syncRecipes is on but neither 'recipeRepository' nor 'additionalRecipeRepositories' is set, so there is nothing to sync.")
    }
    if ($Preferences.requireRecipeEvidence -eq $true -and $Preferences.syncRecipes -ne $true) {
        $warnings.Add("requireRecipeEvidence only applies to synced recipes, and syncRecipes is off.")
    }

    [PSCustomObject]@{
        IsValid  = ($errors.Count -eq 0)
        Errors   = [string[]]$errors
        Warnings = [string[]]$warnings
    }
}


Export-ModuleMember -Function @(
    'Get-YardstickDefaultPreferences',
    'Import-YardstickPreferences',
    'Initialize-YardstickFolders',
    'Test-YardstickPreferences',
    'Get-YardstickPreferenceAllowedValues',
    'ConvertFrom-YardstickQuotedPath',
    'Get-YardstickFolderProblem',
    'Resolve-YardstickSharedRecipeOverridesPath',
    'ConvertTo-YardstickUncPath',
    'ConvertTo-YardstickComparablePath',
    'Resolve-YardstickPreferencePath',
    'Get-YardstickProjectLayout',
    'Get-YardstickPreferencesPath',
    'Get-YardstickRecipeOverridesPath',
    'Get-YardstickSharedRecipeOverridesCachePath',
    'Get-YardstickRecipeRunHistoryPath'
)
