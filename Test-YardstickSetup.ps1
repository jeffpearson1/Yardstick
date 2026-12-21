#Requires -Version 7.0
<#
.SYNOPSIS
Checks that Yardstick is set up correctly on this machine.

.DESCRIPTION
Runs every check a working install depends on and prints one line per check:

    [ OK ]  the check passed
    [WARN]  an optional feature will not work, or something needs attention soon
    [FAIL]  normal runs will fail until this is fixed

It covers PowerShell and its modules, preferences.yaml, the working folders and
files the current account cannot change, the stored Intune credential and the
Graph permissions it actually has, the client secret's expiry,
IntuneWinAppUtil.exe, email delivery, the scheduled task and recipes without
icons.

Nothing is changed, except that a scratch file is written to (and removed from)
each working folder to prove it is writable. Run it after Install-Yardstick.ps1,
after changing preferences, or before a scheduled run as a pre-flight check.

On a development-only instance (developmentOnly: true), the Intune, email and
scheduled task checks are skipped.

The Intune credential is stored per Windows user, so run this as the account
that runs Yardstick (for example the scheduled task's account).

.PARAMETER Offline
Skip the checks that sign in to Microsoft Graph.

.PARAMETER PassThru
Also return the check results as objects (Area, Check, Level, Message).

.PARAMETER ProjectRoot
The Yardstick folder to check. Defaults to the folder this script is in. The
check always runs this script's own modules, whichever folder it checks.

.EXAMPLE
.\Test-YardstickSetup.ps1

.EXAMPLE
.\Test-YardstickSetup.ps1 -Offline

.OUTPUTS
Exit code 0 when nothing failed, 1 when at least one check failed.
#>
[CmdletBinding()]
param(
    [switch]$Offline,
    [switch]$PassThru,
    [string]$ProjectRoot = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'
$ProjectRoot = (Get-Item -LiteralPath $ProjectRoot).FullName

# Write-Log (used by the credential and support modules) needs somewhere to write.
# The installer calls this script with its own log already set up, so keep that.
if (-not $Global:LogLocation) { $Global:LogLocation = $ProjectRoot }
if (-not $Global:LogFile) { $Global:LogFile = 'YSetupCheck.log' }

$results = [System.Collections.Generic.List[object]]::new()
$developmentOnly = $false

function Add-Check {
    param(
        [Parameter(Mandatory)][string]$Check,
        [Parameter(Mandatory)][ValidateSet('OK', 'Warn', 'Fail', 'Info', 'Skip')][string]$Level,
        [Parameter(Mandatory)][string]$Message
    )
    $results.Add([pscustomobject]@{ Area = $script:Area; Check = $Check; Level = $Level; Message = $Message })
    if (Get-Command Write-YardstickSetupStatus -ErrorAction SilentlyContinue) {
        Write-YardstickSetupStatus -Message $Message -Level $Level
    } else {
        $tag = @{ OK = '[ OK ]'; Warn = '[WARN]'; Fail = '[FAIL]'; Skip = '[SKIP]'; Info = '[ .. ]' }[$Level]
        Write-Host "$tag $Message"
    }
}

function Start-Area {
    param([string]$Name)
    $script:Area = $Name
    Write-Host ''
    Write-Host $Name -ForegroundColor Cyan
}

function Test-FolderWritable {
    param([string]$Folder)
    $probe = Join-Path $Folder ".yardstick-write-test-$PID.tmp"
    try {
        [IO.File]::WriteAllText($probe, 'ok')
        Remove-Item -LiteralPath $probe -Force
        $true
    } catch {
        $false
    }
}

function Get-MissingIconCount {
    # Reads id / displayName / iconFile / base from every recipe, with `base:`
    # inheritance applied (base names a recipe file, as in Merge-RecipeWithBase).
    # Only these top-level keys are needed, so a line regex avoids a YAML parse.
    # Missing is one entry per missing icon file; recipes that share an icon are
    # grouped, and a recipe with no iconFile counts under its id.
    param([string[]]$RecipeFolder, [string]$IconsFolder)

    $raw = [ordered]@{}
    foreach ($folder in $RecipeFolder) {
        if (-not $folder -or -not (Test-Path -LiteralPath $folder -PathType Container)) { continue }
        foreach ($file in Get-ChildItem -LiteralPath $folder -File | Where-Object { $_.Extension -in '.yaml', '.yml' }) {
            if ($raw.Contains($file.BaseName)) { continue }
            $fields = @{ id = ''; displayName = ''; iconFile = ''; base = '' }
            $text = [System.IO.File]::ReadAllText($file.FullName)
            foreach ($m in [regex]::Matches($text, '(?m)^(id|displayName|iconFile|base):[ \t]*(.*?)[ \t]*\r?$')) {
                $value = $m.Groups[2].Value
                if ($value -match '^"([^"]*)"' -or $value -match "^'([^']*)'") { $value = $Matches[1] }
                else { $value = ($value -replace '\s+#.*$', '').Trim() }
                if (-not $fields[$m.Groups[1].Value]) { $fields[$m.Groups[1].Value] = $value }
            }
            $raw[$file.BaseName] = $fields
        }
    }

    $missing = foreach ($key in $raw.Keys) {
        $recipe = $raw[$key]
        $id = if ($recipe.id) { $recipe.id } else { $key }
        $displayName = $recipe.displayName
        $iconFile = $recipe.iconFile
        $parent = $recipe.base
        $depth = 0
        while ($parent -and $raw.Contains($parent) -and $depth -lt 10 -and (-not $displayName -or -not $iconFile)) {
            if (-not $displayName) { $displayName = $raw[$parent].displayName }
            if (-not $iconFile) { $iconFile = $raw[$parent].iconFile }
            $parent = $raw[$parent].base
            $depth++
        }
        if ($iconFile -and (Test-Path -LiteralPath (Join-Path $IconsFolder $iconFile) -PathType Leaf)) { continue }
        [pscustomobject]@{
            FileName    = if ($iconFile) { $iconFile.ToLowerInvariant() } else { "$($id.ToLowerInvariant()).png" }
            DisplayName = if ($displayName) { $displayName } else { $id }
        }
    }
    [pscustomobject]@{
        Recipes = $raw.Count
        Missing = @($missing | Group-Object FileName | ForEach-Object { $_.Group[0] } | Sort-Object DisplayName)
    }
}

Write-Host ''
Write-Host 'Yardstick setup check' -ForegroundColor Cyan
Write-Host "Folder: $ProjectRoot" -ForegroundColor DarkGray
Write-Host "User:   $env:USERDOMAIN\$env:USERNAME" -ForegroundColor DarkGray


#region PowerShell and modules

Start-Area 'PowerShell'
Add-Check 'PowerShell' OK "PowerShell $($PSVersionTable.PSVersion)"

if (-not (Get-Module -ListAvailable -Name 'powershell-yaml')) {
    Add-Check 'powershell-yaml' Fail "The powershell-yaml module is not installed. Run .\Install-Yardstick.ps1 -Step Prerequisites, or: Install-Module powershell-yaml -Scope CurrentUser"
    Write-Host ''
    Write-Host 'Fix the failure above, then run this check again.' -ForegroundColor Red
    if ($PassThru) { $results }
    exit 1
}

Import-Module powershell-yaml
# Reload the module so a session that imported it before an update runs the
# current code. Not when Test-YardstickSetup in the module runs this script: that
# would unload the module out from under the command.
$calledFromModule = [bool](Get-PSCallStack | Where-Object { $_.InvocationInfo.MyCommand.ModuleName -eq 'Yardstick' })
Import-Module (Join-Path $PSScriptRoot 'Yardstick.psd1') -Force:(-not $calledFromModule)

$prefs = Import-YardstickPreferences -ProjectRoot $ProjectRoot -AllowMissing
$prerequisites = Test-Prerequisites -ToolsPath $prefs.Tools
foreach ($message in $prerequisites.Errors) { Add-Check 'Prerequisites' Fail $message }
foreach ($message in $prerequisites.Warnings) { Add-Check 'Prerequisites' Warn $message }
if (-not $prerequisites.Errors) { Add-Check 'Prerequisites' OK 'Required modules and tools are available.' }

#endregion


#region Preferences and folders

Start-Area 'Preferences'
$prefsPath = Get-YardstickPreferencesPath -ProjectRoot $ProjectRoot
$havePreferences = $prefsPath -and (Test-Path -LiteralPath $prefsPath -PathType Leaf)
if ($havePreferences) {
    try {
        $prefs = Import-YardstickPreferences -ProjectRoot $ProjectRoot
        Add-Check 'Preferences file' OK "Preferences: $prefsPath"
        $developmentOnly = $prefs.developmentOnly -eq $true
        if ($developmentOnly) {
            Add-Check 'Instance' Info 'Development-only instance (developmentOnly: true): for the recipe harness, never connects to Intune.'
        }
    } catch {
        $havePreferences = $false
        Add-Check 'Preferences file' Fail "Could not read '$prefsPath': $($_.Exception.Message)"
    }
} else {
    Add-Check 'Preferences file' Fail 'No preferences.yaml found. Run .\Install-Yardstick.ps1 to create one.'
}

if ($havePreferences) {
    $check = Test-YardstickPreferences -Preferences $prefs
    foreach ($message in $check.Errors) { Add-Check 'Preferences' Fail $message }
    foreach ($message in $check.Warnings) { Add-Check 'Preferences' Warn $message }
    if (-not $check.Errors -and -not $check.Warnings) { Add-Check 'Preferences' OK 'All preferences are valid.' }
    if (-not $developmentOnly -and [string]::IsNullOrWhiteSpace([string]$prefs.defaultOwner)) {
        Add-Check 'Owner' Warn "defaultOwner is not set, so apps are uploaded without an owner. Run .\Install-Yardstick.ps1 -Step Preferences."
    }
}

Start-Area 'Folders'
foreach ($key in 'Temp', 'Buildspace', 'Published', 'Scripts', 'Icons', 'Tools') {
    $folder = [string]$prefs[$key]
    if ([string]::IsNullOrWhiteSpace($folder)) {
        Add-Check $key Fail "The $key folder is not set."
    } elseif (-not (Test-Path -LiteralPath $folder -PathType Container)) {
        # Yardstick creates these on its next run, so a missing one is not a failure.
        Add-Check $key Warn "$key folder '$folder' does not exist yet. Yardstick creates it on the next run."
    } elseif (-not (Test-FolderWritable $folder)) {
        Add-Check $key Fail "$key folder '$folder' is not writable by $env:USERNAME."
    } else {
        Add-Check $key OK "$key`: $folder"
    }
}

# Files left by running setup or Yardstick as administrator, which this account can read but not change.
$unwritable = @(Get-YardstickUnwritablePath -ProjectRoot $ProjectRoot)
if ($unwritable.Count -gt 0) {
    Add-Check 'Permissions' Warn "$env:USERNAME cannot change $($unwritable.Count) item(s) in $ProjectRoot (for example $($unwritable[0])). Run .\Install-Yardstick.ps1 -Step Prerequisites to fix them."
} else {
    Add-Check 'Permissions' OK "$env:USERNAME can change every file in $ProjectRoot."
}

$recipeFolder = [string]$prefs.Recipes
# With recipe sync on, the folders of linked recipe repositories are searched
# after Recipes, as a run does.
$recipeSearchPaths = @(Get-YardstickRecipeSearchPath -Preferences $prefs -ProjectRoot $ProjectRoot)
if ($recipeFolder -and (Test-Path -LiteralPath $recipeFolder -PathType Container)) {
    $recipeCount = @(Get-YardstickRecipeFile -RecipesPath $recipeFolder).Count
    $level = if ($recipeCount) { 'OK' } else { 'Warn' }
    Add-Check 'Recipes' $level "$recipeCount recipe(s) in $recipeFolder"
}

# The health check never syncs; it reports what the last run synced.
if ($prefs.syncRecipes -eq $true) {
    $repositories = @(Get-YardstickRecipeRepository -Preferences $prefs -ProjectRoot $ProjectRoot)
    $problems = [System.Collections.Generic.List[string]]::new()
    $synced = foreach ($repository in $repositories) {
        if ($repository.Error) { $problems.Add($repository.Error); continue }
        $stateFile = Get-Item -LiteralPath $repository.StatePath -ErrorAction SilentlyContinue
        if ($stateFile) {
            "$($repository.Spec) (synced $($stateFile.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))"
        } else {
            $problems.Add("$($repository.Spec) has not been synced yet; the next run syncs it")
        }
    }
    if ($repositories.Count -eq 0) {
        Add-Check 'Recipe sync' Warn "syncRecipes is on, but no recipe repository is set."
    } elseif ($problems.Count) {
        Add-Check 'Recipe sync' Warn "Recipe sync is on. $(@($problems) -join '; ')."
    } else {
        Add-Check 'Recipe sync' OK "Recipe sync is on: $(@($synced) -join ', ')."
    }
    # A first sync of a linked repository can need more than the 60 anonymous
    # calls an hour, and a private one needs the token.
    $syncToken = $null
    try { $syncToken = Get-YardstickGitHubToken } catch { Write-Verbose "No GitHub token: $($_.Exception.Message)" }
    if (-not $syncToken -and ($repositories | Where-Object { $_.Role -eq 'Linked' -and -not $_.Error })) {
        Add-Check 'Recipe sync token' Warn 'Linked recipe repositories are synced without a GitHub token, which allows 60 API calls an hour and no private repositories. Store one with .\Set-YardstickCredential.ps1 -GitHub.'
    }
} else {
    Add-Check 'Recipe sync' OK 'Recipe sync is off (optional: syncRecipes).'
}

# An override whose id matches no recipe is never applied, so a typo there would
# quietly upload the recipe with its own (or the default) scope tags.
$overridesPath = Get-YardstickRecipeOverridesPath -ProjectRoot $ProjectRoot
# With shared sync on, a run layers the local file over the last synced copy of the
# shared file, so these checks read both. The health check never syncs.
$sharedCachePath = $null
if ($prefs.syncSharedContent -eq $true) {
    $sharedCachePath = Get-YardstickSharedRecipeOverridesCachePath -ProjectRoot $ProjectRoot
    $sharedCache = Get-Item -LiteralPath $sharedCachePath -ErrorAction SilentlyContinue
    if ([string]::IsNullOrWhiteSpace([string]$prefs.SharedRecipeOverrides)) {
        Add-Check 'Shared sync' OK 'Shared sync is on for icons only (SharedRecipeOverrides is not set).'
    } elseif ($sharedCache) {
        $deletions = if ($prefs.syncOverrideDeletions -eq $true) { 'Overrides deleted here are deleted from the share too.' } else { 'Overrides deleted here stay on the share (optional: syncOverrideDeletions).' }
        Add-Check 'Shared sync' OK "Shared sync is on. Overrides from $($prefs.SharedRecipeOverrides) were last synced $($sharedCache.LastWriteTime.ToString('yyyy-MM-dd HH:mm')). $deletions"
    } else {
        Add-Check 'Shared sync' Warn "Shared sync is on, but overrides from $($prefs.SharedRecipeOverrides) have not been synced yet. The next run, or recipe harness script, syncs them."
    }
} else {
    Add-Check 'Shared sync' OK 'Shared sync is off (optional: syncSharedContent).'
}
try {
    $overrideSet = Import-YardstickEffectiveRecipeOverrides -Path $overridesPath -SharedPath $sharedCachePath
    $overrides = $overrideSet.Overrides
    $overrideSources = if ($overrideSet.Sources.Count) { $overrideSet.Sources -join ' and ' } else { $overridesPath }
    if ($overrides.Count -eq 0) {
        Add-Check 'Recipe overrides' OK "No recipe overrides (optional: $overridesPath)."
    } else {
        $recipeIds = @()
        if ($recipeFolder -and (Test-Path -LiteralPath $recipeFolder -PathType Container)) {
            $recipeIds = @(Get-YardstickRecipeFile -RecipesPath $recipeSearchPaths -IncludeDisabled | ForEach-Object BaseName)
        }
        $variants = @(Get-RecipeVariant -Overrides $overrides)
        $unmatched = @()
        if ($recipeFolder -and (Test-Path -LiteralPath $recipeFolder -PathType Container)) {
            $unmatched = @(Get-UnmatchedRecipeOverride -Overrides $overrides -RecipesPath $recipeSearchPaths)
        }
        if ($unmatched.Count -gt 0) {
            Add-Check 'Recipe overrides' Warn "$($unmatched.Count) override(s) in $overrideSources name no recipe, so they are never applied: $($unmatched -join ', ')"
        } else {
            $variantNote = if ($variants) { ", including $($variants.Count) variant(s)" } else { '' }
            Add-Check 'Recipe overrides' OK "$($overrides.Count) recipe override(s) in $overrideSources$variantNote"
        }

        # A variant is another app built from a recipe. Check each one can be
        # built, since a broken one fails every run until it is fixed.
        if ($variants -and $recipeFolder -and (Test-Path -LiteralPath $recipeFolder -PathType Container)) {
            $variantNames = @{}
            $variantProblems = foreach ($variant in $variants) {
                if ($variant.Id -in $recipeIds) {
                    "$($variant.Id) is also a recipe, so the variant needs another id"
                    continue
                }
                $parentFile = @(Get-YardstickRecipeFile -RecipesPath $recipeSearchPaths -Id $variant.VariantOf -IncludeDisabled)[0]
                if (-not $parentFile) {
                    "$($variant.Id) is built from $($variant.VariantOf), which is not a recipe"
                    continue
                }
                try {
                    $recipe = Get-Content -LiteralPath $parentFile.FullName -Raw | ConvertFrom-Yaml
                    $recipe = Merge-RecipeWithBase -Recipe $recipe -RecipesPath $recipeSearchPaths
                    $resolved = Resolve-RecipeOverride -Recipe $recipe -Id $variant.Id -Overrides $overrides
                } catch {
                    "$($variant.Id): $($_.Exception.Message)"
                    continue
                }
                $name = [string]$resolved.displayName
                if ($variantNames.ContainsKey($name)) {
                    "$($variant.Id) has the same displayName as $($variantNames[$name]), '$name'"
                } else {
                    $variantNames[$name] = $variant.Id
                }
            }
            if ($variantProblems) {
                Add-Check 'Recipe variants' Warn "$(@($variantProblems).Count) variant(s) in $overrideSources cannot be built: $(@($variantProblems) -join '; ')."
            } else {
                Add-Check 'Recipe variants' OK "$($variants.Count) variant(s): $(@($variants | ForEach-Object { "$($_.Id) (from $($_.VariantOf))" }) -join ', ')"
            }
        }
    }

    # Recipes that ship with a <YOUR_...> placeholder fail until this site's
    # overrides fill it in. Only those files are parsed, so this stays quick. A
    # variant is checked along with the recipe it is built from.
    if ($recipeFolder -and (Test-Path -LiteralPath $recipeFolder -PathType Container)) {
        $variants = @(Get-RecipeVariant -Overrides $overrides)
        $unfilled = foreach ($file in Get-YardstickRecipeFile -RecipesPath $recipeSearchPaths) {
            if ((Get-Content -LiteralPath $file.FullName -Raw) -cnotmatch '<YOUR_[A-Z0-9_]+>') { continue }
            $recipe = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Yaml
            foreach ($id in @($file.BaseName) + @($variants | Where-Object VariantOf -eq $file.BaseName | ForEach-Object Id)) {
                try {
                    $resolved = Resolve-RecipeOverride -Recipe $recipe -Id $id -Overrides $overrides
                } catch {
                    # A variant that cannot be built is already reported under Recipe variants.
                    continue
                }
                if (Get-RecipePlaceholder -Recipe $resolved) { $id }
            }
        }
        if ($unfilled) {
            Add-Check 'Recipe overrides' Warn "$(@($unfilled).Count) recipe(s) need values only your site knows and will fail until you set them in ${overridesPath}: $(@($unfilled) -join ', '). See Site-Specific Overrides in Docs\WritingRecipes.md."
        }
    }
} catch {
    Add-Check 'Recipe overrides' Fail "Could not read the recipe overrides: $($_.Exception.Message). Yardstick will not run until it is fixed."
}

#endregion


#region Intune credential and Graph permissions

Start-Area 'Intune connection'
if ($developmentOnly) {
    Add-Check 'Intune' Skip 'Development-only instance: Yardstick does not connect to Intune on this computer.'
} else {
    $federatedIdentity = $null
    $credential = $null
    try {
        $federatedIdentity = Get-YardstickFederatedIdentity
    } catch {
        Add-Check 'Credential' Fail $_.Exception.Message
    }

    if ($federatedIdentity) {
        $credential = [pscustomobject]@{ TenantID = $federatedIdentity.TenantID; ClientID = $federatedIdentity.ClientID; ClientSecret = $null }
        Add-Check 'Credential' OK "Workload identity federation through $(Get-YardstickFederatedSourceDescription -Identity $federatedIdentity) (app $($credential.ClientID), tenant $($credential.TenantID))"
        Add-Check 'Secret expiry' Skip 'Workload identity federation uses no client secret.'
    } elseif (-not ($results | Where-Object Check -eq 'Credential')) {
        $target = Get-YardstickCredentialTarget -Preferences $prefs
        try {
            $credential = Get-YardstickIntuneCredential -Target $target
        } catch {
            Add-Check 'Credential' Fail "Could not read the Intune credential '$target': $($_.Exception.Message)"
        }

        if (-not $credential) {
            if (-not ($results | Where-Object Check -eq 'Credential')) {
                Add-Check 'Credential' Fail "No Intune credential '$target' is stored for $env:USERNAME. Run .\Install-Yardstick.ps1 -Step AppRegistration as this user."
            }
        } else {
            $isCertificate = Test-YardstickCertificateCredential $credential
            $authText = if ($isCertificate) { "certificate $($credential.CertificateThumbprint)" } else { 'client secret' }
            Add-Check 'Credential' OK "Credential '$target' (app $($credential.ClientID), tenant $($credential.TenantID), $authText)"

            if ($isCertificate) {
                try {
                    $certificate = Find-YardstickCertificate -Thumbprint $credential.CertificateThumbprint -AllowExpired
                    # Signing proves this account can use the private key, without calling Entra.
                    New-YardstickCertificateAssertion -Certificate $certificate -ClientID $credential.ClientID -Audience 'urn:yardstick:setup-check' | Out-Null
                    Add-Check 'Certificate' OK "$(Get-YardstickCertificateLocation -Certificate $certificate); $env:USERNAME can sign with its private key."
                    $credential = Update-YardstickSecretExpiration -Credential $credential
                } catch {
                    Add-Check 'Certificate' Fail $_.Exception.Message
                }
            }

            $expiryCheck = if ($isCertificate) { 'Certificate expiry' } else { 'Secret expiry' }
            $expiryName = if ($isCertificate) { 'certificate' } else { 'client secret' }
            $renew = if ($isCertificate) { 'Create a new certificate, upload it to the app registration and run .\Set-YardstickCredential.ps1 -CertificateThumbprint <new thumbprint>.' } else { 'Run .\Install-Yardstick.ps1 -Step AppRegistration to create a new one.' }
            $expiry = Test-YardstickSecretExpiration -Credential $credential -Preferences $prefs -NoEmail
            if (-not $expiry.ExpiresOn) {
                Add-Check $expiryCheck Warn "The $expiryName's expiry date is not known, so Yardstick cannot warn before it expires. Run .\Set-YardstickCredential.ps1 to record it."
            } elseif ($expiry.IsExpired) {
                Add-Check $expiryCheck Fail "The $expiryName expired on $($expiry.ExpiresOn.ToString('yyyy-MM-dd')). $renew"
            } elseif ($expiry.IsExpiring) {
                Add-Check $expiryCheck Warn "The $expiryName expires in $($expiry.DaysRemaining) day(s), on $($expiry.ExpiresOn.ToString('yyyy-MM-dd'))."
            } else {
                Add-Check $expiryCheck OK "The $expiryName expires on $($expiry.ExpiresOn.ToString('yyyy-MM-dd')) ($($expiry.DaysRemaining) days)."
            }
        }
    }

    if ($credential) {

        if ($Offline) {
            Add-Check 'Graph' Skip 'Graph sign-in skipped (-Offline).'
        } else {
            $roles = $null
            try {
                $roles = @(Get-YardstickAppTokenRoles -TenantId $credential.TenantID -ClientId $credential.ClientID -ClientSecret $credential.ClientSecret -CertificateThumbprint $credential.CertificateThumbprint)
                Add-Check 'Graph sign-in' OK $(if ($federatedIdentity) { 'Signed in to Microsoft Graph with workload identity federation.' } else { "Signed in to Microsoft Graph with the stored $authText." })
            } catch {
                Add-Check 'Graph sign-in' Fail "Could not sign in to Microsoft Graph: $($_.Exception.Message)"
            }

            if ($null -ne $roles) {
                # The token's roles claim lists the permissions that have admin consent,
                # so this needs no extra Graph permission to check.
                foreach ($permission in Get-YardstickRequiredGraphPermissions) {
                    if (Test-YardstickGraphRoleGranted -Roles $roles -Name $permission.Name) {
                        Add-Check $permission.Name OK "$($permission.Name) is granted."
                    } elseif ($permission.Required) {
                        Add-Check $permission.Name Fail "$($permission.Name) is not granted ($($permission.Reason)). Grant it with admin consent on the app registration."
                    } else {
                        Add-Check $permission.Name Info "$($permission.Name) is not granted (optional: $($permission.Reason))."
                    }
                }

                if ($roles -contains 'DeviceManagementApps.ReadWrite.All') {
                    try {
                        Invoke-RestMethod -Method Get -Uri 'https://graph.microsoft.com/beta/deviceAppManagement/mobileApps?$top=1&$select=id' `
                            -Headers @{ Authorization = $Global:AuthenticationHeader.Authorization } -TimeoutSec 60 | Out-Null
                        Add-Check 'Intune' OK 'Intune apps can be read.'
                    } catch {
                        Add-Check 'Intune' Fail "Reading Intune apps failed: $((Get-YardstickSetupGraphError $_).Message)"
                    }
                }
            }
        }
    }
}

#endregion


#region GitHub API

# Recipes call the GitHub API on development-only instances too, so this is
# checked everywhere. A token is optional: without one, GitHub allows 60 calls an
# hour, about one full run.
Start-Area 'GitHub API'
$gitHubToken = $null
try {
    $gitHubToken = Get-YardstickGitHubToken
} catch {
    Add-Check 'GitHub token' Warn "Could not read the GitHub API token: $($_.Exception.Message)"
}
if (-not $gitHubToken) {
    if (-not ($results | Where-Object Check -eq 'GitHub token')) {
        Add-Check 'GitHub token' Info 'No GitHub API token is stored, so GitHub calls are anonymous and limited to 60 an hour. Run .\Set-YardstickCredential.ps1 -GitHub to store one.'
    }
} elseif ($Offline) {
    Add-Check 'GitHub token' OK 'A GitHub API token is stored. Checking it was skipped (-Offline).'
} else {
    try {
        Reset-YardstickGitHubSession
        $rateLimit = Get-YardstickGitHubRateLimit
        if ($rateLimit.Authenticated) {
            Add-Check 'GitHub token' OK "GitHub accepted the stored token: $($rateLimit.Remaining) of $($rateLimit.Limit) calls left this hour."
        } else {
            Add-Check 'GitHub token' Warn 'GitHub rejected the stored token, so runs fall back to anonymous calls. Store a new one with .\Set-YardstickCredential.ps1 -GitHub.'
        }
    } catch {
        Add-Check 'GitHub token' Warn "Could not check the GitHub API token: $($_.Exception.Message)"
    }
}

#endregion


#region Packaging tool

Start-Area 'Packaging'
$toolPath = Join-Path $prefs.Tools 'IntuneWinAppUtil.exe'
if (Test-Path -LiteralPath $toolPath -PathType Leaf) {
    try {
        Resolve-YardstickIntuneWinAppUtil -ToolsPath $prefs.Tools | Out-Null
        Add-Check 'IntuneWinAppUtil' OK "IntuneWinAppUtil.exe matches the pinned Microsoft release."
    } catch {
        Add-Check 'IntuneWinAppUtil' Fail "$($_.Exception.Message) Delete it and Yardstick will download a fresh copy."
    }
} else {
    Add-Check 'IntuneWinAppUtil' Info 'IntuneWinAppUtil.exe will be downloaded on the first run.'
}

# Build tools the recipes declare (buildTools). Only looked for: a missing one is
# downloaded the first time a recipe that needs it runs.
try {
    # The overrides read above, when they could be read: one can add buildTools or
    # define a variant.
    $buildToolOverrides = if ($overrides -is [System.Collections.IDictionary]) { $overrides } else { @{} }
    $declaredTools = @(Get-YardstickRecipeBuildTool -RecipesPath $recipeSearchPaths -Overrides $buildToolOverrides)
} catch {
    $declaredTools = @()
    Add-Check 'Build tools' Warn "Could not read which build tools the recipes need: $($_.Exception.Message)"
}
$knownTools = @(Get-YardstickBuildToolName)
foreach ($declared in $declaredTools) {
    $check = "Build tool $($declared.Name)"
    $users = $declared.Recipes -join ', '
    if ($declared.Name -notin $knownTools) {
        Add-Check $check Fail "Unknown build tool, used by $users. Known build tools: $($knownTools -join ', ')."
        continue
    }
    try {
        $toolPath = Get-YardstickBuildTool -Name $declared.Name -ToolsPath $prefs.Tools -NoDownload
        Add-Check $check OK "$toolPath (used by $users)"
    } catch {
        if ($_.Exception.Message -match 'was not found') {
            Add-Check $check Info "Not on this machine. Yardstick downloads its pinned copy into Tools the first time one of these recipes runs: $users."
        } else {
            Add-Check $check Fail $_.Exception.Message
        }
    }
}

#endregion


#region Email

Start-Area 'Email'
if ($developmentOnly) {
    Add-Check 'Email' Skip 'Development-only instance: no email reports are sent from this computer.'
} else {
    if ($prefs.emailNotificationEnabled -ne $true) {
        Add-Check 'Email' Info 'Email reports are turned off. Run .\Install-Yardstick.ps1 -Step Email to set them up.'
    } else {
        $method = Get-YardstickEmailDeliveryMethod -Preferences $prefs
        $recipients = @(@($prefs.emailRecipient) + @($prefs.adminEmailRecipient) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique)
        $to = if ($recipients.Count -gt 3) { "$(($recipients | Select-Object -First 3) -join '; ') and $($recipients.Count - 3) more" } else { $recipients -join '; ' }
        Add-Check 'Email' OK "Email reports are sent by $method to $to."
        if ($method -eq 'smtp') {
            $smtpTarget = Get-YardstickSmtpCredentialTarget -Preferences $prefs
            if (Get-YardstickSmtpCredential -Target $smtpTarget) {
                Add-Check 'SMTP credential' OK "SMTP sign-in '$smtpTarget' is stored."
            } else {
                Add-Check 'SMTP credential' Info "No SMTP sign-in is stored, so mail is relayed anonymously through $($prefs.smtpServer)."
            }
        } else {
            if (Test-OutlookAvailability) {
                Add-Check 'Outlook' OK 'Outlook is available.'
                if (Test-YardstickOutlookPromptExpected) {
                    Add-Check 'Outlook prompts' Warn 'Outlook will ask you to approve every email Yardstick sends. Run .\Install-Yardstick.ps1 -Step Email to turn the prompts off.'
                } else {
                    Add-Check 'Outlook prompts' OK 'Outlook sends without asking for approval.'
                }
            } else {
                Add-Check 'Outlook' Fail 'Email is set to use Outlook, but Outlook is not available. Install Outlook or switch to SMTP with .\Install-Yardstick.ps1 -Step Email.'
            }
        }
    }
}

#endregion


#region Scheduled task

Start-Area 'Scheduled task'
if ($developmentOnly) {
    Add-Check 'Scheduled task' Skip 'Development-only instance: Yardstick does not run on a schedule here.'
} else {
    $task = Get-ScheduledTask -TaskPath '\Yardstick\' -TaskName 'Yardstick' -ErrorAction SilentlyContinue
    if (-not $task) {
        Add-Check 'Scheduled task' Info 'No scheduled task. Run .\Install-Yardstick.ps1 -Step ScheduledTask to run Yardstick daily.'
    } else {
        $action = @($task.Actions)[0]
        $runAs = [string]$task.Principal.UserId
        $whenSignedIn = $task.Principal.LogonType -eq 'Interactive'
        $when = if ($whenSignedIn) { 'only while signed in' } else { 'whether or not signed in' }
        Add-Check 'Scheduled task' OK "Task \Yardstick\Yardstick runs as $runAs, $when ($($task.State))."
        $execute = if ($action) { ([string]$action.Execute).Trim('"') } else { '' }
        if ($execute -and -not (Test-Path -LiteralPath $execute)) {
            Add-Check 'Task program' Fail "The task starts $execute, which no longer exists (PowerShell was probably updated). Run .\Install-Yardstick.ps1 -Step ScheduledTask to replace the task."
        }
        if ($action -and "$($action.Arguments)" -notlike "*$(Join-Path $ProjectRoot 'Yardstick.ps1')*") {
            Add-Check 'Task target' Warn "The task runs '$($action.Arguments)', which is not this folder's Yardstick.ps1."
        }
        $shortRunAs = ($runAs -split '\\')[-1]
        if ($shortRunAs -and $shortRunAs -ne $env:USERNAME) {
            Add-Check 'Task account' Warn "The task runs as $runAs, not $env:USERNAME. Credentials are stored per user, so run this check (and the AppRegistration step) as $runAs."
        }
        if (-not $whenSignedIn) {
            if ($prefs.emailNotificationEnabled -eq $true -and (Get-YardstickEmailDeliveryMethod -Preferences $prefs) -eq 'outlook') {
                Add-Check 'Task email' Warn 'Outlook cannot send mail from a task that runs whether or not you are signed in. Use SMTP, or run .\Install-Yardstick.ps1 -Step ScheduledTask and choose to run only while signed in.'
            }
            if (Test-YardstickCredentialGuard) {
                Add-Check 'Task network' Warn 'Credential Guard is on, which can stop a task with a stored password from opening network shares ("The user name or password is incorrect"). If backups or the software dropbox fail in scheduled runs, run .\Install-Yardstick.ps1 -Step ScheduledTask and choose to run only while signed in.'
            }
        }

        $info = Get-ScheduledTaskInfo -TaskPath '\Yardstick\' -TaskName 'Yardstick'
        $next = if ($info.NextRunTime) { " Next run: $($info.NextRunTime.ToString('yyyy-MM-dd HH:mm'))." } else { '' }
        switch ($info.LastTaskResult) {
            0 { Add-Check 'Last run' OK "Last run on $($info.LastRunTime.ToString('yyyy-MM-dd HH:mm')) succeeded.$next" }
            267011 { Add-Check 'Last run' Info "The task has not run yet.$next" }
            267009 { Add-Check 'Last run' Info "The task is running now.$next" }
            default { Add-Check 'Last run' Warn ("Last run on $($info.LastRunTime.ToString('yyyy-MM-dd HH:mm')) returned 0x{0:X}. See the log in $($prefs.Temp).$next" -f $info.LastTaskResult) }
        }
    }
}

#endregion


#region Icons

Start-Area 'Icons'
try {
    $icons = Get-MissingIconCount -RecipeFolder @($prefs.Recipes) -IconsFolder $prefs.Icons
    if ($icons.Missing.Count -eq 0) {
        Add-Check 'Missing icons' OK "All $($icons.Recipes) recipe(s) have an icon."
    } else {
        $sample = ($icons.Missing | Select-Object -First 5 | ForEach-Object DisplayName) -join ', '
        $more = if ($icons.Missing.Count -gt 5) { ', ...' } else { '' }
        Add-Check 'Missing icons' Warn "$($icons.Missing.Count) recipe icon(s) missing ($sample$more). Apps upload without an icon; add them to $($prefs.Icons)."
    }
} catch {
    Add-Check 'Missing icons' Skip "Could not check icons: $($_.Exception.Message)"
}

#endregion


$failed = @($results | Where-Object Level -eq 'Fail').Count
$warned = @($results | Where-Object Level -eq 'Warn').Count
Write-Host ''
if ($failed) {
    Write-Host "$failed check(s) failed, $warned warning(s). Fix the failures before running Yardstick." -ForegroundColor Red
} elseif ($warned) {
    Write-Host "No failures, $warned warning(s)." -ForegroundColor Yellow
} else {
    Write-Host 'All checks passed.' -ForegroundColor Green
}

if ($PassThru) { $results }
exit ([int][bool]$failed)
