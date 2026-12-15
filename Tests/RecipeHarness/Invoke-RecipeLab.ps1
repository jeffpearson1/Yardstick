[CmdletBinding(DefaultParameterSetName = 'ById')]
param(
    [Parameter(Mandatory, ParameterSetName = 'ById')]
    [ValidatePattern('^[A-Za-z0-9._-]+$')]
    [string] $Id,

    [Parameter(Mandatory, ParameterSetName = 'ByPath')]
    [string] $RecipePath,

    [ValidateSet('Schema', 'Download', 'Package')]
    [string] $Stage = 'Schema',

    [string] $YardstickDevPath,

    [string] $RecipesPath,

    [string] $IconsPath,

    [string] $ArtifactsPath
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$projectRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..') -ErrorAction Stop).ProviderPath
. (Join-Path $projectRoot 'ProjectLayout.ps1')
$projectLayout = Get-YardstickProjectLayout -ProjectRoot $projectRoot
if (-not $YardstickDevPath) { $YardstickDevPath = $projectLayout.RuntimeRoot }
if (-not $RecipesPath) { $RecipesPath = $projectLayout.DevelopmentRecipes }
if (-not $IconsPath) { $IconsPath = $projectLayout.IconsPath }
if (-not $ArtifactsPath) { $ArtifactsPath = $projectLayout.HarnessArtifacts }

$schemaScript = Join-Path $PSScriptRoot 'Test-RecipeSchema.ps1'
$workspaceRecipes = (Resolve-Path -LiteralPath $RecipesPath -ErrorAction Stop).ProviderPath
$workspaceIcons = (Resolve-Path -LiteralPath $IconsPath -ErrorAction Stop).ProviderPath
$artifactsRoot = $ArtifactsPath
$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'

if ($PSCmdlet.ParameterSetName -eq 'ById') {
    $RecipePath = Join-Path $workspaceRecipes "$Id.yaml"
}
$RecipePath = (Resolve-Path -LiteralPath $RecipePath -ErrorAction Stop).ProviderPath
$recipeId = [IO.Path]::GetFileNameWithoutExtension($RecipePath)

& $schemaScript -RecipePath $RecipePath -YardstickDevPath $YardstickDevPath -RecipesPath $workspaceRecipes -IconsPath $workspaceIcons | Out-Host
if ($Stage -eq 'Schema') {
    return
}

Import-Module (Join-Path $PSScriptRoot 'RecipeTestSupport.psm1') -Force -ErrorAction Stop
Import-Module powershell-yaml -MinimumVersion 0.4.12 -ErrorAction Stop
Import-Module (Join-Path $YardstickDevPath 'Yardstick.psd1') -Force -ErrorAction Stop
# Yardstick imports Modules\Custom on each run; recipe scripts rely on it.
Import-RecipeHarnessCustomModule -YardstickDevPath $YardstickDevPath
Import-Module BitsTransfer -ErrorAction Stop

$recipe = Get-Content -LiteralPath $RecipePath -Raw | ConvertFrom-Yaml
if ($recipe.ContainsKey('base')) {
    $baseId = [string]$recipe.base
    $baseWorkspacePath = Join-Path $workspaceRecipes "$baseId.yaml"
    $baseLookupPath = if (Test-Path -LiteralPath $baseWorkspacePath) {
        $workspaceRecipes
    } else {
        Join-Path $YardstickDevPath 'Recipes'
    }
    $recipe = Merge-RecipeWithBase -Recipe $recipe -RecipesPath $baseLookupPath
}

$runRoot = Join-Path (Join-Path $artifactsRoot $recipeId) $runStamp
$BuildSpace = Join-Path $runRoot 'build'
$Temp = Join-Path $runRoot 'temp'
$Scripts = Join-Path $YardstickDevPath 'Scripts'
$Published = Join-Path $runRoot 'packages'
$Backup = $null
$Recipes = $workspaceRecipes
$Icons = $workspaceIcons
$Tools = Join-Path $YardstickDevPath 'Tools'
$Secrets = Join-Path $PSScriptRoot 'empty-secrets'

foreach ($path in @($BuildSpace, $Temp, $Published)) {
    New-Item -ItemType Directory -Path $path -Force | Out-Null
}

# Initialize the functionally required recipe variables so StrictMode reports a
# useful validation error instead of an undefined-variable error.
$url = $null
$version = $null
$fileName = $null
foreach ($key in $recipe.Keys) {
    Set-Variable -Name $key -Value $recipe[$key] -Scope Script
}
$id = $recipeId

# Manual-download recipes package media an operator staged in SoftwareDropbox,
# exactly as Invoke-RecipeInstallTest.ps1 does. Resolve it before
# preDownloadScript, matching production ordering, so the recipe can inspect
# $dropboxPath/$dropboxFiles. The lab only reads and copies staged media.
$dropboxPath = $null
$dropboxFiles = @()
$stagedMedia = $null
$isManualDownload = $recipe.ContainsKey('manualDownload') -and [bool]$recipe['manualDownload']
if ($isManualDownload) {
    $softwareDropbox = Get-RecipeHarnessSoftwareDropbox -YardstickDevPath $YardstickDevPath
    $manualFolder = if ($recipe.ContainsKey('manualDownloadFolder') -and $recipe['manualDownloadFolder']) {
        [string]$recipe['manualDownloadFolder']
    } else {
        $recipeId
    }
    $dropboxPayload = Get-YardstickDropboxPayload -DropboxRoot $softwareDropbox -Folder $manualFolder
    if (-not $dropboxPayload) {
        throw "Nothing is staged in the software dropbox for '$recipeId' (folder '$manualFolder')."
    }
    $dropboxPath = $dropboxPayload.Path
    $dropboxFiles = $dropboxPayload.Files
}

# Build tools the recipe declares, fetched before the vendor is contacted, as a
# Yardstick run does. A missing tool throws "Build machine: ...".
foreach ($buildTool in @($recipe['buildTools'] | Where-Object { $_ })) {
    $null = Get-YardstickBuildTool -Name $buildTool -ToolsPath $Tools
}

if ($recipe.ContainsKey('urlRedirects') -and $recipe['urlRedirects'] -eq $true -and $url) {
    $response = Invoke-WebRequest -Uri $url -Method Head -MaximumRedirection 10
    $url = $response.BaseResponse.RequestMessage.RequestUri.AbsoluteUri
}

if ($recipe.ContainsKey('preDownloadScript') -and $recipe['preDownloadScript']) {
    Push-Location $YardstickDevPath
    try {
        . ([ScriptBlock]::Create([string]$recipe['preDownloadScript']))
    } finally {
        Pop-Location
    }
}
if ([string]::IsNullOrWhiteSpace([string]$version)) {
    throw 'Recipe did not set $version in YAML or preDownloadScript.'
}

$harnessBuildDirectory = Join-Path (Join-Path $BuildSpace $id) ([string]$version)
New-Item -ItemType Directory -Path $harnessBuildDirectory -Force | Out-Null
Push-Location $harnessBuildDirectory
try {
    if ($isManualDownload) {
        # Staged media can be gigabytes on a network share. Print progress, and
        # link an earlier run's identical copy (a Download before this Package)
        # instead of copying it again.
        $earlierCopies = @(Get-ChildItem -LiteralPath (Join-Path $artifactsRoot $recipeId) -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -ne $runStamp } |
            Sort-Object Name -Descending |
            Select-Object -First 5 |
            ForEach-Object { Join-Path (Join-Path (Join-Path $_.FullName 'build') $id) ([string]$version) })
        $stagedMedia = Copy-RecipeHarnessStagedMedia -Source $dropboxPath -Destination $harnessBuildDirectory -ReuseFrom $earlierCopies
    } elseif ($recipe.ContainsKey('downloadScript') -and $recipe['downloadScript']) {
        . ([ScriptBlock]::Create([string]$recipe['downloadScript']))
    } else {
        if ([string]::IsNullOrWhiteSpace([string]$url)) {
            throw 'Recipe did not set $url and has no downloadScript.'
        }
        if ([string]::IsNullOrWhiteSpace([string]$fileName)) {
            $fileName = [IO.Path]::GetFileName(([Uri]$url).AbsolutePath)
        }
        if ([string]::IsNullOrWhiteSpace([string]$fileName)) {
            throw 'Recipe did not set $fileName and it could not be derived from the URL.'
        }
        Start-BitsTransfer -Source $url -Destination (Join-Path $harnessBuildDirectory $fileName)
    }

    if ($recipe.ContainsKey('postDownloadScript') -and $recipe['postDownloadScript']) {
        . ([ScriptBlock]::Create([string]$recipe['postDownloadScript']))
    }
} finally {
    Pop-Location
}

$installerPath = Join-Path $harnessBuildDirectory $fileName
if (-not (Test-Path -LiteralPath $installerPath -PathType Leaf)) {
    throw "Expected installer was not created at '$installerPath'."
}

$installer = Get-Item -LiteralPath $installerPath
$signature = Get-AuthenticodeSignature -LiteralPath $installerPath
$summary = [ordered]@{
    Id = $id
    Version = [string]$version
    Installer = $installer.FullName
    SizeBytes = $installer.Length
    SHA256 = (Get-FileHash -LiteralPath $installerPath -Algorithm SHA256).Hash
    SignatureStatus = $signature.Status.ToString()
    Signer = if ($signature.SignerCertificate) { $signature.SignerCertificate.Subject } else { $null }
    FileVersion = $installer.VersionInfo.FileVersion
    ProductVersion = $installer.VersionInfo.ProductVersion
}
if ($stagedMedia) {
    $summary['StagedMedia'] = if ($stagedMedia.ReusedFrom) { "Linked from $($stagedMedia.ReusedFrom)" } else { 'Copied from the software dropbox' }
}

if ($installer.Extension -ieq '.msi') {
    $productCode = @(Get-MsiProductCode -FilePath $installerPath) |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
        Select-Object -Last 1
    $msiProductVersion = @(Get-MsiProperty -Path $installerPath -PropertyName ProductVersion) |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
        Select-Object -Last 1
    $summary['ProductCode'] = [string]$productCode
    $summary['MsiProductVersion'] = [string]$msiProductVersion
}

if ($Stage -eq 'Package') {
    if ($recipe.ContainsKey('powerShellInstallScript') -and $recipe['powerShellInstallScript']) {
        Set-Content -LiteralPath (Join-Path $harnessBuildDirectory 'install.ps1') -Value $recipe['powerShellInstallScript']
    }
    if ($recipe.ContainsKey('powerShellUninstallScript') -and $recipe['powerShellUninstallScript']) {
        Set-Content -LiteralPath (Join-Path $harnessBuildDirectory 'uninstall.ps1') -Value $recipe['powerShellUninstallScript']
    }
    # Yardstick's own packager, not IntuneWin32App's New-IntuneWin32AppPackage: that one
    # starts IntuneWinAppUtil.exe with UseShellExecute=$true, which fails with 0x80070005
    # (Access denied) in some sessions even though the tool itself is fine.
    Remove-YardstickIntuneWinTemp -OlderThanMinutes 60 | Out-Null   # stale orphans from earlier failures
    $packagerLog = Join-Path $runRoot 'packager.log'
    $summary['PackagerLog'] = $packagerLog
    try {
        $package = New-YardstickWin32AppPackage -SourceFolder $harnessBuildDirectory -SetupFile $fileName -OutputFolder $Published -Force -LogPath $packagerLog -IntuneWinAppUtilPath (Resolve-YardstickIntuneWinAppUtil -ToolsPath $Tools)
        $summary['Package'] = $package.Path
    } catch {
        # Leave evidence next to the run: the exact error, the packager's own output and
        # launch context (packager.log). Read these before calling a failure environmental.
        $summary['Package'] = $null
        $summary['PackageError'] = $_.Exception.Message
        $summary | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $runRoot 'summary.json') -Encoding UTF8
        throw "Package stage failed. $($_.Exception.Message)"
    }
}

$summary | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $runRoot 'summary.json') -Encoding UTF8
[PSCustomObject]$summary
