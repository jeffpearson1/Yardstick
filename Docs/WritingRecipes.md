# Writing Yardstick Recipes

This guide provides comprehensive documentation for creating new application recipes in Yardstick.

## Quick Start

1. Copy the appropriate template from the `Templates/` folder:
   - `MSITemplate.yaml` for MSI installers
   - `EXETemplate.yaml` for EXE installers or portable applications
2. Rename the file to match your application name (e.g., `googlechrome.yaml`)
3. Fill in the required fields based on the sections below
4. Test your recipe with `.\Yardstick.ps1 -ApplicationId YourAppName -NoEmail`

## Recipe File Naming

The recipe filename (without `.yaml`) becomes the application ID. The filename must:
- Match the `id` field in the YAML file
- Use all-lowercase convention (e.g., `googlechrome`, `7zip`)
- Be unique across all recipes

## Core Required Fields

The following fields are **always required** by the recipe schema validator (`Test-RecipeSchema`):

- `id` - Must match the YAML filename without extension
- `displayName` - Human-readable name shown in Intune. Yardstick finds the app's versions by this exact name, so it must match the Intune app name exactly, including capitalisation
- `detectionType` - One of: `msi`, `file`, `registry`, `script`
- `iconFile` - Icon filename in the `Icons/` folder (PNG or JPG, max 512x512)
- `description` - Brief description of the application
- `publisher` - Software vendor or publisher name
- One of `installScript` or `powerShellInstallScript`
- One of `uninstallScript` or `powerShellUninstallScript`

> **Note:** Required fields can be satisfied either in the YAML itself or by setting the corresponding variable (e.g., `$registryDetectionKey = ...`) in a script block. The schema validator checks both.

### Functionally Required (Not Schema-Validated)

These fields are not checked by the schema validator but are required at runtime:

- **`$version`** - Must be set in `preDownloadScript` or the YAML `version` field. Validated immediately after `preDownloadScript` runs, so it **cannot** be set in `downloadScript`.
- **`$fileName`** - Must be set in YAML, `preDownloadScript`, or `downloadScript`. Required for `.intunewin` packaging and placeholder replacement.
- **`$url`** - Must be set in YAML, `preDownloadScript`, or `downloadScript` unless a `downloadScript` handles the download entirely.

## Download Configuration

These fields describe where the installer comes from. They are read by `Set-ScriptVariables` before any script block runs.

**`url`** (string) - The download source.

- Leave it empty when `preDownloadScript` constructs the URL from a version scrape.
- Point it at a vendor landing page (rather than the artifact) when `preDownloadScript` scrapes that page - `$url` is just a starting value the script is free to overwrite.
- Point it at the repository root (`https://github.com/<owner>/<repo>`) for recipes driven by `GithubDownloader`.
- Omit it entirely for `manualDownload: true` recipes, which take their payload from the software dropbox.

**`urlRedirects`** (boolean, default `false`) - Whether to resolve HTTP redirects before the recipe runs.

Set it to `true` when the static `url` 302s to a versioned artifact, as Mozilla, Amazon Corretto, and Zoom do. `Get-RedirectedUrl` follows the redirect chain (retrying transient network faults) and assigns the **final** URL to `$url`. Because this happens in `Set-ScriptVariables`, `$url` already holds the resolved address by the time `preDownloadScript` executes, which is what lets these recipes parse the version straight out of the filename:

```yaml
url: https://download.mozilla.org/?product=firefox-msi-latest-ssl&os=win64&lang=en-US
urlRedirects: true
preDownloadScript: |
  $filename = $URL.split("/")[-1].replace("%20", " ")
  $version = ($filename.split(" ")[-1] -Split "\.msi")[0]
```

Leave it `false` when you intend to scrape a landing page - resolving redirects on an HTML page accomplishes nothing and costs a request.

`Get-RedirectedUrl` presents itself as the current stable Chrome (see [Browser user agent](#browser-user-agent)). The resolved address is still fetched by the normal BITS download, so a host whose download links work only for the client that requested them - Dropbox's are - needs the recipe to download for itself. See [Recipes/smokelessrange3.yaml](../Recipes/smokelessrange3.yaml) for one that does.

See [Recipes/firefox.yaml](../Recipes/firefox.yaml) and [Recipes/AmazonCorretto21.yaml](../Recipes/AmazonCorretto21.yaml).

**`fileName`** (string) - The name the downloaded file is saved as, and the value substituted for the `<filename>` placeholder. Set it statically only when the name never changes; otherwise set `$fileName` in `preDownloadScript` or `downloadScript`. If `postDownloadScript` replaces the payload (extracting an MSI out of a bootstrapper, for example), it must reassign `$fileName` to the new installer.

**`version`** (string) - A static version. Almost always left empty in favor of setting `$version` in `preDownloadScript`, since vendors ship new releases. Useful for pinned or archival packages.

### How the download actually happens

Exactly one of three paths runs:

1. **Default** - `Start-BitsTransfer` fetches `$url` to `$BuildSpace\$id\$version\$fileName`. Requires `$url` and `$fileName`.
2. **`downloadScript`** - replaces the BITS transfer entirely; your script is responsible for placing the file in the working directory.
3. **`manualDownload: true`** - the payload is copied from the software dropbox.

If none of `url`, `downloadScript`, or `manualDownload` is present, the recipe fails.

### Fields accepted but not used at runtime

`fileType` and `softwareName` appear in many existing recipes and pass schema validation, but nothing in `Yardstick.ps1` or the modules reads them. They are effectively author-facing annotations. Setting them is harmless and keeps existing recipes consistent; do not expect either to change packaging or detection behavior.

## Script Blocks

All script blocks execute with `-NoNewScope`, meaning they run directly in the caller's scope. This has two important implications:

1. **All scripts share the same scope.** Variables set in `preDownloadScript` are visible to `downloadScript`, `postDownloadScript`, and `postRunScript`.
2. **Any `$Script:` variable can be set or overridden.** Writing `$version = "1.2.3"` in a script block writes directly to `$Script:Version` (PowerShell is case-insensitive).

That scope is the top level of the runner script, `Private\Invoke-YardstickRun.ps1`, whether the run was started with `.\Yardstick.ps1` or `Invoke-Yardstick`. This is what lets plain assignments such as `$version`, `$url` and `$fileName` reach Yardstick, and it is why the runner is a script rather than a module function. The Yardstick functions (`Write-Log` and the rest) and the [Modules/Custom](../Modules/Custom) helpers are loaded globally, so recipes can call them directly. Scripts that are not given a working directory below start in the Yardstick folder, so `using module .\Modules\...` resolves there.

To log from a recipe, call `Write-Log "message"`. Lines are tagged with the recipe's id automatically. Add `-Level Warning` or `-Level Error` for problems (don't type the `WARNING:`/`ERROR:` prefix yourself), or `-Level Detail` for routine steps that should only reach the console when the run is started with `-Verbose`:

```powershell
Write-Log "The primary mirror did not answer. Falling back to the secondary mirror." -Level Warning
```

Logging an error does not stop the recipe; `throw` to fail it.

#### Browser user agent

When a vendor site only serves browsers, call `Get-YardstickChromeUserAgent` rather than pasting a browser string into the recipe. It returns the user agent of the current stable Chrome, read once per run from Google's release feed (and estimated from the last known release if the feed is unreachable), so it never ages into the kind of years-old browser that sites reject:

```powershell
$Products = Invoke-RestMethod -Uri https://api.articulate.com/product-artifacts -UserAgent (Get-YardstickChromeUserAgent)
```

APIs that just want to know who is calling are better served by a plain `'Yardstick'` agent.

#### Downloading files

To download a file in a script, use `Invoke-YardstickBitsDownload` rather than `Start-BitsTransfer`. It takes the same `-Source` and `-Destination`, and `-Dynamic` for servers that need it:

```powershell
Invoke-YardstickBitsDownload -Source $url -Destination (Join-Path $Temp $fileName)
```

A plain `Start-BitsTransfer` waits as long as the vendor's server takes. The helper gives up on a transfer that moves no data for `bitsStallTimeoutMinutes` and cleans up its BITS job. While data is still moving, it tells the stage watchdog the recipe is making progress, so a large download on a slow link is never abandoned. `Test-RecipeSchema` warns about a script that calls `Start-BitsTransfer` without `-Asynchronous`.

`Invoke-WebRequest` and `Invoke-RestMethod` are bounded already: Yardstick gives every call in a recipe a default timeout for the server to start answering, and for a download that stops receiving data partway (`webRequestTimeoutSeconds`).

If a recipe stage still makes no progress for `recipeStageTimeoutMinutes`, the watchdog abandons the recipe, records it as failed, and moves on to the next one. It does this by interrupting whatever the script is waiting on, so avoid catching every error in a retry loop, which would catch that interrupt too. `Start-Process -Wait` cannot be interrupted, so a recipe stuck there still ends the run.

#### GitHub API

Call `api.github.com` only through `Invoke-YardstickGitHubApi`, never with `Invoke-RestMethod`. It takes a full API URL or a path relative to it and returns what `Invoke-RestMethod` would:

```powershell
$release = Invoke-YardstickGitHubApi 'repos/brave/brave-browser/releases/latest'
```

It sends the GitHub token stored with `.\Set-YardstickCredential.ps1 -GitHub` (see [GitHub API token](Installation.md#github-api-token)) and identifies Yardstick to GitHub. Without a token every recipe on the server shares 60 calls an hour. `GithubDownloader` already uses it.

Read files from `raw.githubusercontent.com`, such as winget-pkgs manifests, with `Invoke-YardstickGitHubRaw`, which takes the full URL. It never sends the token:

```powershell
$manifest = Invoke-YardstickGitHubRaw "https://raw.githubusercontent.com/microsoft/winget-pkgs/master/manifests/a/Amazon/Kindle/$version/Amazon.Kindle.installer.yaml"
```

Both wait as long as GitHub asks when it throttles a call, as GitHub's terms require: the `Retry-After` time, the reset time once the rate limit is used up, or otherwise a minute, doubling while GitHub keeps throttling. The wait applies to every later call to any GitHub host, from any recipe. In a run the recipe is set aside and run again at the end, once the wait has passed, while the other recipes carry on; see [When GitHub asks Yardstick to wait](Installation.md#when-github-asks-yardstick-to-wait). So let the error from either helper stop the script rather than catching it and trying something else against GitHub. `Test-RecipeSchema` warns about a script that calls either host directly.

Downloads from `github.com/.../releases/download/...` are not API calls; fetch those as usual.

Scripts execute in this order:

1. `preDownloadScript` - Before download and version validation
2. `downloadScript` - Replaces default BITS download (working directory set to `$BuildSpace\$id\$version`)
3. `postDownloadScript` - After download completes (working directory set to `$BuildSpace\$id\$version`)
4. `postRunScript` - Last, whether the recipe succeeded or failed

### Environment Variables Available to Scripts

These variables are set once at startup from `preferences.yaml` and are available in all script blocks:

| Variable | Description |
|---|---|
| `$BuildSpace` | Staging directory for downloads (files go to `$BuildSpace\$id\$version\`) |
| `$Temp` | Temp directory |
| `$Scripts` | Scripts directory |
| `$Published` | Output directory for .intunewin files |
| `$Backup` | Backup directory for uploaded .intunewin files (empty when backups are disabled) |
| `$Recipes` | Recipes directory |
| `$Icons` | Icons directory |
| `$Tools` | Tools directory |
| `$Secrets` | Legacy plaintext secrets directory. Read secrets with `Get-Secrets -VaultName <name>`, which uses Windows Credential Manager |

### `preDownloadScript`

Executes before any download processing and before version validation. Use this to:
- Scrape version numbers from vendor websites
- Construct dynamic download URLs
- Set version-dependent variables

**Must set:**
- `$version` - The application version (validated immediately after this script runs)

**Commonly set:**
- `$url` - Download URL when not static in YAML
- `$fileName` - When filename includes version or is dynamic
- `$fileDetectionVersion` - Version string for file or MSI detection rules (defaults to `$version` if not set). May need to be padded to 4 parts: `$fileDetectionVersion = [VersionPro]::new($version).ToString(4)`

**Example (7-Zip):**
```yaml
preDownloadScript: |
  $html = $(Invoke-WebRequest "https://www.7-zip.org/download.html").content
  $html -match "a\/7z[0-9]{1,6}-x64\.msi" | Out-Null
  $url = "https://www.7-zip.org/$($matches[0])"
  $fileName = $($matches[0] -split "/")[1]
  $html -match "[0-9]{2}\.[0-9]{2}" | Out-Null
  $version = $matches[0]
  $fileDetectionVersion = $version
```

### `downloadScript`

Custom download logic. Yardstick uses BITS transfer by default, but this script replaces it entirely. The working directory is set to `$BuildSpace\$id\$version` before execution.

Use for:
- Custom authentication
- Cookie handling
- Multi-file downloads
- Selenium-based automation

**Must set (if not already set in `preDownloadScript`):**
- `$fileName` - Name of the downloaded file

**Important:** `$version` **cannot** be set here -- version validation happens between `preDownloadScript` and `downloadScript`. Always set `$version` in `preDownloadScript`.

**Must do:**
- Perform the actual file download (the default BITS transfer is skipped when this script is present)

### `manualDownload` (software dropbox)

Some vendors gate their installer behind a signed-in, licensed download that cannot be automated at all. Set `manualDownload: true` and an operator stages the payload in `<SoftwareDropbox>\<id>` instead; Yardstick copies the whole folder into the buildspace in place of a URL or `downloadScript`.

```yaml
manualDownload: true
preDownloadScript: |
  $installer = @($dropboxFiles | Where-Object Extension -eq '.exe' | Sort-Object LastWriteTime -Descending)[0]
  if (-not $installer) { throw "No .exe staged in $dropboxPath" }
  $fileName = $installer.Name
  $version  = $installer.VersionInfo.ProductVersion
```

`SoftwareDropbox` and `SoftwareArchive` are configured in `preferences.yaml`, never in the recipe. Set `manualDownloadFolder` only when the dropbox subfolder is not the recipe `id`.

Two extra variables are available to the script blocks:

| Variable | Description |
|----------|-------------|
| `$dropboxPath` | The staging folder, `<SoftwareDropbox>\<id>` |
| `$dropboxFiles` | `FileInfo`/`DirectoryInfo` objects for everything staged there |

After Intune accepts the upload, Yardstick moves the payload to `<SoftwareArchive>\<id>\<version>`. That empties the dropbox, which is what makes the next run skip the recipe rather than republishing the same build - so an empty dropbox is the normal steady state, not an error. Under `-Repair` an empty dropbox still gets the usual maintenance sweep.

The operator-facing side of this - staging files, archiving, and what each failure mode looks like - is documented in [SoftwareDropbox.md](SoftwareDropbox.md).

### `postDownloadScript`

Executes after download completes. The working directory is set to `$BuildSpace\$id\$version` before execution.

Use for:
- Extracting archives
- Modifying installer files
- Adding additional files to the package
- Post-processing downloaded content

**Example:**
```yaml
postDownloadScript: |
  Expand-Archive -Path $fileName -DestinationPath ".\extracted"
  Copy-Item "$Scripts\config.xml" -Destination "."
```

### `buildTools`

Lists the tools the recipe needs on the machine that builds the package, such as 7-Zip to expand an installer. Yardstick gets each one before the recipe contacts the vendor. A machine without the tool gets Yardstick's pinned copy, downloaded from the publisher into `Tools` and checked against a SHA-256 pinned in Yardstick; nothing is installed. If the tool can't be had, the recipe fails at the **Build Tools** stage with a message that starts `Build machine:`, so it's clear the machine needs fixing, not the recipe.

In the script, ask for the tool's path instead of searching for it yourself:

```yaml
buildTools: [7zip]
postDownloadScript: |
  $sevenZip = Get-YardstickBuildTool 7zip -ToolsPath $Tools
  & $sevenZip x -tnsis $fileName "-o$BuildSpace\$id\$version\expanded" -y
```

`Get-YardstickBuildTool` returns, in order: Yardstick's own copy in `Tools\<tool>\<version>`, a copy directly in `Tools`, the usual install folder (`Program Files\7-Zip` for 7-Zip), then one on `PATH`. The recipe test harness does the same, so a local or VM test behaves like a run. `Install-Yardstick.ps1 -Step Prerequisites` downloads the tools the recipes declare, and `Test-YardstickSetup.ps1` reports them.

Known tools: `7zip` (7-Zip 26.06, x64).

### `postRunScript`

Runs last for every recipe, including one that failed at an earlier stage, so it is the place to undo anything the earlier scripts set up. It cannot tell from its own position whether the upload happened. An error here marks the recipe failed under the "Post-Run Script" stage and does not stop the run.

Use for:
- Cleanup operations, such as revoking a token the download script obtained
- Logging
- Notifications
- Any post-deployment tasks

## Installation and Uninstallation

### MSI Installers

**`installScript`** (string) - MSI install command.
- Standard: `installScript: msiexec /i <filename> /qn /norestart`
- The `<filename>` placeholder is automatically replaced

**`uninstallScript`** (string) - MSI uninstall command.
- Standard: `uninstallScript: msiexec /x <productcode> /qn /norestart`
- The `<productcode>` placeholder is automatically populated from the MSI

### EXE Installers

**`installScript`** (string) - EXE install command with silent switches.
- Example: `installScript: <filename> /S`
- Example: `installScript: <filename> /VERYSILENT /NORESTART`

**`uninstallScript`** (string) - EXE uninstall command.
- Example: `uninstallScript: '"C:\Program Files\App\uninstall.exe" /S'`
- Use proper escaping for paths with spaces

### PowerShell Install Scripts

**`powerShellInstallScript`** (string) - PowerShell script content for complex installations.
- Automatically creates `install.ps1` in the package
- Auto-generates `installScript` as: `powershell.exe -noprofile -executionpolicy bypass -file .\install.ps1`
- Only auto-generates if `installScript` is not also set

**`powerShellUninstallScript`** (string) - PowerShell script content for complex uninstallations.
- Automatically creates `uninstall.ps1` in the package
- Auto-generates `uninstallScript` as: `powershell.exe -noprofile -executionpolicy bypass -file .\uninstall.ps1`
- Only auto-generates if `uninstallScript` is not also set

#### Execution bitness (important)

The Intune Management Extension is a **32-bit process**, and everything it
launches inherits that. A bare `powershell.exe` resolves by `PATH`, which under
WOW64 means `SysWOW64` - so your script runs 32-bit and sees a *redirected*
machine:

| What you read | What a 32-bit script actually gets |
| --- | --- |
| `HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall` | the `WOW6432Node` view - a 64-bit app's ARP key is **invisible** |
| `HKLM:\SOFTWARE\Vendor\Product` | `HKLM:\SOFTWARE\WOW6432Node\Vendor\Product` |
| `[Environment]::GetFolderPath('ProgramFiles')` | `C:\Program Files (x86)` |
| `C:\Windows\System32\...` | `C:\Windows\SysWOW64\...` |

Note that `$env:ProgramFiles` is *inherited* from the parent's environment block
rather than rewritten by WOW64, so it is not a reliable signal either way - do
not use its value to infer which bitness you are running in.

This is a silent failure mode, not a loud one. A typical uninstaller looks up the
ARP key, finds nothing, falls through to its cleanup branch where every
`Remove-Item` is `-ErrorAction SilentlyContinue`, and then `exit 0`. Intune
records "uninstall succeeded" while detection keeps finding the app.

**Yardstick handles this for you.** Every generated `install.ps1` and
`uninstall.ps1` gets a guard prepended that re-launches the script once under
native PowerShell and propagates the child's exit code, so by the time your code
runs the process is 64-bit. You do not need to add one.

Two consequences worth knowing:

- The `.ps1` in the buildspace is **not** byte-identical to your recipe YAML. It
  has a clearly delimited `--- Begin Yardstick native-bitness guard ---` preamble,
  which offsets line numbers in any error message that reports one.
- The guard is a script preamble, not a `%SystemRoot%\sysnative\...` command line,
  because `sysnative` is a virtual alias that **only exists inside a 32-bit
  process**. A sysnative command line is correct under the Management Extension
  but fails outright under any 64-bit caller - including the test harness's
  `-AgentBitness x64` mode. The preamble is correct in both.

If you set `installScript`/`uninstallScript` explicitly you are overriding the
generated command line, but the guard is still present in the `.ps1`, so pointing
your own command line at a bare `powershell.exe` is fine.

**Write the exit code honestly.** Intune reads it. An unconditional `exit 0` at
the end of an uninstaller is what let this bug class go unnoticed - verify the
removal actually happened and exit non-zero if it did not:

```yaml
powerShellUninstallScript: |
  # ... removal work ...
  $stillOnDisk = Test-Path -LiteralPath (Join-Path $appRoot 'bin\App.exe')
  $stillRegistered = Test-Path -LiteralPath $arpKey
  if ($stillOnDisk -or $stillRegistered) {
    Write-Output "App is still present (onDisk=$stillOnDisk registered=$stillRegistered)."
    exit 1
  }
  exit 0
```

**Example (QGIS):**
```yaml
powershellInstallScript: |
  Invoke-WebRequest -Uri "https://github.com/google/fonts/raw/main/OpenSans.ttf" -UseBasicParsing
  if (Test-Path -Path "$($env:ProgramData)\Microsoft\Windows\Start Menu\Programs\QGIS*") {
    Remove-Item -Path "$($env:ProgramData)\Microsoft\Windows\Start Menu\Programs\QGIS*" -Recurse -Force
  }
  Start-Process -FilePath "msiexec" -ArgumentList "/i `"<filename>`" INSTALLDIR=`"$env:ProgramFiles\QGIS`" /qn /norestart" -Wait
```

## Detection Rules

Yardstick supports four detection types: `msi`, `file`, `registry`, and `script`.

### MSI Detection

**`detectionType: msi`**

The simplest detection method. Automatically extracts and uses the MSI ProductCode via `Get-MsiProductCode` after download.

**Required fields:**
- `detectionType: msi`

**Optional fields:**
- `fileDetectionVersion` (string) - Overrides the MSI product version used in detection. Defaults to `$version` if not set.

**Example:**
```yaml
detectionType: msi
```

### File Detection

**`detectionType: file`**

Detects based on file existence, version, date, or size.

**Required fields:**
- `detectionType: file`
- `fileDetectionPath` (string) - Full folder path where the file exists
- `fileDetectionName` (string) - Filename to detect
- `fileDetectionMethod` (string) - Detection method: `version`, `exists`, `modified`, `created`, `size`

**Version detection fields:**
- `fileDetectionVersion` (string) - Expected version. Defaults to `$version` if not set. Set in `preDownloadScript` when version padding is needed.
- `fileDetectionOperator` (string) - Comparison operator: `equal`, `notEqual`, `greaterThan`, `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`

**Date detection fields:**
- `fileDetectionDateTime` (datetime) - Date/time to compare against
- `fileDetectionOperator` (string) - Same operators as version

**Size detection fields:**
- `fileDetectionValue` (integer) - File size in **MB**
- `fileDetectionOperator` (string) - Same operators as version

**Example (Notepad++):**
```yaml
detectionType: file
fileDetectionPath: 'C:\Program Files\Notepad++'
fileDetectionName: notepad++.exe
fileDetectionMethod: version
fileDetectionVersion:  # Set in preDownloadScript; defaults to $version if omitted
fileDetectionOperator: equal
```

### Registry Detection

**`detectionType: registry`**

Detects based on registry key/value existence or value content.

**Required fields:**
- `detectionType: registry`
- `registryDetectionMethod` (string) - Detection method: `exists`, `notExists`, `string`, `integer`, `version`
- `registryDetectionKey` (string) - Full registry path including hive

**Value-based detection fields:**
- `registryDetectionValueName` (string) - Name of the registry value
- `registryDetectionValue` (string/int) - Expected value
- `registryDetectionOperator` (string) - Comparison operator (same as file detection)

> **Note:** Registry detection fields can be set dynamically in scripts. For example, `$registryDetectionKey` can be set in `preDownloadScript` when the key path includes a version number. See `djv.yaml` for this pattern.

**Example (Firefox):**
```yaml
detectionType: registry
registryDetectionMethod: exists
registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox <version> (x64 en-US)'
```

**Note:** The `<version>` placeholder in registry keys is automatically replaced by `Update-ScriptPlaceholders`.

### Additional Detection Rules

**`additionalDetectionRules`** (list, optional)

Intune lets a Win32 app have several manual detection rules, and the app counts as installed only when **all** of them match. The top-level detection fields above are always the primary rule. `additionalDetectionRules` adds more rules alongside it. Use it when a single value can't tell the app apart, for example when Firefox and Firefox ESR share one uninstall key and only `DisplayName` shows the release track.

Each entry is a mapping that uses the same field names as a top-level `file` or `registry` rule:

```yaml
detectionType: registry
registryDetectionMethod: version
registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox'
registryDetectionValueName: DisplayVersion
registryDetectionOperator: greaterThanOrEqual
additionalDetectionRules:
  - detectionType: registry
    registryDetectionMethod: string
    registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox'
    registryDetectionValueName: DisplayName
    registryDetectionOperator: equal
    registryDetectionValue: Mozilla Firefox ESR (x64 en-US)
```

**Rules:**
- An entry's `detectionType` must be `file` or `registry`. Intune does not allow a script rule alongside other rules, and an extra `msi` rule would only repeat the primary product code.
- You can't use `additionalDetectionRules` when the primary `detectionType` is `script`. Put all the logic in the detection script instead.
- Every entry must list its own required fields: `fileDetectionPath`/`fileDetectionName`/`fileDetectionMethod` for `file`, and `registryDetectionKey`/`registryDetectionMethod` for `registry`. Registry `string`, `integer` and `version` rules also need `registryDetectionValueName` and `registryDetectionOperator`, and `string`/`integer` rules need `registryDetectionValue`. The schema validator treats missing fields in an entry as errors, because it cannot see assignments that scripts make to list entries.
- Version comparisons with no value set (`fileDetectionVersion` for `file`, `registryDetectionValue` for `registry`) default to the recipe's `$version`, the same as for the primary rule.
- `<filename>`, `<version>` and `<productcode>` placeholders are replaced in the path, name, key and value fields of each entry.
- To set an entry's value from a script, change the entry in place. For example, in `preDownloadScript` use `$additionalDetectionRules[0].registryDetectionValue = "..."`.
- Supersedence and the DETECT anchor only look at the primary rule. Keep the version comparison in the primary rule.

### Script Detection

**`detectionType: script`**

Custom PowerShell detection script for complex scenarios.

**Required fields:**
- `detectionType: script`
- `detectionScript` (string) - PowerShell script content

**Optional fields:**
- `detectionScriptFileExtension` (string) - Script file extension (default from preferences)
- `detectionScriptRunAs32Bit` (boolean) - Run in 32-bit context (default from preferences)
- `detectionScriptEnforceSignatureCheck` (boolean) - Require signed script (default from preferences)

**Example (Python 3):**
```yaml
detectionType: script
detectionScript: |
  $version = "<version>"
  $dirVersion = (($version.Split('.')[0,1] -join '.').Replace('.',''))
  $pythonExe = Join-Path $env:ProgramFiles ("Python" + $dirVersion + "\python.exe")
  $installedVersion = $null
  if (Test-Path $pythonExe) {
      $installedVersion = (Get-Item -Path $pythonExe -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
  }
  if ($installedVersion -eq "$version") {
      Write-Output "Detected"
      exit 0
  }
  Write-Output "Not Detected"
  exit 1
```

> **Note:** The `<version>` placeholder in `detectionScript` is replaced by `Update-ScriptPlaceholders`, so you can use it to inject the current version at packaging time.

## Installation Behavior Settings

These settings control how Intune handles installation. All default to values in `preferences.yaml` when omitted.

**`installExperience`** (string) - Installation context.
- Values: `system`, `user`
- Example: `installExperience: system`

**`restartBehavior`** (string) - Restart handling.
- Values: `allow`, `suppress`, `force`, `basedOnReturnCode`
- Example: `restartBehavior: suppress`

**`maximumInstallationTimeInMinutes`** (integer) - Installation timeout.
- Example: `maximumInstallationTimeInMinutes: 60`

**`allowUserUninstall`** (boolean) - Allow users to uninstall.
- Example: `allowUserUninstall: false`

## System Requirements

**`minOSVersion`** (string) - Minimum Windows version required.
- Values: `W10_1607`, `W10_1703`, `W10_1709`, `W10_1803`, `W10_1809`, `W10_1903`, `W10_1909`, `W10_2004`, `W10_20H2`, `W10_21H1`, `W10_21H2`, `W10_22H2`, `W11_21H2`, `W11_22H2`, `W11_23H2`, `W11_24H2`
- Default: From `preferences.yaml`
- Example: `minOSVersion: W10_20H2`

**`architecture`** (string) - Target architecture.
- Values: `x64`, `x86`, `arm64`, `none`
- Default: From `preferences.yaml`
- Example: `architecture: x64`

**`is32BitApp`** (boolean) - Indicates if application is 32-bit.
- Default: From `preferences.yaml`
- Example: `is32BitApp: false`

## Deployment Configuration

**`scopeTags`** (array) - Intune scope tags for RBAC.
- Default: From `preferences.yaml`
- Scope tags are specific to your tenant, so set them in `Local\recipeOverrides.yaml` (see [Site-Specific Overrides](#site-specific-overrides)) rather than in a recipe you share
- Example:
  ```yaml
  scopeTags:
    - My Scope Tag
    - My Scope Tag 2
  ```

**`categories`** (array, optional) - Intune app categories, shown in Company Portal.
- Names match existing categories in the tenant case-insensitively (built-ins include `Productivity`, `Business`, `Collaboration & Social`); Yardstick does not create categories, and an unknown name fails the upload.
- Like `displayName` and `description`, only applied when a new app or version is created. Existing versions keep their categories.
- A category your tenant created exists only there, so set it in `Local\recipeOverrides.yaml` (see [Site-Specific Overrides](#site-specific-overrides)) rather than in a recipe you share
- Example: `categories: ["productivity", "business"]`

**`featured`** (boolean, optional) - Show the app as featured in Company Portal.
- Default: `false`
- Set on every new version Yardstick creates, so featuring an app by hand in Intune is lost on the next update. Use this field instead.
- Which apps to feature is your choice, so set it in `Local\recipeOverrides.yaml` rather than in a recipe you share
- Example: `featured: true`

**`owner`** (string) - Application owner.
- Default: From `preferences.yaml`
- Example: `owner: IT Department`

**`defaultDeploymentGroups`** (array) - Azure AD groups for automatic assignment.
- Default: From `preferences.yaml`
- Example:
  ```yaml
  defaultDeploymentGroups:
    - All Users
    - IT Pilot Group
  ```

Required assignments are not set in a recipe. Add them to the app in Intune, and Yardstick moves them to each new version (see [Supersedence & Auto-Update](#supersedence--auto-update)).

**`availableDateOffset`** (integer) - Days from now when app becomes available.
- Default: From `preferences.yaml`
- Example: `availableDateOffset: 0`

**`deadlineDateOffset`** (integer) - Days from now for required installation deadline.
- Default: From `preferences.yaml`
- Example: `deadlineDateOffset: 7`

## Version Management

**`numVersionsToKeep`** (integer) - Number of app versions to retain in Intune.
- Default: From `preferences.yaml`
- Example: `numVersionsToKeep: 2`
- Note: When `versionLock` is set, this is forced to 1

**`versionLock`** (string) - Lock to specific version pattern using wildcards.
- Set it in the recipe, or for your site only in `Local\recipeOverrides.yaml`. There is no preference for it.
- Pattern: Use `x` for wildcard positions
- A lock matches whole numbers: `3.1` matches `3.1.4` but not `3.12.0`
- Example: `versionLock: 3.11.x` (only deploy Python 3.11.x versions)
- Example: `versionLock: 2024.x.x` (only deploy 2024.x.x versions)

**`displayVersion`** (string) - Override version shown in Intune (optional).
- Useful when file version differs from marketing version

**`minRunInterval`** (integer) - Minimum number of days between runs of this recipe, for vendor sites that throttle or block repeated requests.
- Default: `0` (run every time). There is no preference for it; set it in the recipe, or for your site only in `Local\recipeOverrides.yaml`.
- Example: `minRunInterval: 7`
- Counts calendar days: a recipe that last ran on the 1st with `minRunInterval: 7` runs again on the 8th, whatever the time of day.
- A run counts once the recipe is about to contact the vendor, just before its `preDownloadScript`. The recipe does not have to succeed, because a failed attempt still counts against the vendor's limit.
- When it is too soon, the recipe is skipped like an up-to-date one (`-Repair` still runs its maintenance sweep). `-Force` ignores the interval.
- Last-run times are kept per machine in `Local\recipeRunHistory.json`. Delete a recipe's entry to let it run on the next pass.

## Supersedence & Auto-Update

Yardstick wires up Intune's **native** update path rather than shipping a custom
remediation. Every run, the newly uploaded version becomes the single superseding
parent for the versions Yardstick keeps, and Intune's auto-update setting is
switched on for its available-intent assignments.

Assignments are handled differently per intent:

- **Required assignments** are *moved* from older versions onto the newest,
  consolidating them on a single app. Required deployments install
  unconditionally, so nothing else is needed for them.
- **Available assignments** are *copied* onto the newest and deliberately left in
  place on the older version - but only when that older version ends up
  superseded. Microsoft documents that "any application assignment changes delete
  the component responsible for auto-updating the app" - that component is created
  on the device when the user installs from Company Portal. Removing the old
  available assignment would therefore break auto-update for exactly the devices
  we want to update.

When an available assignment's source will *not* be superseded - because the
recipe sets `supersedence: false`, or because the source is a duplicate of the
version being published - the assignment is **moved** instead, exactly as older
Yardstick releases did. Copying without supersedence would only leave a second
Company Portal listing with no update path.

Supersedence itself is configured regardless of intent; auto-update is only
applied to **available** assignments because Intune only honours it there
("the supersedence auto-update only applies for *available* assignments").

**`supersedence`** (boolean) - Whether the newest version declares supersedence over kept older versions.
- Default: From `preferences.yaml` (`defaultSupersedence`)
- Example: `supersedence: true`
- Set `false` for apps where you deliberately want side-by-side installs.

**`uninstallPreviousVersion`** (boolean) - Selects the supersedence behavior.
- `true` -> Intune supersedence type `Replace` (uninstall the prior version first)
- `false` -> Intune supersedence type `Update` (in-place upgrade; default)
- Default: From `preferences.yaml` (`defaultUninstallPreviousVersion`)
- The DETECT anchor is always superseded with `Update`, never `Replace`.

**`autoUpdateOnAssignment`** (boolean) - Enables Intune's native auto-update
(`settings.autoUpdateSettings.autoUpdateSupersededAppsState = enabled`) so Intune
pushes the new version to devices already running a superseded version.
- Default: From `preferences.yaml` (`defaultAutoUpdate`)
- Accepted alias: `autoUpdate` (older recipes continue to work).
- Example: `autoUpdateOnAssignment: true`
- Only applied to available-intent assignments on the newest app - required-only
  recipes are a no-op here.
- Intune needs two device check-ins (roughly 8-16 hours) before an auto-update
  install lands.

**`groupSkipAutoUpdates`** (array) - Entra group IDs (device or user) that must
never be auto-updated for this app, even though `autoUpdateOnAssignment` is on.
- Default: none, but the list is **added to** `preferences.yaml`
  (`defaultGroupsSkipAutoUpdates`) rather than replacing it. This is the one
  recipe setting that unions with its preference instead of overriding it: a
  group excluded tenant-wide cannot be re-enabled by a recipe.
- Assignments targeting a listed group are held at `notConfigured`, so adding a
  group here also turns *off* auto-update that an earlier run enabled.
- Only group-targeted assignments can be skipped. All-devices and all-users
  assignment targets carry no group ID and are unaffected.
- Example:
  ```yaml
  groupSkipAutoUpdates:
    - 00000000-1111-2222-3333-444444444444
  ```

Ordering within a run: assignments migrate first, expired versions are pruned
next, and only then is supersedence attached. Intune refuses to delete an app that
still participates in a supersedence relationship, so the graph is always built
against versions that survive the run. Retention is still governed by
`numVersionsToKeep`, and Yardstick keeps the graph inside Intune's 10-node
supersedence limit.

## The DETECT Anchor

For recipes that detect installs by *version comparison* (`detectionType: msi`,
or `file`/`registry` with `fileDetectionMethod: version`/`registryDetectionMethod: version`),
Yardstick preserves one "anchor" version - renamed `Ω DETECT - <DisplayName>` -
that is never pruned or renamed.

Supersedence only fires when Intune can *detect* the superseded app on the device.
A recipe that keeps two versions can only detect the two most recent releases, so
a machine that has been offline for a year is invisible to the update chain. The
anchor is an old version whose `greaterThanOrEqual` detection rule matches almost
any install, and the newest version supersedes it - which is what actually pulls
those stale endpoints forward.

- The anchor is chosen automatically the first time Yardstick runs against an
  app under the new model: the oldest surviving Intune version is pinned.
- After it is pinned it stays put forever (unless you manually rename or
  delete it in the Intune console).
- The anchor is always a supersedence *target* of the newest version, and always
  with type `Update` - a `Replace` against its wide detection rule would uninstall
  the app from every device that has any version installed.
- The anchor never supersedes anything itself, needs no assignments (a superseded
  app does not have to be targeted), and is excluded from `(N-x)` renaming.
- Non-version detection types (script, existence-only checks) do not use an
  anchor - retention behaves like a flat `numVersionsToKeep`.
- Master switch: `useDetectAnchor: false` in `preferences.yaml` disables the
  anchor concept entirely.

Existing tenants can be brought onto this model in one pass with
`.\Migrate-ToSupersedenceModel.ps1` (supports `-WhatIf` and `-ApplicationId`).

## Recipe Inheritance

Recipes support single-level inheritance via the `base` field. When a recipe contains a `base` field, the referenced base recipe is loaded and the child recipe's fields are overlaid on top.

**`base`** (string) - The `id` of another recipe to inherit from.
- Child fields override base fields (shallow merge)
- Chained inheritance is not supported (a base recipe cannot have its own `base` field)
- The `base` field itself is excluded from the merged result

**Example:**
```yaml
base: photoshop
id: photoshop_sdl
displayName: Adobe Photoshop (SDL)
description: Adobe Photoshop for the SDL labs
```

This inherits all fields from `photoshop.yaml` and overrides only `id`, `displayName`, and `description`.

## Site-Specific Overrides

Values that only make sense in your tenant, such as scope tags, belong in
`Local\recipeOverrides.yaml` rather than in the recipe. The `Local` folder is excluded
from Git, so the recipes stay shareable and a `git pull` never touches your values.

Each entry is a recipe id (the recipe's file name without `.yaml`) and the fields that
replace the recipe's own when Yardstick runs it:

```yaml
7zip:
  scopeTags:
    - Workstations
    - Labs
7zip.arm64:
  scopeTags:
    - Workstations
    - Labs
```

- Any recipe field can be overridden except `id` and `base`. An entry that sets `variantOf` defines a [variant](#variants-more-than-one-app-from-a-recipe) instead.
- Each field is replaced whole: an overridden `scopeTags` list replaces the recipe's list rather than adding to it.
- Overrides are applied after [Recipe Inheritance](#recipe-inheritance) and apply only to the recipe they name. A recipe that uses `base` needs its own entry; it does not pick up its base recipe's.
- The file is optional. If it cannot be read, or an entry is malformed, Yardstick stops before processing any recipe, rather than uploading apps without the overridden values. `.\Test-YardstickSetup.ps1` checks the file and warns about entries that name no recipe.

### Shared overrides

When several machines run Yardstick, keep one overrides file and one icon folder on a share and let every machine sync with them. The installer asks for both (or pass `-SharedIcons` and `-SharedRecipeOverrides`), or turn it on in `Local\preferences.yaml`:

```yaml
syncSharedContent: true
SharedIcons: \\server\share\Intune\Icons
SharedRecipeOverrides: \\server\share\Intune\Yardstick\recipeOverrides.yaml
```

Every run syncs before it reads any recipe, and so do the recipe harness scripts (`Invoke-RecipeLab.ps1`, `Test-RecipeSchema.ps1` and `Invoke-RecipeInstallTest.ps1`; pass `-NoSync` to `Test-RecipeSchema.ps1` to skip it). Sync works in both directions:

- **Icons.** An icon only one side has is copied to the other, and where both have an icon by the same name, the newer one replaces the older. Two copies with the same date but different contents are left alone and reported. Only `.png`, `.jpg` and `.jpeg` files are synced, each is checked to be a complete image before it is copied (so a half-copied or corrupt icon never replaces a good one), and nothing is ever deleted.
- **Recipe overrides.** Each field of each entry in `Local\recipeOverrides.yaml` is compared with the shared file and with its value at the last sync:
  - a field you changed or added locally is written to the shared file (an entry the shared file lacks is added, in alphabetical order when the file is sorted, keeping its comments);
  - a field someone changed on the share is updated in your local file, and a field removed from the share is removed locally;
  - a field changed on both sides to different values is a conflict: neither file changes, your local value keeps applying on this machine, and every run warns until the two agree.

  By default, deleting a field or entry locally never deletes it from the share - edit the shared file to do that. Set `syncOverrideDeletions: true` in `Local\preferences.yaml` to have local deletions written through:
  - a field your local file held at the last sync and no longer holds is deleted from the shared file, and an entry left with no fields is deleted whole;
  - if someone changed that field on the share since the last sync, it is kept there and the run warns; the shared value then applies on this machine;
  - entries that only the shared file has were never in your local file, so they are never deleted;
  - if your local file has gone missing or empty, nothing is deleted and the run warns, in case that was a mistake;
  - deletions that would leave the shared file with no entries are not written, and the run warns: other machines would take an empty shared file for a mistake and stop syncing. Edit the shared file to empty it.

  The first sync after upgrading only records which fields your local file holds; deletions are written through from the sync after that.

  Entries that only the shared file has are not copied into your local file; they apply through the synced copy, `Local\recipeOverrides.shared.yaml`.

  After `SharedRecipeOverrides` is pointed at a different file, the first sync with it starts afresh and warns: nothing synced with the old file is removed from or deleted in either file, and a field that differs between your local file and the new shared file is reported as a conflict.

`Local\recipeOverrides.yaml` is layered on top of the synced copy, field by field: where both set a field for the same recipe, the local value wins, and the shared file's other fields still apply.

Sync never gets in the way of a run that would otherwise be healthy. Nothing is written unless both overrides files parse, every write is checked by reading it back, and the shared file is changed only under a lock, only if no one else changed it in the meantime, and with its previous content kept as `recipeOverrides.yaml.bak`. If the share cannot be reached, a file is malformed, or the shared file has suddenly gone missing or empty, the run logs a warning and carries on with the icons it has and the last synced overrides. With `syncSharedContent` off (the default), neither path is read and the synced copy is ignored.

### Recipes that need your values

A few shared recipes cannot work without a value only your organization knows, such as a Zoom vanity URL or an SCCM site code. They ship with a placeholder in capitals, `<YOUR_...>`, where that value goes:

```yaml
url: \\<YOUR_SITE_SERVER>\SMS_<YOUR_SITE_CODE>\Client
```

Copy the whole field into `Local\recipeOverrides.yaml` with your values filled in:

```yaml
sccmclient:
  url: \\cm01.example.com\SMS_ABC\Client
```

A recipe that still has a `<YOUR_...>` placeholder after its overrides are applied fails at the Configuration stage, naming the fields to set, and the rest of the run carries on. `.\Test-YardstickSetup.ps1` lists these recipes before you run them. When you write a recipe that needs a site value, use the same form - `<YOUR_` followed by capitals, digits and underscores - so both checks find it.

### Variants: more than one app from a recipe

Sometimes a site needs the same software as two apps configured differently, such as a Zoom for lab machines next to the Zoom for everyone else. Rather than copying the recipe, add an entry for the second app to `Local\recipeOverrides.yaml` that names the recipe in `variantOf`:

```yaml
zoom:
  installScript: msiexec /i <filename> /qn /norestart ZConfig="ForceSSOUrl=example"
zoom.labs:
  variantOf: zoom
  displayName: Zoom (Labs)
  installScript: msiexec /i <filename> /qn /norestart ZConfig="ForceSSOUrl=example;DisableUserSignUp=1"
  scopeTags:
    - Labs
```

Each run then builds `zoom.labs` straight after `zoom`, as an app of its own with its own versions, supersedence and assignments.

- The variant starts from the recipe with the recipe's own entry already applied, and its entry is applied on top, field by field. It only needs the fields that differ: above, `zoom.labs` keeps everything from `zoom` except its name, install command and scope tags.
- It must set a `displayName` different from the recipe's. Intune apps are matched by name, so a variant with the recipe's name would replace the recipe's apps.
- Its id is the entry's name. Use it like a recipe id: `-ApplicationId zoom.labs`, or list it in a group in `RecipeGroups.yaml`. `-All` runs every variant. Pick an id no recipe file has; `<recipe>.<variant>` is the convention.
- A variant of a disabled or interactive recipe is skipped with it. A variant cannot be built from another variant.
- A variant of a manual-drop recipe has its own folder in the software dropbox, named after the variant's id, even when the recipe sets `manualDownloadFolder`. Stage the media in both folders. The variant can name another folder in its entry, but not the recipe's: each archives the drop once it has published it.
- Variants sync through [shared overrides](#shared-overrides) like any other entry.

`.\Test-YardstickSetup.ps1` lists the variants and warns about any that cannot be built: one built from a recipe that does not exist, one without a displayName of its own, or two with the same displayName.

## Dependency Management

**`allowDependentLinkUpdates`** (boolean) - Allow updating dependency links when creating new versions.
- Default: From `preferences.yaml`
- Example: `allowDependentLinkUpdates: true`

**`dependentLinkUpdateEnabled`** (boolean) - Enable dependency link update feature.
- Default: From `preferences.yaml`

**`dependentLinkUpdateRetryCount`** (integer) - Number of retry attempts for dependency updates.
- Default: From `preferences.yaml` (typically 3)

**`dependentLinkUpdateRetryDelaySeconds`** (integer) - Delay between retry attempts.
- Default: From `preferences.yaml` (typically 5)

**`dependentLinkUpdateTimeoutSeconds`** (integer) - Timeout for dependency updates.
- Default: From `preferences.yaml` (typically 60)

**`dependentApplicationBlocklist`** (array) - Display names of apps whose dependency on this one Yardstick should leave alone.
- Matches the dependent app's display name in Intune, ignoring case. It is not a recipe id or an Intune app id.
- Default: From `preferences.yaml`
- Formerly `dependentApplicationBlacklist`. The old name still works, and Yardstick warns to rename it.
- Example:
  ```yaml
  dependentApplicationBlocklist:
    - Legacy App That Pins An Old Runtime
    - Lab Image Bundle
  ```

## Placeholders

`Update-ScriptPlaceholders` automatically replaces placeholders in these fields: `installScript`, `powerShellInstallScript`, `uninstallScript`, `powerShellUninstallScript`, `detectionScript`, and `registryDetectionKey`. They are also replaced in the `fileDetectionPath`, `fileDetectionName`, `fileDetectionVersion`, `registryDetectionKey` and `registryDetectionValue` fields of each `additionalDetectionRules` entry.

The three placeholders are:

| Placeholder | Replaced With | Notes |
|---|---|---|
| `<filename>` | `$fileName` | The downloaded file name |
| `<version>` | `$version` | The application version |
| `<productcode>` | MSI ProductCode | Only populated for MSI packages (extracted by `Get-MsiProductCode` after download) |

Placeholder replacement runs three times during processing: before download, after download, and after MSI product code extraction. If any placeholders remain unreplaced after all three passes, the recipe fails with an error.

**Example:**
```yaml
installScript: msiexec /i <filename> /qn /norestart
uninstallScript: msiexec /x <productcode> /qn /norestart
```

Becomes:
```powershell
msiexec /i ChromeSetup.msi /qn /norestart
msiexec /x {8A69D345-D564-463C-AFF1-A69D9E530F96} /qn /norestart
```

## Complete Examples

### MSI Installer Example (Google Chrome)

```yaml
url: https://dl.google.com/chrome/install/googlechromestandaloneenterprise64.msi
urlRedirects: false
preDownloadScript: |
  $VURL = "https://versionhistory.googleapis.com/v1/chrome/platforms/win64/channels/stable/versions/all/releases?filter=endtime=none&order_by=fraction%20desc"
  $Content = Invoke-WebRequest $VURL
  $JSON = $Content.content | ConvertFrom-JSON
  $Version = $JSON.releases[0].version
  $fileDetectionVersion = $Version
installScript: msiexec /i <filename> /qn /norestart
uninstallScript: msiexec /x <productcode> /qn /norestart
fileName: googlechromestandaloneenterprise64.msi
iconFile: GoogleChrome.png
id: GoogleChrome
displayName: Google Chrome
publisher: Google
description: A web browser by Google
detectionType: msi
```

### EXE Installer with File Detection Example (Notepad++)

```yaml
url:
urlRedirects: false
preDownloadScript: |
  $html = Invoke-WebRequest "https://notepad-plus-plus.org/downloads/"
  $s = $($html.links | Select-String "Current Version") -replace ".{0,}Current Version "
  $version = ($s.Substring(0, $s.IndexOf(";")) -split "<")[0]
  $url = "https://github.com/notepad-plus-plus/notepad-plus-plus/releases/download/v$version/npp.$version.Installer.x64.exe"
  $fileName = "npp.$version.Installer.x64.exe"
  $fileDetectionVersion = $version
installScript: <filename> /S
uninstallScript: '"C:\Program Files\Notepad++\uninstall.exe" /S'
iconFile: npp.png
id: notepadplusplus
displayName: Notepad++
publisher: Don Ho
description: 'A free source code editor and Notepad replacement'
detectionType: file
fileDetectionPath: 'C:\Program Files\Notepad++'
fileDetectionName: notepad++.exe
fileDetectionMethod: version
fileDetectionOperator: equal
```

### Registry Detection Example (Firefox)

```yaml
url: https://download.mozilla.org/?product=firefox-msi-latest-ssl&os=win64&lang=en-US
urlRedirects: true
preDownloadScript: |
  $filename = $URL.split("/")[-1].replace("%20", " ")
  $version = ($filename.split(" ")[-1] -Split "\.msi")[0]
installScript: msiexec /i "<filename>" /qn /norestart
uninstallScript: |
  "%ProgramFiles%\Mozilla Firefox\uninstall\helper.exe" -ms
iconFile: firefox.png
id: firefox
displayName: Mozilla Firefox
publisher: The Mozilla Foundation
description: Mozilla Firefox is a free and open-source web browser
detectionType: registry
registryDetectionMethod: exists
registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox <version> (x64 en-US)'
```

### Multiple Detection Rules Example (Firefox ESR)

Firefox ESR and Rapid Release Firefox write the same uninstall key, so a version check on its own would also match a newer Rapid Release install. A second rule requires the ESR `DisplayName` as well. Both rules must match.

```yaml
url: https://download.mozilla.org/?product=firefox-esr-msi-latest-ssl&os=win64&lang=en-US
urlRedirects: true
preDownloadScript: |
  $filename = $URL.split("/")[-1].replace("%20", " ")
  $version = ($filename.split(" ")[-1] -Split("esr\.msi"))[0]
  $registryDetectionValue = $version
installScript: msiexec /i "<filename>" /qn /norestart
uninstallScript: |
  "%ProgramFiles%\Mozilla Firefox\uninstall\helper.exe" -ms
iconFile: firefox.png
id: firefoxesr
displayName: Mozilla Firefox ESR
publisher: The Mozilla Foundation
description: Mozilla Firefox ESR is a free and open-source web browser
detectionType: registry
registryDetectionMethod: version
registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox'
registryDetectionValueName: DisplayVersion
registryDetectionOperator: greaterThanOrEqual
additionalDetectionRules:
  - detectionType: registry
    registryDetectionMethod: string
    registryDetectionKey: 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Mozilla Firefox'
    registryDetectionValueName: DisplayName
    registryDetectionOperator: equal
    registryDetectionValue: Mozilla Firefox ESR (x64 en-US)
```

### Registry Detection with Dynamic Keys Example (DJV)

```yaml
url: https://github.com/grizzlypeak3d/DJV
urlRedirects: false
preDownloadScript: |
  using module ".\Modules\Custom\GithubDownloader.psm1"
  $downloadFileRegex = "djv-.*amd64\.exe$"
  $versionRegex = "(\.{0,1}[0-9]{1,2}){3}"
  $Script:downloader = [GithubDownloader]::new($URL, $downloadFileRegex, $versionRegex)
  $downloader.Update()
  $Version = $downloader.LatestVersion
  $URL = $downloader.URL
  $filename = $downloader.filename
  $registryDetectionKey = "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\DJV $Version"
  $registryDetectionValue = $Version
installScript: <filename> /S
uninstallScript: '"%ProgramFiles%\DJV <version>\Uninstall.exe" /S'
iconFile: djv.png
id: djv
displayName: DJV
publisher: Grizzly Peak Software
description: DJV is an open source application for media playback and review.
detectionType: registry
registryDetectionValueName: DisplayVersion
registryDetectionOperator: greaterThanOrEqual
registryDetectionMethod: version
```

### Script Detection Example (Python 3)

```yaml
url:
urlRedirects: false
preDownloadScript: |
  $html = $(Invoke-WebRequest "https://www.python.org/downloads/windows/").Content
  $html -match "Latest Python 3 Release - Python 3\.[0-9]{1,3}\.[0-9]{1,3}" | Out-Null
  $version = $($($matches[0] -split "-")[1]).Trim(" Python")
  $url = "https://www.python.org/ftp/python/$version/python-$version-amd64.exe"
  $fileName = "python-$version-amd64.exe"
installScript: '<filename> /quiet InstallAllUsers=1 PrependPath=1'
uninstallScript: '<filename> /quiet /uninstall'
iconFile: python3.png
id: python3
displayName: Python 3
publisher: Python Software Foundation
description: Python is a programming language that lets you work quickly and integrate systems effectively.
detectionType: script
detectionScript: |
  $version = "<version>"
  $dirVersion = (($version.Split('.')[0,1] -join '.').Replace('.',''))
  $pythonExe = Join-Path $env:ProgramFiles ("Python" + $dirVersion + "\python.exe")
  $installedVersion = $null
  if (Test-Path $pythonExe) {
      $installedVersion = (Get-Item -Path $pythonExe -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
  }
  if ($installedVersion -eq "$version") {
      Write-Output "Detected"
      exit 0
  }
  Write-Output "Not Detected"
  exit 1
```

## Testing Your Recipe

Test locally with the recipe harness before Yardstick touches Intune. It validates the schema, downloads and packages the app, then installs, detects and uninstalls it on the local machine, without contacting Graph. See [Tests/RecipeHarness/README.md](../Tests/RecipeHarness/README.md).

```powershell
.\Tests\RecipeHarness\Test-RecipeSchema.ps1 -Id yourappname
.\Tests\RecipeHarness\Invoke-RecipeInstallTest.ps1 -Id yourappname -WhatIf -NoElevate
```

Once the harness passes, run it through Yardstick. These runs upload to your tenant:

1. **Test the download and version detection:**
   ```powershell
   .\Yardstick.ps1 -ApplicationId YourAppName -NoEmail
   ```

2. **Test with force flag to recreate existing version:**
   ```powershell
   .\Yardstick.ps1 -ApplicationId YourAppName -Force -NoEmail
   ```

3. **Test repair functionality:**
   ```powershell
   .\Yardstick.ps1 -ApplicationId YourAppName -Repair -NoEmail
   ```

4. **Verify detection rules work correctly in Intune after deployment**

A recipe can only be merged into `main` with evidence that it passed a live install
test in Yardstick Development Studio with exactly the contents being merged. See
[Recipe evidence](RecipeEvidence.md).

## Common Pitfalls

1. **Setting `$version` in `downloadScript`** - Version validation runs *before* `downloadScript`. Always set `$version` in `preDownloadScript` or the YAML `version` field.
2. **Incorrect file detection version format** - Ensure it matches the actual file properties. Use `[VersionPro]::new($version).ToString(4)` to pad to 4-part format when needed.
3. **Missing icon files** - Icons must exist in `Icons/` folder with the exact name referenced in `iconFile`. A missing icon no longer fails the run (the app is uploaded without one, a warning is logged and the admin email flags it), but you should still add it: a .png or .jpg of up to 512x512 and 750KB. `.\Test-YardstickSetup.ps1` lists every recipe whose icon is absent.
4. **Hardcoded paths** - Use `<filename>`, `<version>`, and `<productcode>` placeholders instead of hardcoding values in install/uninstall scripts.
5. **Inconsistent casing in YAML keys** - Use the exact casing from this guide (e.g., `urlRedirects` not `urlredirects`, `fileDetectionMethod` not `filedetectionmethod`). Yardstick reads recipe fields out of a PowerShell hashtable, so a miscased key usually still resolves - but the schema validator warns about every casing mismatch, and the warning is there because the next reader cannot tell a typo from a working field.
6. **Assuming `$fileDetectionVersion` is required** - It defaults to `$version` when not set. Only set it explicitly when the file version format differs from the application version.
7. **Wrong detection type** - MSI packages should use `detectionType: msi` unless you need custom detection logic. MSI detection automatically extracts the ProductCode.
8. **Unreplaced placeholders** - If any `<filename>`, `<version>`, or `<productcode>` placeholders remain in scripts after processing, the recipe will fail. Ensure the corresponding variables are set.

## Advanced Topics

### Recipe Inheritance

See the [Recipe Inheritance](#recipe-inheritance) section above. This pattern is commonly used for products where an architecture-specific (i.e. arm64) variant inherits from the base recipe and overrides only `id`, `displayName`, `preDownloadScript`, etc.

### Version Normalization

Some vendors use inconsistent version formats. Normalize in `preDownloadScript`:

```yaml
preDownloadScript: |
  $version = "24.08"
  # Convert to 4-part version for file detection
  $fileDetectionVersion = [VersionPro]::new($version).ToString(4)
```

### Custom Download Authentication

For applications requiring authentication, use `downloadScript`:

```yaml
downloadScript: |
  $headers = @{ Authorization = "Bearer $token" }
  Invoke-WebRequest -Uri $url -Headers $headers -OutFile "$BuildSpace\$id\$version\$fileName"
```

### Selenium-Based Downloads

For complex download scenarios (JavaScript-heavy pages, multi-step auth), see `Recipes/keepass.yaml` for the Selenium pattern. Automation shared by several recipes belongs in a helper under `Modules/Custom`.

## Getting Help

- Review existing recipes in `Recipes/` folder for examples
- Check templates in `Templates/` folder
- Review Copilot instructions in `.github/copilot-instructions.md`
