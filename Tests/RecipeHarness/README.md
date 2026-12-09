# Yardstick Recipe Test Harness

PowerShell harnesses for validating Yardstick recipe YAML from schema checks through local installation, detection, uninstallation, and residue testing.

The harness lives in the Yardstick folder, and every path below is relative to it:

- Harness source: `Tests\RecipeHarness`
- Development recipes: `Recipes\Development`
- Icons: `Icons`
- Runtime/support code: project root
- Generated evidence: `Artifacts\RecipeHarness`
- Machine-local preferences: `Local\preferences.yaml`

Defaults are resolved from `Yardstick.Project.psd1`. Every path can still be overridden through parameters.

## Requirements

- Windows PowerShell or PowerShell 7.
- `powershell-yaml` version 0.4.12 or newer.
- `BitsTransfer`.
- The project runtime with `Modules\YardstickSupport.psm1`.

The install harness runs real installers on the local machine. Use a disposable Windows VM when possible.

## Quick Start

```powershell
$project = 'C:\Path\To\Yardstick'
$harness = "$project\Tests\RecipeHarness"
$recipe = "$project\Recipes\Development\obsidian.yaml"

# Schema and icon validation only
& "$harness\Test-RecipeSchema.ps1" -RecipePath $recipe

# Schema, scripts, download, signature, hash, and installer metadata
& "$harness\Invoke-RecipeLab.ps1" -RecipePath $recipe -Stage Download

# Package locally as .intunewin; no Graph or Intune upload
& "$harness\Invoke-RecipeLab.ps1" -RecipePath $recipe -Stage Package

# Full preparation and detection preview without install/uninstall commands or UAC
& "$harness\Invoke-RecipeInstallTest.ps1" -RecipePath $recipe `
    -WhatIf -NoElevate -DiscardInstaller

# User-authorized live install/detect/uninstall/residue cycle
& "$harness\Invoke-RecipeInstallTest.ps1" -RecipePath $recipe -DiscardInstaller
```

## Common Parameters

- `-Id <id>` selects `<RecipesPath>\<id>.yaml`.
- `-RecipePath <path>` tests explicit recipe paths and accepts arrays in the install harness.
- `-YardstickDevPath <path>` overrides the runtime root.
- `-RecipesPath <path>` overrides the recipe directory.
- `-IconsPath <path>` overrides the icon directory.
- `-ArtifactsPath <path>` overrides the evidence directory.

`Invoke-RecipeInstallTest.ps1` also supports:

- `-All` to test every YAML file in `-RecipesPath`.
- `-IncludeReinstall` to run a second installation before uninstalling.
- `-SkipUninstall` for one-off debugging; this leaves software installed.
- `-DiscardInstaller` to remove payloads while retaining logs, hashes, and results.
- `-Force` to continue when detection already passes before installation.
- `-NoElevate` to skip system-context recipes instead of launching an elevated child.

Manual-download recipes read `SoftwareDropbox` from `Local\preferences.yaml`. The harness copies staged media into its artifact directory and never archives, moves, or modifies the dropbox source. It prints the media's size and copy progress as it goes. When one of the recipe's five most recent earlier runs holds an identical copy (same relative paths, sizes and last-write times, so one a `postDownloadScript` did not change), `Invoke-RecipeLab.ps1` hard-links those files instead of copying them again, so a Package run after a Download takes seconds instead of re-copying gigabytes. The run's `summary.json` records which happened under `StagedMedia`.

## Shared icons and overrides

When `syncSharedContent` is on in `Local\preferences.yaml`, `Invoke-RecipeLab.ps1`, `Test-RecipeSchema.ps1` and `Invoke-RecipeInstallTest.ps1` sync the `Icons` folder and `Local\recipeOverrides.yaml` with `SharedIcons` and `SharedRecipeOverrides` before they start, in both directions, just as a Yardstick run does. An icon you add while developing a recipe therefore reaches the shared folder, and other machines' icons and overrides reach you. A share that cannot be reached, or a malformed file, only produces a warning; the harness carries on. Pass `-NoSync` to `Test-RecipeSchema.ps1` to skip it. See [Shared overrides](../../Docs/WritingRecipes.md#shared-overrides).

A [development-only instance](../../Docs/Installation.md#development-only-instances) (`.\Install-Yardstick.ps1 -DevelopmentOnly`) sets up a computer for the harness alone, with no Intune app registration.

## Output

Download/package runs write to:

```text
Artifacts\RecipeHarness\<id>\<timestamp>\
```

Install-test runs write to:

```text
Artifacts\RecipeHarness\_install-tests\<timestamp>\
```

Each install-test run includes `summary.md`, `summary.json`, `harness.transcript.log`, and per-recipe `result.json`, command files, detection scripts, and raw stdout/stderr logs. The install harness exits `1` when any recipe fails.

Yardstick Development Studio copies the phases from `summary.json` into the recipe's evidence file, `Tests/RecipeEvidence/<id>.json`, which a pull request needs before the recipe can be merged. `Test-RecipeEvidence.ps1 -BaseRef origin/main` runs that check locally. See [Docs/RecipeEvidence.md](../../Docs/RecipeEvidence.md).

## Safety Notes

- The harness never contacts Graph or Intune.
- `Invoke-RecipeInstallTest.ps1` does install and uninstall applications locally.
- Start live tests unelevated. System-context recipes are delegated to one elevated child.
- Batch system-context recipe paths in one invocation to minimize UAC prompts.
- `-WhatIf` still performs schema, download, extraction, metadata, signature, and pre-detection checks; it suppresses only install and uninstall commands.
- Avoid `-Force` unless the user explicitly accepts touching a pre-existing installation.
- Never start a live batch while another installer or harness child is active. MSI exit `1618` is an environmental collision.
- Investigate MSI exit `1603` with verbose logs and MSI database conditions instead of guessing.

## Bot Checklist

1. Read `Docs\WritingRecipes.md`.
2. Confirm each recipe and icon exists.
3. Run schema validation for every changed recipe.
4. Batch `-WhatIf -NoElevate` checks.
5. Ensure no unrelated installer is active before a user-authorized live batch.
6. Batch system-context live tests to minimize UAC prompts.
7. Read `summary.md`, `summary.json`, and each `result.json`.
8. Call a recipe fully validated only after install, detection, uninstall, post-uninstall detection, and residue phases pass—or state the exact limitation.
