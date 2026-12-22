# Changelog

All notable changes to Yardstick are recorded here. Versions follow
[Semantic Versioning](https://semver.org/).

## [Unreleased]

### Added

- **Yardstick can sign in with a certificate instead of a client secret.**
  `.\Set-YardstickCredential.ps1 -CertificateThumbprint <thumbprint>` stores the
  thumbprint of a certificate whose public key is uploaded to the app registration.
  Yardstick then signs a short-lived client assertion with the certificate's private
  key, found in `Cert:\CurrentUser\My` or `Cert:\LocalMachine\My`, so no secret is
  stored and the key can be non-exportable. A missing or unusable certificate stops
  the run before any packaging. Expiry warnings and the expiry email use the
  certificate's expiry date. `Test-YardstickSetup.ps1` checks that the certificate
  is present and that its private key can be used. Stored client secrets keep
  working unchanged. See [Certificate credentials](Docs/CertificateAuth.md).

- **Recipes can declare the build tools they need.** `buildTools: [7zip]` makes
  Yardstick get 7-Zip before the recipe contacts the vendor, and
  `Get-YardstickBuildTool 7zip -ToolsPath $Tools` returns its path. A machine
  without 7-Zip gets a pinned copy of 7-Zip 26.06 from the developer's GitHub
  releases, checked against SHA-256 values pinned in Yardstick and unpacked into
  `Tools\7-Zip\26.06`; nothing is installed. If the tool can't be had, the recipe
  fails at the new **Build Tools** stage with a `Build machine:` message instead of
  partway through its scripts. The recipe test harness does the same.
  `Install-Yardstick.ps1 -Step Prerequisites` downloads the tools the recipes
  declare, and `Test-YardstickSetup.ps1` reports them.

- **Local override deletions can reach the shared file.** With
  `syncOverrideDeletions: true` (and `syncSharedContent` on), a field or entry
  deleted from `Local\recipeOverrides.yaml` is deleted from the
  `SharedRecipeOverrides` file at the next sync. A field changed on the share since
  the last sync is kept there with a warning; entries only the shared file has, and
  everything when the local file has gone missing or empty, are left alone, and so
  are deletions that would leave the shared file with no entries (other machines
  would take that for a mistake and stop syncing). The
  sync state (`recipeOverrides.shared.sync.json`) now records which fields the
  local file held, so deletions are written through from the second sync after
  upgrading. Off by default.

- **A normal run finishes an upload an earlier run left half-done.** When the run
  that uploaded a version failed before renaming the old version, moving its
  assignments and attaching supersedence, two published apps hold the same display
  name and every later run used to skip the version as already published - until
  someone ran `-Repair`. The next run that finds that same version upstream now
  runs the `-Repair` sweep for it, as long as the stranded app is unassigned or was
  created by Yardstick, and reports it (as **Updated** when the version reaches
  users for the first time). Anything else - a newer build someone uploaded by
  hand, or a version a lock rejects - is left alone with a warning. Turn it off
  with `autoHealInterruptedUploads: false`.
- **A circuit breaker for Intune outages.** After two version lookups in a row fail
  with a timeout, 408, 429 or 5xx, recipes are failed at once ("Not checked ...
  nothing was changed in Intune") instead of each spending about 3.5 minutes on
  retries - which would turn a full Intune outage into a run of many hours. Every
  10 minutes one single-attempt exact-name lookup checks whether Intune is back,
  and the next run picks up whatever was skipped. The check comes after the
  dropbox and `minRunInterval` checks and before the run is recorded, so a recipe
  that was not due is still skipped, and a throttled vendor's interval is not
  used up. The end of the run says how many times the breaker opened.
- **New failure stages separate "Intune changed" from "nothing changed".**
  **Intune Lookup** means Intune did not answer and nothing was changed.
  **Post-Upload Maintenance** means the new version is in Intune but its
  follow-up did not finish; the message names the `-Repair` command. **Duplicate
  Versions** means two published apps share the app's name and version (ActiLife
  7.3.3, for one), which a person has to resolve. Log replay files old orphan
  lines under Post-Upload Maintenance and shows `incomplete: ...` and `finished an
  interrupted upload` in the details.

### Fixed

- **An older version kept for its dependents no longer shares a name with
  another one.** After an upload, the kept older versions are renamed (N-1),
  (N-2) and so on, and the rest are deleted. A version due for deletion that
  survived (a dependent app still targets it, the delete failed, the run used
  `-NoDelete`, or it tied another older app at the same version) kept the label
  it had before, so on 2026-12-22 Visual Studio Code and Zotero each ended up
  with two (N-1) apps. Survivors are now numbered on from the kept versions, and
  the version lookup reads past (N-10) for as long as numbered versions exist.

- **A recipe with `urlRedirects: true` no longer contacts the vendor before it is
  due.** The redirects were followed while the recipe's settings were read, before
  the `minRunInterval` check, the Intune check and the build tools, so a recipe
  skipped for its interval still asked the vendor's site, and a redirect that
  failed was reported under General Processing. They are now followed just before
  the pre-download script, after the run is recorded, and a failure is reported
  under Download.

- **Getting IntuneWinAppUtil.exe works on PowerShell 7.0 to 7.3.** The download
  passed `-OperationTimeoutSeconds`, which only exists from PowerShell 7.4, so on
  an older supported version it failed before making any request. It is now
  passed only on 7.4 and later.

- **Pointing `SharedRecipeOverrides` at another file no longer mixes up the two.**
  The sync state and the synced copy kept describing the old shared file, so the
  first sync with the new one could remove local fields that the new file simply
  lacked, or refuse to sync with a new file that was empty. That first sync now
  starts afresh and warns: nothing is removed or deleted in either file, and a
  field that differs between the local and the new shared file is reported as a
  conflict.
- **A local overrides file can be emptied by sync.** When the shared file no
  longer held any of the local file's entries, writing the empty local file failed
  and every run warned "Could not bring ... shared change(s)". The entries are now
  removed.
- **Intune lookups no longer time out while Intune is slow.** Each lookup asked
  Intune for every app whose name *contains* the recipe's name (and, when none
  did, for the whole app list in one request). Intune answers both by reading its
  whole catalog of about 1,100 apps, and on 2026-11-23 those reads ran past
  Graph's 30-second limit: 8 recipes failed at **Intune Lookup** after about 3.5
  minutes of retries each, and calibre was left uploaded but unassigned.
  Yardstick now asks for each name in the app's family exactly - the display
  name, `<name> (N-1)`, `(N-2)`, ... and `Ω DETECT - <name>` - which Intune
  answers in about a second even when degraded. When the app holding the display
  name already has the version being checked, that one request settles it. The
  full list is read, in pages of 100, only when no app holds the display name, to
  find an app whose name Intune capitalises differently before treating the app as
  new; that case is logged as a warning.
- **An upload is finished from what the run already knows.** After uploading, the
  run looked the app's versions up by name again before moving assignments and
  supersedence. That lookup lags a new app by 30-50 seconds and is one more call
  that can time out: on 2026-11-23 it did, and calibre 9.19.0 was left with no
  assignments and no supersedence. Maintenance now starts from the versions read
  before the upload and the new app as the publish wait read it, re-reading each
  older version by id (one deleted in the meantime is left out). The 4- and
  5-second waits after each upload are gone.
- **`-Repair` reads an app's versions once.** The renames it makes are carried
  in memory into the version check and the sweep, instead of looking the app up
  again right after renaming it.
- **Supersedence is never left half-changed.** Targets are now resolved before any
  old link is removed; a target deleted in the meantime is skipped, and if none
  resolve the existing links are left alone. Before, a failure after the old links
  were removed left the older versions with no supersedence at all.
- **A step that fails during maintenance no longer stops the rest**, and the
  report shows it: the app is listed with `incomplete: <steps>` and the log names
  the `-Repair` command that finishes it. Reading an old version's assignments and
  adding the default groups used to abort maintenance part-way.
- **Pinning a new detection anchor no longer looks the anchor up by name**, which
  could lag the rename and number the anchor back to (N-x).
- **A manual drop stays in the dropbox until its upload is fully maintained**, so
  a run that fails after the upload reaches the version check again next time.
- **An unpublished app is never made the current version or numbered ahead of a
  real one** by `-Repair` or a sweep; it is reported so it can be deleted.
- **Two older versions at the same version are never deleted by sort order.** Both
  are kept and a warning asks a person to choose.
- **App creation is not resent after a server error.** A 5xx or a timeout can come
  back after Intune created the app, so resending it made a duplicate. Each app
  Yardstick creates now carries `Created by Yardstick, upload <time> <id>` in its
  notes; when a create fails, the copy carrying that attempt's token is removed.
- **A finished upload is kept when only the final read-back fails.** That read
  sat inside the error handler that deletes an incomplete app.
- A lookup now reads past one missing `(N-k)` name and stops after two in a row,
  so a version numbered after a gap is still found.
- **Failure messages show the HTTP status and a readable server answer.** A
  failed web request was reported as just its response body, so a vendor's HTML
  outage page (hxd on 2026-11-23: mh-nexus.de answering 502) appeared as an empty
  message. The report now leads with the status line, followed by the page text
  with tags stripped, on one line of bounded length.
- **A vendor answering 502, 503, 504 or 408 is retried** in the pre-download
  stage after 5 and 15 seconds, like a dropped connection already was. Other HTTP
  errors still fail at once.
- **Uploads wait out Azure's signature propagation for about 45 seconds**
  (five replays) instead of 9, without using up the block's retry budget, and
  the expected first rejection is logged at Detail instead of as a warning.
  Azure documents up to 30 seconds for a stored access policy to take effect;
  on 2026-11-23 one block needed both of the two replays it had.
- **Graph retries are logged.** A retried Graph request writes the status, how long
  the attempt took, the attempt number, and the `request-id` / `client-request-id`
  pair Microsoft support asks for (the first retry at Detail, later ones and giving
  up as warnings). Before, retries were silent: on 2026-11-23 about 58 minutes of
  retried 504s looked like slow lookups. The run ends with a
  `Graph: N request(s); N retried (N s waiting); N gave up.` line.
- **An expiring token is refreshed between retries**, not only when a request
  starts, and a 401 triggers one forced refresh.
- **A Retry-After over 120 seconds is capped at 120**, so a single request cannot
  stall the run for as long as Graph asks.
- **A DELETE retried after a timeout no longer fails when the first attempt
  already worked** (the retry's 404 counts as done).
- Graph requests time out after 60 seconds instead of 120; Graph's own gateway
  gives up at about 30.
- **Log replay reports Intune lookup failures as Intune Lookup.**
  `Send-YardstickLogReport.ps1` labelled them "Version Validation".

### Changed

- An upload whose follow-up fails is reported at the new **Post-Upload
  Maintenance** stage instead of **Intune Lookup**. Anything filtering the report
  on "Intune Lookup" should include it.
- Failure stages are logged once; the duplicate `ERROR:` line before an Intune
  failure is gone.
- A recipe's `displayName` must match the Intune app name exactly, including
  capitalisation. All shipped recipes already do. A mismatch still works (it is
  found through the full list and logged as a warning), but costs a full-list read
  on every run until the recipe or the app is renamed.
- `Get-YardstickWin32App -DisplayName` (and `Remove-YardstickWin32AppAssignment
  -DisplayName`) now match the exact name instead of every name containing it.

## [1.2.0] - 2026-11-20

### Added

- **Workload identity federation.** In a CI/CD pipeline, Yardstick can sign in to
  Microsoft Graph with the pipeline's short-lived ID token instead of a client
  secret, so no secret is stored anywhere. Set `YARDSTICK_TENANT_ID` and
  `YARDSTICK_CLIENT_ID`, and the ID token comes from:
  - **GitHub Actions**, when the job has `id-token: write`;
  - **Azure DevOps**, through the workload identity federation service connection
    named by `YARDSTICK_SERVICE_CONNECTION_ID`;
  - **a file** named by `YARDSTICK_FEDERATED_TOKEN_FILE`, for any other platform.

  A fresh ID token is used for every Graph token, so long runs keep going. Once any
  of these variables is set, a missing or wrong one stops the run; Yardstick never
  falls back to a stored secret. Credential Manager, the secret-expiry check and its
  email are skipped, and `Test-YardstickSetup.ps1` checks the federated sign-in
  instead. See [Workload identity federation](Docs/FederatedIdentity.md).

- **Packager diagnostics.** A failed `.intunewin` build now reports the decoded exit code
  (for example `0x80070005: Access is denied`) and the packager's own error lines instead of
  a bare number. Each run also keeps the packager output and launch context (session, TEMP,
  tool hash, launch mode) in `PackagerLogs\<id>.log` beside `YLog.log`, and leftover
  `%TEMP%\<guid>\IntuneWinPackage` folders from failed runs are removed automatically.

- **Company Portal categories and featured apps.** Two optional recipe fields,
  usually set in `Local\recipeOverrides.yaml`:
  - **`categories`** links each new app version to existing Intune app categories,
    matched by name without regard to case. An unknown name fails the upload before
    anything is created.
  - **`featured: true`** shows the app as featured in Company Portal. It is set on
    every new version, so featuring an app by hand no longer has to be redone after
    each update.

  `Test-RecipeSchema` checks that `categories` is a list of names and `featured` an
  unquoted boolean. See [Deployment Configuration](Docs/WritingRecipes.md#deployment-configuration).

- **Recipe evidence check.** A recipe can only be merged into `main` with proof that
  it passed a live install test with exactly the contents being merged. Yardstick
  Development Studio commits that proof as `Tests/RecipeEvidence/<id>.json`, and
  the new **Recipe evidence** pull request check
  (`Tests/RecipeHarness/Test-RecipeEvidence.ps1`) requires it for every added,
  changed or renamed recipe, along with a passing `Test-RecipeSchema.ps1`.
  - The `evidence-waived` label turns evidence failures into warnings for recipes
    that can't be live-tested on a build machine. Schema failures still fail.
  - `Test-RecipeSchema.ps1` has a new `-SkipIconCheck` switch for checkouts
    without icons.

  See [Recipe evidence](Docs/RecipeEvidence.md).

- **Recipe repositories and sync.** With the new `syncRecipes: true` preference,
  every run brings its recipes up to date from GitHub before it reads any.
  - **`recipeRepository`** (default `jeffpearson1/Yardstick@main`) is synced into
    `Recipes`.
    - Replaced and removed files are backed up to `Artifacts\RecipeSyncBackups`.
    - A recipe edited here after it was synced is kept, with a warning.
  - **`additionalRecipeRepositories`** links more repositories. Each is mirrored into
    `Local\RecipeRepos` and searched after `Recipes`, so a recipe in `Recipes` wins on
    a duplicate id.
  - **Only changed files are downloaded,** through the GitHub API, so the stored
    token reaches private repositories.
  - **`requireRecipeEvidence: true`** only takes recipes whose
    [evidence](Docs/RecipeEvidence.md) proves they passed a live test with exactly
    those contents.
  - **`Test-YardstickSetup.ps1`** reports when each repository was last synced.

  See [Recipe repositories](Docs/Installation.md#recipe-repositories).

- **Recipe variants: more than one app from a recipe.** An entry in
  `Local\recipeOverrides.yaml` that sets `variantOf: <recipe id>` builds a second app
  from that recipe, such as a lab Zoom next to the standard one. The variant starts
  from the recipe with the recipe's own overrides applied, and its entry is layered
  on top, so it only sets what differs; it needs a `displayName` of its own. `-All`
  runs each variant straight after its recipe, and `-ApplicationId`, recipe groups
  and `Migrate-ToSupersedenceModel.ps1` take its id. `Test-YardstickSetup.ps1` lists
  the variants and warns about any that cannot be built. This replaces the old
  gitignored `Recipes\<recipe>.common.yaml` copies. See
  [Variants](Docs/WritingRecipes.md#variants-more-than-one-app-from-a-recipe).

- **Authenticated GitHub API.** Store a read-only fine-grained GitHub token with
  `.\Set-YardstickCredential.ps1 -GitHub` (kept in Credential Manager as
  `Yardstick:GitHub`) to raise GitHub's limit from 60 to 5,000 API calls an hour.
  Every `api.github.com` call, from `GithubDownloader` and from recipes, now goes
  through the new `Invoke-YardstickGitHubApi`, which:
  - sends the token to `api.github.com` only, and identifies Yardstick to GitHub;
  - carries on anonymously if GitHub rejects the token, and warns when the token
    is within 14 days of expiring.

  Each run logs the calls left, `Test-YardstickSetup.ps1` checks the token, and
  `Test-RecipeSchema` warns about scripts that call the API directly. The 23 recipes
  that did are switched over.

- **Yardstick waits as long as GitHub asks.** When GitHub throttles a call, Yardstick
  makes no more calls to GitHub (the API, `raw.githubusercontent.com` or a release
  download), from any recipe, until the wait GitHub asked for has passed: the
  `Retry-After` time, the reset time once the rate limit is used up, or otherwise a
  minute, doubling each time GitHub throttles again within 15 minutes of the last wait
  ending. The log records GitHub's explanation and request ID.
  - A recipe that needs GitHub during the wait is set aside, the run carries on with
    the others, and the recipe runs again at the end once the wait has passed. A
    recipe is set aside at most three times, and a run waits for GitHub for at most
    75 minutes in all. The email report shows each recipe once.
  - The recipe harness waits in place instead, for up to five minutes at a time.
  - The new `Invoke-YardstickGitHubRaw` reads `raw.githubusercontent.com` under the
    same rules, without the token. The capcut, djiterra, kindle and snagit recipes,
    which read winget-pkgs manifests there, use it, and `Test-RecipeSchema` warns
    about scripts that read the host directly.

- **Development-only instances.** `.\Install-Yardstick.ps1 -DevelopmentOnly` (or
  answering yes to *Is this a development-only computer?*) sets `developmentOnly: true`
  and sets up a computer for writing and testing recipes with the recipe harness. It
  never signs in to Intune or Graph: the installer skips the `AppRegistration`,
  `IntuneDefaults`, `Email` and `ScheduledTask` steps, `Test-YardstickSetup.ps1` skips
  the matching checks, and `Yardstick.ps1` refuses to run. It can still sync the shared
  icons and recipe overrides.
- **Shared folders in the installer.** The `Preferences` step asks whether to sync
  icons and recipe overrides with a shared folder, and for both locations
  (`-SharedIcons`, `-SharedRecipeOverrides`; a folder, or any path without a `.yaml`
  or `.yml` extension, means the `recipeOverrides.yaml` in it, even if the folder
  doesn't exist yet). A mapped drive letter (`Z:\` or `Z:/`) is stored as the share it maps to, since
  the scheduled task doesn't see drive mappings. Relative and `%VARIABLE%` paths are
  resolved against the Yardstick folder, as a run resolves them, and stored as given.
  Passing the locations already set, in any of those forms or written another way
  (a trailing separator, forward slashes, `..` segments, `\\server\share` with or
  without a trailing `\`), doesn't turn `syncSharedContent` back on after it was
  turned off.
- **`-SoftwareDropbox` in the installer**, which also works for development-only
  instances and with `-NonInteractive`, so the recipe harness can test
  `manualDownload` recipes there. `''` clears it. `Invoke-RecipeInstallTest.ps1` now
  resolves `SoftwareDropbox` as a run does, so relative and `%VARIABLE%` paths work.
  The optional-folder prompts (`Backup`, `SoftwareDropbox`, `SoftwareArchive`) follow
  the same rules: a mapped drive is stored as its share, and a relative or
  `%VARIABLE%` path is kept as written.
- **The installer can be driven by another program.** For the Yardstick Development
  Studio's setup wizard, which runs it without a console:
  - `-InstallOptionalModule` installs the named optional modules (Selenium,
    TUN.CredentialManager, Pester) without asking, and `-SetExecutionPolicy` sets
    RemoteSigned for the current user when the policy blocks Yardstick's scripts.
    Both work with `-NonInteractive`, which on its own still answers no.
  - `-ResultPath` writes the outcome of every step, and every status line, to a JSON
    file, even when a step fails.
  - `-Status` reports the state of setup as JSON without changing anything, before
    or after setup has run. It includes `preferences.softwareDropbox`.

  See [Running the installer from another program](Docs/Installation.md#running-the-installer-from-another-program).

### Changed

- **A run in which any application failed exits with code 40.** Each app's failure
  is still caught so the rest of the run carries on, but the run used to exit 0, so
  a scheduled task or pipeline showed it as a success. In Azure DevOps and GitHub
  Actions each failed application is also listed as an error in the run summary, and
  `Invoke-Yardstick` throws saying the run finished with failed applications.

- **Runs flag recipe overrides that match no recipe, and log scope tags.** An
  override keyed by anything but a recipe's file name (for example `gitforwindows`
  for `Git.yaml`) is never applied, so the app uploads with `defaultScopeTags`. Each
  run now warns about such entries at the start, as `Test-YardstickSetup.ps1`
  already did, and YLog records the scope tags of every upload and where they came
  from (recipe, recipe overrides or `defaultScopeTags`).

- **Shared icons and recipe overrides sync in both directions.** Icons and override
  fields added or changed on this machine are now written to the share, as well as
  taken from it, and the recipe harness scripts (`Invoke-RecipeLab.ps1`,
  `Test-RecipeSchema.ps1`, `Invoke-RecipeInstallTest.ps1`) sync too.
  - Icons: the newer copy wins; each icon is checked to be a complete PNG or JPEG
    before it is copied; nothing is deleted.
  - Overrides: merged field by field against the value at the last sync (kept in
    `Local\recipeOverrides.shared.sync.json`). A field changed on both sides is
    reported as a conflict and the local value applies; a local deletion is never
    pushed. Entries are added to the shared file in place, keeping its comments and
    order.
  - Nothing is written unless both files parse, every write is read back, and the
    shared file is changed under a lock, only if no one else changed it meanwhile,
    keeping `recipeOverrides.yaml.bak`. A share that is unreachable, malformed, or
    suddenly empty is left alone and the run carries on with the last synced copy.
  - Recipe ids or fields that differ only in case are now reported as malformed rather
    than one silently replacing the other.
  - **Before upgrading,** check `Local\recipeOverrides.yaml` on every machine that
    syncs. Every value in it that differs from the shared file is now written to the
    share (or reported as a conflict), so an old full copy of the shared file would
    replace newer shared values with out-of-date ones. Delete such a copy, and remove
    any value that should not reach every machine.
- A missing `SharedRecipeOverrides` file in a reachable folder is no longer a warning;
  the first sync creates it. A `SharedRecipeOverrides` folder means the
  `recipeOverrides.yaml` file in it, with a warning from `Test-YardstickSetup.ps1`.
  Setup used to store a folder that didn't exist yet, or wasn't reachable, as the
  file, and every sync then failed. Such settings now work, and the next
  `.\Install-Yardstick.ps1 -NonInteractive` run corrects them.
- **Custom schedule days.** The installer's `ScheduledTask` step offers Every day,
  Weekdays (Monday to Friday) or Custom, which asks which days to run
  (`-TaskSchedule Daily|Weekdays|Custom`, `-TaskDays`). `-TaskSchedule MondayToFriday`
  and `MondayToThursday` from 1.1.0 still work. `Register-YardstickScheduledTask` takes
  `-DaysOfWeek` instead of `-Schedule`.
- **`versionLock` matches whole numbers.** A lock no longer matches a version whose
  number merely starts with the locked one: `3.1` now matches `3.1.4` but not `3.12.0`,
  and `8` no longer matches `80.1`. No committed recipe uses `versionLock`; check any
  lock in `Local\recipeOverrides.yaml` that relied on the old prefix matching.
- `tableaudesktop` is in the `NoGitHub` recipe group; it does not use GitHub.
- **A stuck recipe no longer ends the run.** When a recipe stage makes no progress for
  `recipeStageTimeoutMinutes`, the watchdog now abandons that recipe and moves on to
  the next. It interrupts whatever the stage is waiting on (a download, a sleep, a
  process), the recipe is recorded as failed with "Abandoned after N minutes without
  progress in stage ...", and the email report lists it with the other failures.
  Before, the watchdog ended the whole run, so every recipe after the stuck one was
  skipped. A few calls cannot be interrupted, such as `Start-Process -Wait` or a native
  call that blocks. If the stage still has not moved five minutes after the
  interrupt, the watchdog ends the run as before.
- **Recipes download with `Invoke-YardstickBitsDownload`.** The 13 recipes that called
  `Start-BitsTransfer` themselves (endnote, grammarly, ltspice, marcedit, mobaxterm,
  nvivo, postshot, the three Vernier apps, both Visual C++ redistributables and
  winscp) now use the helper. It gives up on a transfer that moves no data and tells
  the watchdog when a slow download is still moving. The helper takes `-Dynamic`,
  uses `bitsStallTimeoutMinutes` when a recipe calls it, and `Test-RecipeSchema` warns
  about a synchronous `Start-BitsTransfer` in a recipe script.

### Fixed

- **Recipe lab Package stage.** `Invoke-RecipeLab.ps1 -Stage Package` now packages with
  Yardstick's own packager. The IntuneWin32App module launched the tool through
  `ShellExecute`, which fails with Access denied in some sessions even though packaging
  works. It also writes `summary.json` and `packager.log` into the run folder.

- **An Intune lookup failure fails one recipe instead of ending the run.** When
  Graph timed out (504) reading an app's versions, Yardstick exited, and every recipe
  after it was skipped with no summary. The recipe is now reported as failed at the
  new **Intune Lookup** stage and the run carries on. If the lookup fails right after
  an upload, the message names the new app and says to run
  `.\Yardstick.ps1 -AppId <id> -Repair` to move its assignments and supersedence.
- **App lookups ask Intune only for the app being processed.** Each lookup
  downloaded every Win32 app in the tenant (about 3 MB for ~1000 apps) and filtered
  it locally, which made 504 timeouts likely when Intune was slow. Graph now filters
  by name. Because that filter is case-sensitive, a lookup that finds nothing checks
  the full list before treating the app as new. The extra retry loop around the
  lookup is gone too: Graph requests already retry timeouts, and the two layers
  together turned one timeout into as many as 18 slow requests.
- **Moved group assignments are removed from the old version again.** Removing a migrated group
  assignment from the previous version failed whenever that app also had an All
  Devices or All Users assignment, leaving the group assigned to both versions.
- **Filtered All Devices and All Users assignments move to the new version.** They were
  left on the old version, which was then kept, because filters once could not be
  copied. The filter now goes with them.
- **Assignments keep their Delivery Optimization priority and restart settings** when
  they move to a new version; they were reset to the defaults.
- The installer's execution policy check no longer passes just because the installer
  was started with `pwsh -ExecutionPolicy Bypass`. It now checks the policy a normal
  window gets, so a CurrentUser or LocalMachine policy that blocks Yardstick's
  scripts is found, and it says when Group Policy sets the policy. Setting
  RemoteSigned from such a session is no longer reported as failed.
- The installer accepts paths in quotes, as Explorer's *Copy as path* produces, for
  every folder and file it asks for, and preferences paths written in quotes resolve
  correctly.
- A failed Intune upload is now retried properly. The retry used to add a second
  content version to the same app, which Intune refuses until the first is committed,
  so it always failed. It now removes the half-made app, waits a minute, and starts
  again with a new one. The retry also covers Intune failing or timing out the final
  commit, which happens when Azure storage is busy.
- FTK Imager: reads the version from Exterro's new download file name
  (`Exterro_FTK_Imager_8.3.1.6.zip`).
- A web download in a recipe that stops partway now fails after
  `webRequestTimeoutSeconds` with nothing received, instead of holding the run until
  the stage watchdog. `-TimeoutSec` only covered the wait for the server to start
  answering, so a vendor host that sent half an installer and then went quiet on an
  open connection blocked the run with no limit. Yardstick now also sets
  `-OperationTimeoutSeconds`, which bounds the gap between reads, so a slow download
  that is still moving is never cut off.

### Removed

- `Get-YardstickIcon.ps1`, the icon picker, which no longer worked. Icon tooling is
  moving to the Yardstick dev studio; until then, add icons to the `Icons` folder by
  hand. `Test-YardstickSetup.ps1` still lists recipes whose icon is missing.

## [1.1.0] - 2026-10-26

### Added

- **Shared icons and recipe overrides.** With `syncSharedContent: true`, each run first
  copies new and changed icons from `SharedIcons` into the Icons folder (it never
  deletes any) and caches the `SharedRecipeOverrides` file in
  `Local\recipeOverrides.shared.yaml`. `Local\recipeOverrides.yaml` is layered on top,
  field by field, so a value set locally wins. If the share can't be reached, or the
  shared file is malformed, the run warns and uses the last copy it synced.
  `Test-YardstickSetup.ps1` reports the sync status.
- **`minRunInterval` recipe field.** Sets the minimum number of whole days between runs
  of a recipe, for vendor sites that throttle repeated requests. A run counts as soon as
  the recipe is about to contact the vendor, even if it then fails. A recipe run too
  soon is skipped like an up-to-date one, and `-Force` ignores the interval. Last-run
  times are kept per machine in `Local\recipeRunHistory.json`.
- PuTTY now runs at most once a week (`minRunInterval: 7`).
- **`Get-YardstickChromeUserAgent`** returns the user agent of the current stable
  Chrome, read once per run from Google's release feed (and estimated from the last
  known release if the feed can't be reached). Recipes for sites that only serve
  browsers should call it rather than paste in a browser string. See
  [Browser user agent](Docs/WritingRecipes.md#browser-user-agent).
- **Weekday schedules.** The installer's `ScheduledTask` step can run Yardstick every
  day, Monday to Friday, or Monday to Thursday (`-TaskSchedule`).

### Changed

- `Get-RedirectedUrl`, `Get-YardstickIcon.ps1` and the Articulate recipes present
  themselves as the current Chrome. Before, they sent fixed, years-old Chrome versions
  (PowerShell's built-in Chrome agent claims Chrome 7), which some sites, Dropbox
  among them, refuse.
- The README logo adapts to dark mode and is smaller.

### Fixed

- A scheduled task created with Microsoft Store PowerShell stopped working when the
  Store updated PowerShell, because it pointed into a folder named for the old version.
  The task now starts PowerShell through its app execution alias, which survives
  updates. `Test-YardstickSetup.ps1` reports a task whose `pwsh.exe` no longer exists,
  and the `ScheduledTask` step offers to replace it. If you use Store PowerShell, run
  `.\Install-Yardstick.ps1 -Step ScheduledTask` once to move an existing task over.

## [1.0.0] - 2026-10-21

The first versioned release. Earlier builds were unversioned (the module manifest said
`0.1.0`). Upgrading from one of them? Read
[Upgrading to 1.0](Docs/Installation.md#upgrading-to-10) first, then run
`.\Test-YardstickSetup.ps1`.

### Highlights

- **An importable PowerShell module.** `Yardstick.psd1` exports `Invoke-Yardstick`,
  `Install-Yardstick` and `Test-YardstickSetup`. `Yardstick.ps1` still runs Yardstick
  and calls `Invoke-Yardstick`.
- **A guided installer.** `Install-Yardstick.ps1` installs the dependencies, creates the
  Entra app registration and its Graph permissions, writes `Local\preferences.yaml`,
  sets up email and registers the scheduled task. `Test-YardstickSetup.ps1` checks an
  existing installation.
- **Native Microsoft Graph integration.** Packaging, upload, assignments, dependencies
  and supersedence go straight to Graph, so the IntuneWin32App module is no longer
  required. Packaging and blob uploads have timeouts.
- **Supersedence, auto-update and retention.** Each new version supersedes the older
  ones, turns on auto-update for available assignments, moves required assignments
  forward, and prunes versions beyond `numVersionsToKeep`. A pinned DETECT anchor
  version lets supersedence reach devices still running a much older release.
- **Maintenance sweeps.** `-Repair` reconciles naming, assignments, retention and
  supersedence for apps that have no new version.
- **Email reports** through Outlook or SMTP, with separate admin and general reports.
  The installer can stop Outlook's security prompts, and `Send-YardstickLogReport.ps1`
  rebuilds and sends a report from `YLog.log`.
- **250 recipes**, including the JetBrains IDEs.
- **Recipe features:**
  - inheritance with `base:`;
  - multiple detection rules;
  - a software dropbox for licensed media (`manualDownload`);
  - generated PowerShell install scripts that run 64-bit;
  - site values kept out of shared recipes in `Local\recipeOverrides.yaml`.
- **A local recipe test harness** under `Tests\RecipeHarness`. It checks the schema,
  downloads and packages the app, then installs, detects, uninstalls and checks for
  leftovers, without contacting Intune.
- **Promotion and housekeeping scripts:** `Publish-Yardstick.ps1` promotes a development
  folder to production, and `Sync-RecipeGroup.ps1` keeps a recipe group in step with
  its folder.

### Changed

- Recipes no longer carry scope tags or organization-specific values. Recipes that need
  your values ship with `<YOUR_...>` placeholders and fail at the Configuration stage
  until you set them in `Local\recipeOverrides.yaml`.
- `dependentApplicationBlacklist` is now `dependentApplicationBlocklist`. The old name
  still works, with a warning.
- The working folders moved to `Artifacts\BuildSpace`, `Artifacts\Packages` and
  `Artifacts\Temp`.
- `Publish-Yardstick.ps1` needs `-ProductionPath`, and leaves production's own
  `RecipeGroups.yaml` and `Yardstick.Project.psd1` alone.
- `postRunScript` runs for every recipe, including failed ones.
- Running `Yardstick.ps1` with no `-ApplicationId`, `-Group` or `-All` stops with an
  error instead of doing nothing.

### Removed

- `availableGroups` and `requiredGroups` have no effect, and a run warns about recipes
  that set them. Use `defaultDeploymentGroups` for available assignments; add required
  assignments in Intune.

[1.2.0]: https://github.com/jeffpearson1/Yardstick/releases/tag/v1.2.0
[1.1.0]: https://github.com/jeffpearson1/Yardstick/releases/tag/v1.1.0
[1.0.0]: https://github.com/jeffpearson1/Yardstick/releases/tag/v1.0.0
