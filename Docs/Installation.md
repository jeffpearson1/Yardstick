# Installing Yardstick

The quick version is in the [README](../README.md#getting-started): download Yardstick,
run `.\Install-Yardstick.ps1`, then run one recipe. This page explains what the
installer does, how to do each part by hand, and how to keep an installation healthy.

- [Requirements](#requirements)
- [What the installer does](#what-the-installer-does)
- [Microsoft Graph permissions](#microsoft-graph-permissions)
- [Creating the app registration yourself](#creating-the-app-registration-yourself)
- [Preferences](#preferences)
- [Email](#email)
- [Running on a schedule](#running-on-a-schedule)
- [Checking an installation](#checking-an-installation)
- [Upgrading](#upgrading)
- [Troubleshooting](#troubleshooting)


## Requirements

- Windows 10 or 11, or Windows Server 2019 or later.
- [PowerShell 7](https://aka.ms/powershell) (`pwsh`). Windows PowerShell 5.1 is not
  supported; the installer tells you how to get PowerShell 7 if you start it from 5.1.
- A normal PowerShell window, signed in as the account that will run Yardstick.
  Yardstick does not need administrator rights, and the installer refuses to start
  from a window opened with **Run as administrator** (see
  [Administrator rights](#administrator-rights)).
- The `powershell-yaml` module. The installer installs it for the current user.
- Enough free disk space in the Yardstick folder to download and package installers
  (a few GB covers most recipe sets).
- An Intune tenant, and for the first setup an account that can create app
  registrations and grant admin consent - Global Administrator or Privileged Role
  Administrator. If you don't have one, an administrator can
  [create the app registration](#creating-the-app-registration-yourself) for you.

Optional:

- `Selenium`, plus Firefox, for the few recipes that drive a browser. The recipes need
  Selenium 4.0.0-preview3 or later, which is only published as a prerelease; the
  installer installs it with prerelease versions allowed
  (`Install-PSResource Selenium -Prerelease`).
- `Pester` 5 or later, to run the unit tests in `Tests\Unit`. Windows includes Pester
  3.4, which is too old. The installer offers to install a current version alongside
  it; by hand, run `Install-PSResource Pester` or
  `Install-Module Pester -Scope CurrentUser -Force -SkipPublisherCheck`.
- `Microsoft.Graph.Authentication`. If it is installed, the installer signs you in
  through the browser; otherwise it uses a device code.


## What the installer does

```powershell
.\Install-Yardstick.ps1
```

The installer runs these steps in order. Each one checks what is already in place, so
it is safe to run again; it only asks about things that are missing or that you want
to change.

| Step | What it does |
|---|---|
| `Prerequisites` | Installs `powershell-yaml`, offers the optional modules, unblocks files from a zip download, checks that you can change every file in the Yardstick folder, checks the execution policy and downloads the Microsoft Win32 Content Prep Tool (`IntuneWinAppUtil.exe`). |
| `Preferences` | Creates `Local\preferences.yaml` from `Config\Preferences.example.yaml`, creates the working folders, and asks whether this is a [development-only](#development-only-instances) computer, for the app owner, the minimum Windows version, the [shared icon and recipe override](WritingRecipes.md#shared-overrides) locations and the optional Backup and SoftwareDropbox folders. Paths can be pasted with or without quotes, as Explorer's *Copy as path* adds them. |
| `AppRegistration` | Creates an Entra app registration called Yardstick, grants it the [Graph permissions](#microsoft-graph-permissions), creates a client secret and stores it in Windows Credential Manager. Or stores the details of an app you already have. |
| `IntuneDefaults` | Picks the scope tags for new apps and a test group that receives every new version as Available. |
| `Email` | Optional email report after each run, through Outlook or SMTP. |
| `ScheduledTask` | Optional scheduled task that runs every day, weekdays, or on a custom schedule. |
| `Verify` | Runs `Test-YardstickSetup.ps1`. |

Run a single step with `-Step`, for example to renew the client secret:

```powershell
.\Install-Yardstick.ps1 -Step AppRegistration
.\Install-Yardstick.ps1 -Step Email, ScheduledTask
```

`Get-Help .\Install-Yardstick.ps1 -Full` lists every parameter.

### Administrator rights

Run the installer as yourself, from a normal PowerShell window. Yardstick runs
without administrator rights, and a file created from an elevated window belongs to
the Administrators group: you can read it afterwards, but not change it, so later runs
fail to update their logs, working folders or preferences.

A few changes do need administrator rights:

- giving you back control of files in the Yardstick folder that an elevated session
  created (see [Troubleshooting](#troubleshooting))
- turning off Outlook's programmatic access warnings (`Email` step)
- creating the scheduled task, on computers that only let administrators create a task
  that runs while nobody is signed in (`ScheduledTask` step)

The installer collects these and makes them together at the end, before `Verify`, so
Windows asks for administrator rights once. A standard user enters an administrator's
name and password at that prompt. If you decline, the summary lists what was not done;
run the step again later.

There is one exception: if the installer cannot write to the Yardstick folder itself,
`Local` or `Tools`, the following steps would fail, so it asks straight away in the
`Prerequisites` step. A run that also needs one of the other changes then asks twice.

### Scripted installs

`-NonInteractive` never prompts. Values come from parameters, the existing preferences
file or the built-in defaults, and a step that is missing information is skipped
rather than failing:

```powershell
$secret = Read-Host -AsSecureString 'Client secret'
.\Install-Yardstick.ps1 -NonInteractive -UseExistingApp `
    -TenantId $tenantId -ClientId $clientId -ClientSecret $secret -ClientSecretExpiresOn 2027-10-01 `
    -Owner 'IT Services' -MinOSVersion W10_22H2 -TestGroup 'Intune App Testers' `
    -EmailMethod smtp -EmailRecipient it@example.com -EmailFrom yardstick@example.com -SmtpServer smtp.example.com -SmtpPort 587 -SmtpUseSsl
```

Creating a new app registration always needs an interactive sign-in, so scripted
installs use `-UseExistingApp`.

The `Prerequisites` step asks before it installs an optional module or changes the
execution policy, and `-NonInteractive` answers no. To say yes without a prompt:

- `-InstallOptionalModule Selenium, TUN.CredentialManager, Pester` installs the named
  modules, or updates them when they are too old. Modules you don't name are left
  alone. An unknown name fails the step; an install that fails is only a warning.
- `-SetExecutionPolicy` sets the policy to RemoteSigned for your account when it
  blocks Yardstick's scripts. A policy set by Group Policy is reported and left alone.

The execution policy check ignores the policy of the installer's own session, so a
blocking policy is found even when you start the installer with
`pwsh -ExecutionPolicy Bypass`.

### Running the installer from another program

A program that runs the installer without a console, such as the Yardstick
Development Studio, can read the outcome from a JSON file instead of the console
output:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File .\Install-Yardstick.ps1 -DevelopmentOnly -NonInteractive `
    -InstallOptionalModule Pester,Selenium -SetExecutionPolicy -ResultPath $env:TEMP\setup-result.json
```

With `pwsh -File`, pass several module names as one comma-separated argument
(`Pester,Selenium`, without spaces); `-File` does not split a list on its own.

`-ResultPath` is written when setup ends, including when a step fails. It is UTF-8
without a byte order mark, and its folder is created if needed. It holds
`schemaVersion` (1), `succeeded` (no step failed, so the exit code is 0),
`developmentOnly`, `steps` (`step`, `result`, `level`, `detail` for each step, as the
summary shows them) and `messages` (`step`, `level`, `message` for each `[ OK ]`,
`[WARN]`, `[FAIL]`, `[ .. ]` and `[SKIP]` line). The checks made before any step
runs - PowerShell 7, Windows, not *Run as administrator* - exit with code 1 and
write no file; the console output says why.

`-Status` reports the state of setup without changing anything: no prompts,
installs, files, log or administrator rights. It works before setup has run, and can
only be combined with `-ResultPath`; without it the JSON goes to standard output:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File .\Install-Yardstick.ps1 -Status -ResultPath $env:TEMP\setup-status.json
```

It reports the PowerShell version, `powershell-yaml`, each optional module and its
installed version, the execution policy (and whether Group Policy sets it), the
preferences file (whether it exists, `developmentOnly` and the shared locations),
the files you cannot change and whether `IntuneWinAppUtil.exe` is present.
`Get-Help .\Install-Yardstick.ps1 -Full` lists every field of both files.

### Development-only instances

A development-only instance is for writing and testing recipes with the
[recipe harness](../Tests/RecipeHarness/README.md). It never signs in to Intune or
Microsoft Graph, so it needs no app registration, and the installer skips the
`AppRegistration`, `IntuneDefaults`, `Email` and `ScheduledTask` steps. It can still
sync the [shared icons and recipe overrides](WritingRecipes.md#shared-overrides), so
an icon or override worked out while developing a recipe reaches every machine.

Answer yes to *Is this a development-only computer?* in the `Preferences` step, or:

```powershell
.\Install-Yardstick.ps1 -DevelopmentOnly -SharedIcons \\server\share\Intune\Icons `
    -SharedRecipeOverrides \\server\share\Intune\Yardstick\recipeOverrides.yaml `
    -SoftwareDropbox \\server\share\Intune\SoftwareDropbox
```

This sets `developmentOnly: true` in `Local\preferences.yaml`. `Yardstick.ps1` refuses
to run on such a computer, and `Test-YardstickSetup.ps1` skips its Intune, email and
scheduled task checks. To turn it into a full instance later, run
`.\Install-Yardstick.ps1 -DevelopmentOnly:$false`.

`-SharedRecipeOverrides` can also name the folder: a path without a `.yaml` or `.yml`
extension means the `recipeOverrides.yaml` file in it, even if the folder doesn't
exist yet. A mapped drive letter in any of the three is stored as the share it maps
to, because elevated processes and the scheduled task don't see drive mappings.

The installer only asks for `SoftwareDropbox` on full instances, so a development-only
instance needs `-SoftwareDropbox` to test [manualDownload](SoftwareDropbox.md)
recipes. `-SoftwareDropbox ''` clears it.

An empty location clears it, and when neither is left, `syncSharedContent` is turned
off: `.\Install-Yardstick.ps1 -Step Preferences -SharedIcons '' -SharedRecipeOverrides ''`
stops syncing. Passing the locations that are already set doesn't turn
`syncSharedContent` back on after it was turned off; only a new location does.


## Microsoft Graph permissions

Yardstick signs in as its own app (client credentials), so the app registration needs
these Microsoft Graph **application** permissions, with admin consent:

| Permission | Needed | Why |
|---|---|---|
| `DeviceManagementApps.ReadWrite.All` | Yes | Create, update, assign and delete Win32 apps in Intune. |
| `DeviceManagementRBAC.Read.All` | Yes | Resolve Intune scope tag names to IDs. |
| `Group.Read.All` | No | Lets the installer look up the test deployment group by name. Without it you enter the group's object ID; Yardstick itself only uses group IDs. |
| `Application.Read.All` | No | Discover the client secret's expiry date when none was recorded at setup. |

The installer requests the two required permissions. Add
`-IncludeOptionalPermissions` to request all four. A `.ReadWrite.All` permission the
app already has counts for the matching `.Read.All` one.

Assignment filters need no extra permission: when Yardstick replaces an app version it
copies the existing filters by ID, which `DeviceManagementApps.ReadWrite.All` covers.
An app registration from an earlier version of the installer may also hold
`DeviceManagementConfiguration.Read.All`; Yardstick no longer uses it, so you can remove it.

`Test-YardstickSetup.ps1` reads the permissions that were actually granted from the
access token, and names any that are missing.


## Creating the app registration yourself

Use this when your account cannot create app registrations, or your organisation
creates them through a separate process.

1. In the [Entra admin center](https://entra.microsoft.com), open
   **Identity > Applications > App registrations** and choose **New registration**.
   Name it (for example `Yardstick`), keep **Accounts in this organizational directory
   only**, leave the redirect URI empty and register it.
2. Note the **Application (client) ID** and **Directory (tenant) ID** on the Overview page.
3. Under **API permissions**, choose **Add a permission > Microsoft Graph > Application
   permissions** and add the [permissions above](#microsoft-graph-permissions). Then
   choose **Grant admin consent for _your organisation_**.
4. Under **Certificates & secrets**, create a **New client secret**. Copy the **Value**
   (not the Secret ID) straight away - it is only shown once - and note the expiry date.
5. On the machine that runs Yardstick, signed in as the account that will run it:

   ```powershell
   .\Install-Yardstick.ps1 -Step AppRegistration -UseExistingApp
   ```

   Enter the tenant ID, client ID, secret and expiry date when asked. The installer
   signs in to confirm they work and reports any missing permission.

`Set-YardstickCredential.ps1` does the same as step 5, and can also show, refresh or
remove the stored credential:

```powershell
.\Set-YardstickCredential.ps1 -Show               # tenant, client and expiry (secret masked)
.\Set-YardstickCredential.ps1 -RefreshExpiration  # re-read the expiry date from Graph
.\Set-YardstickCredential.ps1 -Remove             # delete the stored credential
```

### Where the credentials are kept

The tenant ID, client ID and secret are stored in Windows Credential Manager,
encrypted for the Windows account that stored them. They are never written to
`preferences.yaml`. This has two consequences:

- **Store them as the account that runs Yardstick.** If a scheduled task runs as a
  service account, sign in as that account and run
  `.\Install-Yardstick.ps1 -Step AppRegistration` there too.
- Each machine needs its own copy.

If an older `preferences.yaml` still contains `TenantID`, `ClientId` and
`ClientSecret`, the next Yardstick run moves them into Credential Manager and reminds
you to delete them from the file.

### Signing in with a certificate

Instead of a client secret, Yardstick can sign in with a certificate whose public
key is uploaded to the app registration. Only the certificate's thumbprint is
stored in Credential Manager; the private key stays in the Windows certificate
store and can be non-exportable. See [Certificate credentials](CertificateAuth.md).

### Pipelines without a client secret

In GitHub Actions, Azure DevOps or another CI/CD platform, Yardstick can sign in with
workload identity federation instead of a stored secret: the pipeline's short-lived
ID token stands in for the secret, and nothing is stored on the agent. See
[Workload identity federation](FederatedIdentity.md).

### Recipe secrets

Recipes that call a vendor API with their own keys (CrowdStrike Falcon, for example)
read them with `Get-Secrets -VaultName <name>`. Each vault is stored in Credential
Manager under `Yardstick:Secret:<name>`, with the same rules as above: store it as
the account that runs Yardstick, on each machine.

```powershell
.\Set-YardstickCredential.ps1 -Secret crowdstrikefalcon          # add or replace secrets
.\Set-YardstickCredential.ps1 -Secret crowdstrikefalcon -Show    # list the stored names (values masked)
.\Set-YardstickCredential.ps1 -Secret crowdstrikefalcon -Remove  # delete the vault
```

Enter each secret's name and value; leave the name blank to finish. Entering a name
that is already stored replaces just that value. The names must match what the
recipe reads - `crowdstrikefalcon` uses `client_id`, `client_secret` and `customer_id`.

Older installations kept vaults as plaintext `<name>.yaml` files in `Local\Secrets`.
The first run that reads one moves it into Credential Manager and asks you to delete
the file.

### GitHub API token

About sixty recipes look up their latest release through the GitHub API. Without a
token GitHub allows 60 calls an hour for the whole computer, which one full run nearly
uses up, so a second run in the same hour fails those recipes. A token raises the limit
to 5,000 an hour. It is optional but recommended.

1. On GitHub, create a [fine-grained personal access
   token](https://github.com/settings/personal-access-tokens/new) with
   **Repository access: Public repositories (read-only)**, no permissions, and an
   expiration date.
2. Store it as the account that runs Yardstick:

   ```powershell
   .\Set-YardstickCredential.ps1 -GitHub          # store or replace the token, then test it
   .\Set-YardstickCredential.ps1 -GitHub -Show    # the masked token and the calls left this hour
   .\Set-YardstickCredential.ps1 -GitHub -Remove  # delete it
   ```

It is kept in Credential Manager under `Yardstick:GitHub` and only ever sent to
`api.github.com`. Each run logs how many calls are left, and warns when the token is
within 14 days of expiring. If GitHub rejects the token, the run carries on without it.

Follow GitHub's terms when creating the token:

- **One token per installation.** GitHub does not allow sharing tokens, or using
  several, to get past the rate limit.
- **A person's own account, or a machine account.** A token that should not depend on
  one person can come from a machine account, which must be created by a person who
  is responsible for it, used only for automation. Each person may have one free
  machine account.
- Never commit the token or put it in `preferences.yaml`.

#### When GitHub asks Yardstick to wait

GitHub sometimes throttles calls even with a token, particularly to popular
repositories such as `microsoft/winget-pkgs`. When it does, Yardstick logs GitHub's
explanation and request ID, and makes no more calls to GitHub until the wait GitHub
asked for has passed: the `Retry-After` time if it gave one, the reset time once the
rate limit is used up, or otherwise a minute. If GitHub throttles again within 15
minutes of the last wait ending, the wait doubles, up to 30 minutes.

The wait covers every GitHub host: a throttled `raw.githubusercontent.com` read also
stops API calls and release downloads, because GitHub often serves them from the same
overloaded systems (`gitmon refuses to schedule us` in the log).

The wait covers every recipe, not just the one that was throttled. A recipe that needs
GitHub during the wait is set aside (`Deferring <id> until <time>` in the log) and the
run carries on with the others. Once they are done, Yardstick waits for GitHub if it
still has to and runs the set-aside recipes again. A recipe is set aside at most three
times, and a run waits for GitHub for at most 75 minutes in all; past that, the recipes
still waiting fail with the time GitHub asked for. The email report shows each recipe
once, with how its last attempt ended.

The recipe harness, which does not run the other recipes meanwhile, waits in place
instead, for up to five minutes at a time.

### Client secret expiry

Every run checks how long the client secret has left. Inside
`credentialExpirationWarningDays` (default 30) it writes a warning and emails
`adminEmailRecipient` (or `emailRecipient`), at most once every
`credentialExpirationEmailIntervalHours` (default 24).

Yardstick knows the expiry date if the installer created the secret, or if you entered
it. Otherwise it reads it from Graph, which needs `Application.Read.All`.

To renew the secret, run `.\Install-Yardstick.ps1 -Step AppRegistration` and choose to
create the app registration. It finds the existing app by name, adds a new secret and
stores it; delete the old secret in Entra afterwards. If you manage the app yourself,
create a new secret in Entra and run the step with `-UseExistingApp`.


## Preferences

Settings live in `Local\preferences.yaml`, which the installer creates from
`Config\Preferences.example.yaml`. The `Local` folder is excluded from Git, so a
`git pull` never overwrites your settings.

Every setting has a built-in default, so the file only needs the values you want to
change. The example file lists them all with explanations. In particular:

- **Folders** (`Temp`, `BuildSpace`, `Published`, `Recipes`, `Icons`, `Tools`,
  `Scripts`, ...) default to folders inside the Yardstick directory. Relative paths are
  resolved against it; absolute and UNC paths are used as they are. Working folders
  are created when Yardstick starts.
- **`defaultDeploymentGroups`** and **`defaultGroupsSkipAutoUpdates`** take Entra group
  object IDs, not names.
- **`defaultScopeTags`** applies to every app. To give a recipe its own scope tags (or
  change any other recipe field for your site only), add an entry to
  `Local\recipeOverrides.yaml` rather than editing the recipe. See
  [Site-Specific Overrides](WritingRecipes.md#site-specific-overrides).
- **`SoftwareDropbox`** and **`SoftwareArchive`** are for recipes whose installers must
  be downloaded by hand. See [SoftwareDropbox.md](SoftwareDropbox.md).
- **`Backup`** keeps a copy of every `.intunewin` file Yardstick uploads (the newest
  `backupVersionsToKeep` per recipe), so a bad release can be traced to the exact
  package. Leave it blank to turn this off.
- **`syncSharedContent`** keeps several Yardstick machines on one set of icons and
  recipe overrides. Set it to `true` and point `SharedIcons` and
  `SharedRecipeOverrides` at the shared copies (the installer asks for them); each run,
  and each recipe harness script, syncs them in both directions before it reads any
  recipe. Add `syncOverrideDeletions: true` to have overrides deleted locally
  deleted from the shared file too. See
  [Shared overrides](WritingRecipes.md#shared-overrides).
- **`syncRecipes`** downloads recipes from GitHub at the start of every run, from
  `recipeRepository` and any `additionalRecipeRepositories`. See
  [Recipe repositories](#recipe-repositories).
- **`developmentOnly`** marks a [development-only instance](#development-only-instances).

Yardstick checks the file when it starts and reports invalid values - for example an
unknown `emailDeliveryMethod`, a group name where an ID is expected, or a leftover
`<REPLACE_...>` placeholder - before it does anything else.

Recipes that sign in to a vendor portal read a Windows credential from Credential
Manager. Create the credential each recipe names, as the account that runs Yardstick.

### Recipe repositories

With `syncRecipes: true`, every run brings its recipes up to date from GitHub before
it reads any:

```yaml
syncRecipes: true
recipeRepository: jeffpearson1/Yardstick@main
additionalRecipeRepositories:
  - contoso/intune-recipes
  - contoso/lab-recipes@stable
requireRecipeEvidence: false
```

Each repository is `owner/name`, or `owner/name@branch`; without a branch, the
repository's default branch is used.

**What is synced:** only recipes, meaning the `.yaml` and `.yml` files under the
repository's `Recipes` folder, apart from `Development` and `*.common.yaml`.
Recipes in a `Disabled` folder are synced too, and stay in it: they never run,
but an enabled recipe can use one as its `base:`.

**How it compares:** every run lists the repository with one GitHub API call and
compares each file here with it, even when the repository hasn't changed, so a
synced recipe you deleted comes back. Only the files that differ are downloaded.

**`recipeRepository`** is synced into the `Recipes` folder itself:
- **New and changed recipes** are written.
- **Removed recipes:** a recipe removed from the repository is removed here too.
- **Backups:** a file that is replaced or removed is copied to
  `Artifacts\RecipeSyncBackups` first.
- **Local edits:** a recipe you edited after Yardstick synced it is kept, with a
  warning in the log. To take the repository's version again, delete the file or
  undo the edit.
- **Local-only recipes** that aren't in the repository are never touched.
- **Overrides:** keep site-specific changes in `Local\recipeOverrides.yaml`, not in
  the recipes.

**`additionalRecipeRepositories`** are each mirrored into a folder of their own under
`Local\RecipeRepos`, which the sync owns: an edit made there is undone on the next run.
- **Search order:** the run looks there after `Recipes`, in the order you list the
  repositories.
- **Duplicate ids:** a recipe in `Recipes` wins over one with the same id in a linked
  repository. With `-All`, the log names each recipe that was passed over.
- **Bases:** a linked recipe can use a recipe in `Recipes` as its `base:`.

**`requireRecipeEvidence: true`** only takes a new or changed recipe when its
[evidence file](RecipeEvidence.md) in the same repository proves it passed a live
install test with exactly those contents. That includes recipes in `Disabled`
folders. Otherwise the copy already here stays, and the log says why every run.

**Limits and failures:**
- **Rate limits and private repositories:** without a GitHub token, Yardstick may
  make 60 API calls an hour. That covers the listing and the changed files, but not
  a first sync of a large repository. A private repository needs a token. Store one
  with `.\Set-YardstickCredential.ps1 -GitHub` (see [GitHub API token](#github-api-token)).
- **Unreachable repositories:** a repository that can't be reached is reported, and
  the run carries on with what was synced before.
- **Interrupted syncs:** a sync GitHub stops part way carries on from there next
  time.
- **Health check:** `Test-YardstickSetup.ps1` shows when each repository was last
  synced. It never syncs.

**If this folder is a git clone:** recipes the sync updates show as modified. Before
`git pull`, run `git checkout -- Recipes` (or `git stash`), or update by downloading
a release instead.


## Email

Yardstick can send two reports after each run: a short list of updated software to
`emailRecipient`, and a full report with errors and warnings to
`adminEmailRecipient`. The `Email` step sets this up, and
`.\Test-EmailNotification.ps1` sends a test message.

| Method | Use it when |
|---|---|
| `smtp` | Yardstick runs on a schedule or on a server. Needs an SMTP server; a sign-in, if the server needs one, is stored in Credential Manager. |
| `outlook` | Yardstick runs on a machine with Outlook, by hand or from a scheduled task that runs only while you are signed in. It cannot send from a task that runs whether or not you are signed in. |

See [EmailNotifications.md](EmailNotifications.md) for every setting.


## Running on a schedule

The `ScheduledTask` step creates the task `\Yardstick\Yardstick`. It runs at a time you
choose, on one of:

- **Every day** (`-TaskSchedule Daily`, the default).
- **Weekdays**, Monday to Friday (`-TaskSchedule Weekdays`).
- **Custom**: the days you pick (`-TaskSchedule Custom -TaskDays Monday, Wednesday, Friday`).

The task runs this command:

```
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File <Yardstick folder>\Yardstick.ps1 -All -NoInteractive
```

It runs `-Group <name>` instead of `-All` if you pick a recipe group from
`RecipeGroups.yaml`. `-NoInteractive` makes sure the run never waits for input.

The task can run in one of two ways:

- **Only while you are signed in** (the default). It runs as you, in your desktop
  session and with your normal rights, exactly as if you had started Yardstick
  yourself. Outlook can send the report, network shares accept your sign-in, and
  the files it creates stay yours. No password is needed, but it does not run
  while you are signed out.
- **Whether or not you are signed in.** Task Scheduler asks for the account's
  password and runs the task in a separate background session. Outlook cannot be
  reached from there, so use SMTP for email. On computers with Credential Guard
  (on by default in Windows 11 22H2 and Windows Server 2025) network shares can
  refuse the stored password with "The user name or password is incorrect", so
  backups and the software dropbox fail. `.\Test-YardstickSetup.ps1` warns about
  both.

Things to know:

- It must run as the account that stored the Intune credentials (see
  [Where the credentials are kept](#where-the-credentials-are-kept)).
- Some computers only let administrators create a task that runs while nobody is
  signed in. The installer then creates it with administrator rights at the end of
  setup (see [Administrator rights](#administrator-rights)).
- If Yardstick is on a network share, the task account needs access to it, and must use
  the UNC path; mapped drive letters are not available to scheduled tasks.
- If PowerShell came from the Microsoft Store, the task starts it through its app
  execution alias, `%LOCALAPPDATA%\Microsoft\WindowsApps\pwsh.exe`. The Store keeps
  PowerShell in a folder named for its exact version and removes that folder when it
  updates, so a task that pointed there would stop working. Task Scheduler does not
  search `PATH`, so a bare `pwsh.exe` does not work either. `.\Test-YardstickSetup.ps1`
  reports a task whose `pwsh.exe` no longer exists; run the `ScheduledTask` step again to
  replace it.
- A run with administrator rights logs a warning. The files it creates belong to the
  Administrators group, and you can't change them afterwards from a normal session
  (see [Troubleshooting](#troubleshooting)).

To create the task by hand, use the same command line, set **Start in** to the
Yardstick folder, and choose **Run only when user is logged on** with **Run with
highest privileges** cleared.


## Checking an installation

```powershell
.\Test-YardstickSetup.ps1
```

The health check reports OK, Warn or Fail for:

- PowerShell version and modules
- `Local\preferences.yaml`
- `Local\recipeOverrides.yaml`, if there is one, including entries that name no recipe
- that the working folders exist and are writable, and that the account can change
  every file in the Yardstick folder
- the stored Intune credential, the secret's expiry, sign-in, the granted Graph
  permissions and a test call to Intune
- `IntuneWinAppUtil.exe`
- whether a GitHub API token is stored and accepted, and the calls left this hour
- the email settings
- the scheduled task and its last result
- recipes whose icon is missing from the Icons folder

It exits with code 1 when anything fails, so it can be used as a pre-flight check.
`-Offline` skips the checks that sign in to Microsoft Graph, and `-PassThru` returns
the results as objects.

Icons are not included for licensing reasons. Put the ones your recipes need in the
`Icons` folder, named as each recipe's `iconFile`.


## Upgrading

What changed in each release is in [CHANGELOG.md](../CHANGELOG.md).

```powershell
git pull
.\Install-Yardstick.ps1
```

Your settings in `Local` are not touched by `git pull`. Re-running the installer adds
anything a new version needs and skips what is already done; the last step runs the
health check. If you downloaded a zip instead, extract the new version over the old
folder (keeping `Local`, `Icons` and `Artifacts`) and run the installer.

**Upgrading to the module layout.** From this version the folder is a PowerShell module:
`Yardstick.psm1` and `Private\Invoke-YardstickRun.ps1` hold the code, and `Yardstick.ps1`
becomes a short wrapper with the same parameters. Scheduled tasks and anything else that
calls `.\Yardstick.ps1` keep working unchanged, but the three files must be updated
together: a `Yardstick.ps1` copied on its own will not run. `git pull`, extracting the
whole zip, and `Publish-Yardstick.ps1 -Runtime` all do that.

The scripts always load the current code. If you use the module commands
(`Invoke-Yardstick`, `Test-YardstickSetup`, ...) in a PowerShell window that was open
before an update, run `Import-Module .\Yardstick.psd1 -Force` first, or open a new
window.

### Upgrading to 1.0

Run `.\Test-YardstickSetup.ps1` after upgrading. It lists the recipes still waiting
for your values and any preference that uses an old name.

- **Recipes that need your values.** zoom, zoom.arm64, sccmclient, sccmconsole,
  teamdynamixitam, arcgispro and cloudflareoneclient now ship with placeholders such
  as `<YOUR_SITE_CODE>` where your organization's values go. Each one fails, naming the
  fields to set, until you give it its values in `Local\recipeOverrides.yaml`. See
  [Recipes that need your values](WritingRecipes.md#recipes-that-need-your-values).
- **Scope tags in recipes.** Shared recipes no longer carry scope tags. If you relied on
  the ones they had, set them in `Local\recipeOverrides.yaml`.
- **`dependentApplicationBlacklist` is now `dependentApplicationBlocklist`**, in
  preferences and recipes. The old name still works. The health check warns about it
  in preferences, and each run warns about a recipe that still uses it.
- **`availableGroups` and `requiredGroups` have no effect**, and a run now warns about
  recipes that set them. Use `defaultDeploymentGroups` for Available assignments; add
  Required assignments in Intune and Yardstick moves them to each new version.
- **Working folders moved under `Artifacts`.** The build, package and temp folders
  are now `Artifacts\BuildSpace`, `Artifacts\Packages` and `Artifacts\Temp`. A
  `Buildspace`, `Published` or `Temp` value in your preferences still wins. If you
  have not set them, the old `BuildSpace`, `Published` and `Temp` folders in the
  Yardstick root are no longer used and can be deleted.
- **`Publish-Yardstick.ps1` needs `-ProductionPath`.** The project manifest no longer
  names a production folder. Publishing also leaves production's own
  `RecipeGroups.yaml` and `Yardstick.Project.psd1` alone once they exist.


## Troubleshooting

**"No Yardstick preferences file was found"** - `Local\preferences.yaml` is missing.
Run the installer, or copy `Config\Preferences.example.yaml` there.

**"The PowerShell module 'powershell-yaml' is not installed"** - run
`Install-Module powershell-yaml -Scope CurrentUser`, or the installer.

**"No Intune credentials found in Windows Credential Manager"** - the credential
belongs to a different Windows account, or was never stored. Run `.\Install-Yardstick.ps1 -Step AppRegistration` as the
account that runs Yardstick.

**The device-code sign-in is blocked** - some Conditional Access policies block the
device-code flow. Install `Microsoft.Graph.Authentication`
(`Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`) and run the step
again to sign in through the browser instead, or
[create the app registration yourself](#creating-the-app-registration-yourself).

**"Could not grant admin consent"** - your account can create the app but not consent
to its permissions. The installer prints an admin-consent link; a Global Administrator
or Privileged Role Administrator opens it and accepts. Then run
`.\Test-YardstickSetup.ps1`.

**A missing permission straight after setup** - changes in Entra can take a few
minutes to reach the token. Wait, then run `.\Test-YardstickSetup.ps1` again.

**Scripts are blocked or "not digitally signed"** - files from a zip download are
marked as coming from the internet. The installer's `Prerequisites` step unblocks them,
or run `Get-ChildItem -Recurse | Unblock-File` in the Yardstick folder.

**"Run the installer from a normal PowerShell window"** - the installer was started
with **Run as administrator**. Close that window and run it from a normal one; it asks
for administrator rights itself when a step needs them.

**"Access to the path ... is denied" for a log or working file** - setup or Yardstick
was once run as administrator, and the files it created belong to the Administrators
group. `.\Test-YardstickSetup.ps1` lists them under Permissions. Run
`.\Install-Yardstick.ps1 -Step Prerequisites` and accept the administrator prompt: it
gives your account full control of the Yardstick folder and everything in it.
