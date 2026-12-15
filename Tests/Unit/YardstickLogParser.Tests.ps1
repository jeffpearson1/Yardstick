BeforeAll {
    $script:modulePath = [IO.Path]::GetFullPath("$PSScriptRoot\..\..\Modules\YardstickLog.psm1")
    Import-Module $script:modulePath -Force

    function ConvertFrom-Fixture {
        param([string]$Text)
        $run = Get-YardstickLogRun -Lines ($Text -split "`r?`n") -Index -1
        $entries = ConvertTo-YardstickLogEntry -Lines $run.Lines
        ConvertFrom-YardstickLog -Entries $entries
    }

    # What Send-YardstickLogReport.ps1 takes from each app, in a comparable form.
    function ConvertTo-AppSummary {
        param($Apps)
        foreach ($app in $Apps) {
            $failures = @($app.Failures)
            if ($failures.Count -eq 0 -and -not $app.Succeeded -and $app.ErrorLines.Count -gt 0) {
                $failures = @([PSCustomObject]@{ ErrorMessage = $app.ErrorLines[-1] })
            }
            [PSCustomObject]@{
                Id          = $app.Id
                DisplayName = $app.DisplayName
                Version     = $app.Version
                Action      = $app.Action
                Succeeded   = $app.Succeeded
                Stages      = @($failures | ForEach-Object {
                    if ($_.Stage) { $_.Stage } else { Get-YardstickFailureStage -ErrorMessage $_.ErrorMessage }
                }) -join ','
                Dependents  = @($app.Dependents.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ';'
                AutoParts   = @($app.AutoParts) -join ','
                Backup      = $app.BackupStatus
            } | ConvertTo-Json -Compress
        }
    }

    # The same run, as the runner logged it before and after the log cleanup.
    $script:oldLog = @'
#######################################################
LOGGING STARTED AT 10/01/2026 08:00:00
#######################################################
10/01/2026 08:00:01 - Starting update for 7zip.arm64...
10/01/2026 08:00:02 - Retrieving all versions of application with display name: 7-Zip (ARM64)
10/01/2026 08:00:03 - Checking if 7-Zip (ARM64) 26.04 is a new version...
10/01/2026 08:00:04 - Attaching supersedence (Update) from 7-Zip (ARM64) 26.04 to 2 target(s)
10/01/2026 08:00:05 - Auto-update (enabled) is set on 3 assignment(s) for app-1
10/01/2026 08:00:06 - Updated dependent app Bundle to reference 7-Zip (ARM64) 26.04.
10/01/2026 08:00:07 - Tracked successful application: 7-Zip (ARM64) 26.04
10/01/2026 08:00:08 - Backed up 7zip.arm64 to X:\Backup\7zip.arm64\a.intunewin
10/01/2026 08:00:08 - Pruned old backup b.intunewin
10/01/2026 08:00:09 - Starting update for putty...
10/01/2026 08:00:10 - Retrieving all versions of application with display name: PuTTY
10/01/2026 08:00:11 - Checking if PuTTY 0.83 is a new version...
10/01/2026 08:00:12 - PuTTY 0.83 already exists in Intune. Running maintenance sweep.
10/01/2026 08:00:13 - Pinning PuTTY 0.83 (p-1) as DETECT anchor for PuTTY
10/01/2026 08:00:14 - Tracked successful application: PuTTY 0.83
10/01/2026 08:00:15 - Starting update for firefox...
10/01/2026 08:00:16 - Tracked failed application: firefox - Error downloading file: 404 Not Found
10/01/2026 08:00:16 - ERROR: Error downloading file: 404 Not Found
10/01/2026 08:00:17 - Starting update for vlc...
10/01/2026 08:00:18 - Failed to update dependent app Media Pack on attempt 1: timeout
10/01/2026 08:00:19 - ERROR: Something broke
   at line 3
10/01/2026 08:00:20 - WARNING: Backup of vlc failed: disk full
'@

    $script:newLog = @'
#######################################################
LOGGING STARTED AT 10/15/2026 08:00:00
#######################################################
10/15/2026 08:00:00 - Processing 4 recipe(s).
10/15/2026 08:00:01 - Starting update for 7zip.arm64...
10/15/2026 08:00:02 - [7zip.arm64] Retrieving all versions of application with display name: 7-Zip (ARM64)
10/15/2026 08:00:03 - [7zip.arm64] Checking if 7-Zip (ARM64) 26.04 is a new version...
10/15/2026 08:00:04 - [7zip.arm64] Attaching supersedence (Update) from 7-Zip (ARM64) 26.04 to 2 target(s)
10/15/2026 08:00:05 - [7zip.arm64] Auto-update (enabled) is set on 3 assignment(s) for app-1.
10/15/2026 08:00:06 - [7zip.arm64] Updated dependent app Bundle to reference 7-Zip (ARM64) 26.04.
10/15/2026 08:00:07 - [7zip.arm64] Done: 7-Zip (ARM64) 26.04 (Updated).
10/15/2026 08:00:08 - [7zip.arm64] Backed up 7zip.arm64 to X:\Backup\7zip.arm64\a.intunewin
10/15/2026 08:00:08 - [7zip.arm64] Pruned old backup b.intunewin.
10/15/2026 08:00:09 - Starting update for putty...
10/15/2026 08:00:10 - [putty] Retrieving all versions of application with display name: PuTTY
10/15/2026 08:00:11 - [putty] Checking if PuTTY 0.83 is a new version...
10/15/2026 08:00:12 - [putty] PuTTY 0.83 is already in Intune. Running maintenance sweep.
10/15/2026 08:00:13 - [putty] Pinning PuTTY 0.83 (p-1) as DETECT anchor for PuTTY
10/15/2026 08:00:14 - [putty] Done: PuTTY 0.83 (Maintained).
10/15/2026 08:00:15 - Starting update for firefox...
10/15/2026 08:00:16 - [firefox] ERROR: Download failed: 404 Not Found
10/15/2026 08:00:17 - Starting update for vlc...
10/15/2026 08:00:18 - [vlc] WARNING: Failed to update dependent app Media Pack on attempt 1: timeout
10/15/2026 08:00:19 - [vlc] ERROR: Something broke
   at line 3
10/15/2026 08:00:20 - [vlc] WARNING: Backup of vlc failed: disk full
10/15/2026 08:00:21 - Finished processing 4 recipe(s).
'@
}

Describe "ConvertFrom-YardstickLog" {
    It "reads the same results from the old and the new log formats" {
        $old = @(ConvertTo-AppSummary (ConvertFrom-Fixture $script:oldLog))
        $new = @(ConvertTo-AppSummary (ConvertFrom-Fixture $script:newLog))

        $old.Count | Should -Be 4
        $new | Should -Be $old
    }

    Context "new format" {
        BeforeAll {
            $script:apps = @(ConvertFrom-Fixture $script:newLog)
        }

        It "reads the name, version and action from the Done line" {
            $app = $script:apps | Where-Object Id -eq '7zip.arm64'
            $app.Succeeded | Should -BeTrue
            $app.DisplayName | Should -Be '7-Zip (ARM64)'
            $app.Version | Should -Be '26.04'
            $app.Action | Should -Be 'Updated'
            $app.AutoParts | Should -Be @('supersedes 2', 'auto-update on 3 assignment(s)')
            $app.BackupStatus | Should -Be 'ok (1 pruned)'
        }

        It "reads a maintenance sweep" {
            $app = $script:apps | Where-Object Id -eq 'putty'
            $app.Action | Should -Be 'Maintained'
            $app.AutoParts | Should -Be @('anchor: pinned')
        }

        It "takes the stage from the failure line" {
            $app = $script:apps | Where-Object Id -eq 'firefox'
            $app.Succeeded | Should -BeFalse
            $app.Failures.Count | Should -Be 1
            $app.Failures[0].Id | Should -Be 'firefox'
            $app.Failures[0].Stage | Should -Be 'Download'
            $app.Failures[0].ErrorMessage | Should -Be '404 Not Found'
        }

        It "reads a dependent-app failure and a backup warning that carry the Warning level" {
            $app = $script:apps | Where-Object Id -eq 'vlc'
            $app.Dependents['Media Pack'] | Should -Be 'Failed (timeout)'
            $app.BackupStatus | Should -Be 'Backup of vlc failed: disk full' -Because 'the report shows the warning without its prefix'
            $app.ErrorLines[-1] | Should -Be "Something broke`n   at line 3"
        }
    }

    It "does not stop a stage name at a shorter stage it starts with" {
        $apps = @(ConvertFrom-Fixture @'
10/15/2026 08:00:01 - Starting update for foo...
10/15/2026 08:00:02 - [foo] ERROR: Download Script failed: exit code 1
'@)
        $apps[0].Failures[0].Stage | Should -Be 'Download Script'
        $apps[0].Failures[0].ErrorMessage | Should -Be 'exit code 1'
    }

    It "leaves a bracketed prefix alone when it does not name the current app" {
        $apps = @(ConvertFrom-Fixture @'
10/15/2026 08:00:01 - Starting update for foo...
10/15/2026 08:00:02 - [Retrieve applications for Foo] Done: Bar 1.0 (Updated).
'@)
        $apps[0].Succeeded | Should -BeFalse
    }

    It "reads a skipped dependent app under the old and the new list name" {
        $apps = @(ConvertFrom-Fixture @'
10/15/2026 08:00:01 - Starting update for foo...
10/15/2026 08:00:02 - [foo] Skipping dependent app Old Bundle because it is included in the blacklist.
10/15/2026 08:00:03 - [foo] Skipping dependent app New Bundle because it is included in the blocklist.
'@)
        $apps[0].Dependents['Old Bundle'] | Should -Be 'Skipped (blocklisted)'
        $apps[0].Dependents['New Bundle'] | Should -Be 'Skipped (blocklisted)'
    }

    It "reports a recipe GitHub asked to wait once, by how its replay ended" {
        $apps = @(ConvertFrom-Fixture @'
10/28/2026 08:00:01 - Starting update for kindle...
10/28/2026 08:00:02 - [kindle] WARNING: GitHub throttled https://raw.githubusercontent.com/x.yaml with HTTP 429. No more calls to raw.githubusercontent.com until 08:01:02.
10/28/2026 08:00:02 - [kindle] WARNING: Deferring kindle until 08:01:02: GitHub asked Yardstick to wait before calling GitHub again. It runs again after the other recipes.
10/28/2026 08:00:03 - Starting update for snagit...
10/28/2026 08:00:04 - [snagit] WARNING: Deferring snagit until 08:01:02: GitHub asked Yardstick to wait before calling GitHub again. It runs again after the other recipes.
10/28/2026 08:00:05 - Starting update for putty...
10/28/2026 08:00:06 - [putty] Done: PuTTY 0.83 (Maintained).
10/28/2026 08:01:03 - Starting update for kindle...
10/28/2026 08:01:04 - [kindle] Running kindle again now that GitHub's wait has passed.
10/28/2026 08:01:05 - [kindle] Done: Kindle 2.8 (Updated).
10/28/2026 08:01:06 - Starting update for snagit...
10/28/2026 08:01:07 - [snagit] ERROR: Pre-Download Script failed: GitHub asked Yardstick to wait until 09:30, past the 75 minutes a run waits for GitHub.
'@)
        @($apps.Id) | Should -Be @('putty', 'kindle', 'snagit')
        ($apps | Where-Object Id -eq 'kindle').Succeeded | Should -BeTrue
        $snagit = $apps | Where-Object Id -eq 'snagit'
        $snagit.Succeeded | Should -BeFalse
        $snagit.Failures[0].Stage | Should -Be 'Pre-Download Script'
    }

    It "keeps a recipe that was set aside but never replayed" {
        $apps = @(ConvertFrom-Fixture @'
10/28/2026 08:00:01 - Starting update for kindle...
10/28/2026 08:00:02 - [kindle] WARNING: Deferring kindle until 08:01:02: GitHub asked Yardstick to wait before calling GitHub again. It runs again after the other recipes.
10/28/2026 08:00:03 - Starting update for putty...
'@)
        @($apps.Id) | Should -Be @('kindle', 'putty')
        $apps[0].Deferred | Should -BeTrue
    }
}

Describe "Get-YardstickFailureStage" {
    It "maps old-format messages to their stage" {
        Get-YardstickFailureStage -ErrorMessage 'Error downloading file: 404' | Should -Be 'Download'
        Get-YardstickFailureStage -ErrorMessage 'Failed to upload application to Intune: 500' | Should -Be 'Intune Upload'
        Get-YardstickFailureStage -ErrorMessage 'Build machine: 7-Zip is not installed, and Yardstick could not download it' | Should -Be 'Build Tools'
        Get-YardstickFailureStage -ErrorMessage 'Something else' | Should -Be 'Processing'
    }

    It "maps Intune lookup failures to Intune Lookup, not Version Validation" {
        Get-YardstickFailureStage -ErrorMessage 'Could not retrieve the versions of WinSCP from Intune: Response status code does not indicate success: 504 (Gateway Timeout).' | Should -Be 'Intune Lookup'
        Get-YardstickFailureStage -ErrorMessage 'Could not fetch the existing versions of paint.net after uploading 31add7f6-c324-46f6-bdae-6262351abe3a. Exiting: x' | Should -Be 'Post-Upload Maintenance'
    }
}

Describe "Intune Lookup failure lines" {
    It "reads the stage the runner logged (2026-11-23 run)" {
        $apps = ConvertFrom-Fixture @'
#######################################################
LOGGING STARTED AT 11/23/2026 08:00:06
#######################################################
11/23/2026 10:07:34 - Starting update for winscp...
11/23/2026 10:07:35 - [winscp] Retrieving all versions of application with display name: WinSCP
11/23/2026 10:10:22 - [winscp] ERROR: Could not retrieve the versions of WinSCP from Intune: Response status code does not indicate success: 504 (Gateway Timeout).
11/23/2026 10:10:22 - [winscp] ERROR: Intune Lookup failed: Could not retrieve the versions of WinSCP from Intune: Response status code does not indicate success: 504 (Gateway Timeout).
'@
        $failure = @($apps[0].Failures)[0]
        $failure.Stage | Should -Be 'Intune Lookup'
        $failure.ErrorMessage | Should -BeLike 'Could not retrieve the versions of WinSCP*'
    }

    It "files the 2026-11-23 calibre orphan as Post-Upload Maintenance, not Intune Lookup" {
        $apps = ConvertFrom-Fixture @'
#######################################################
LOGGING STARTED AT 11/23/2026 08:00:06
#######################################################
11/23/2026 08:14:24 - Starting update for calibre...
11/23/2026 08:14:24 - [calibre] Retrieving all versions of application with display name: calibre
11/23/2026 08:19:32 - [calibre] ERROR: Intune Lookup failed: Uploaded calibre as 5366c25d-2b33-49ff-a1c4-c3703285330c, but could not fetch its existing versions to move assignments and supersedence: Could not retrieve the versions of calibre from Intune: Response status code does not indicate success: 504 (Gateway Timeout). Run .\Yardstick.ps1 -AppId calibre -Repair to finish.
'@
        @($apps[0].Failures)[0].Stage | Should -Be 'Post-Upload Maintenance'
    }

    It "reads a finished interrupted upload and an incomplete maintenance" {
        $apps = ConvertFrom-Fixture @'
#######################################################
LOGGING STARTED AT 11/24/2026 08:00:06
#######################################################
11/24/2026 08:14:24 - Starting update for calibre...
11/24/2026 08:14:24 - [calibre] Retrieving all versions of application with display name: calibre
11/24/2026 08:14:25 - [calibre] Checking if calibre 9.19.0 is a new version...
11/24/2026 08:14:25 - [calibre] WARNING: calibre 9.19.0 is already in Intune. Two published apps are named calibre (9.19.0 5366c25d; 9.18.0 9d828d0f): an earlier update did not finish. Running maintenance sweep.
11/24/2026 08:14:40 - [calibre] WARNING: Maintenance of calibre 9.19.0 is incomplete (supersedence). Run .\Yardstick.ps1 -AppId calibre -Repair to finish.
11/24/2026 08:14:41 - [calibre] Done: calibre 9.19.0 (Updated).
'@
        $apps[0].Action | Should -Be 'Updated'
        $apps[0].AutoParts | Should -Contain 'finished an interrupted upload'
        $apps[0].AutoParts | Should -Contain 'incomplete: supersedence'
    }
}
