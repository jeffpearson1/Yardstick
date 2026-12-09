BeforeAll {
    $script:repoRoot = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    Import-Module (Join-Path $script:repoRoot 'Tests\RecipeHarness\RecipeTestSupport.psm1') -Force

    function New-StagedMedia([string] $Path) {
        New-Item -ItemType Directory -Path (Join-Path $Path 'x64\ZEN\Setup') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $Path 'Manuals\Empty') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $Path 'Setup.exe') -Value 'launcher'
        Set-Content -LiteralPath (Join-Path $Path 'x64\ZEN\Setup\ZEN.msi') -Value ('m' * 5000)
    }

    function Get-FileId([string] $Path) {
        # Hard links share a file ID; separate copies do not.
        (fsutil file queryfileid $Path) -replace '^.*:\s*', ''
    }
}

Describe 'Copy-RecipeHarnessStagedMedia' {
    BeforeEach {
        $script:source = Join-Path $TestDrive "source-$([guid]::NewGuid())"
        New-StagedMedia $script:source
    }

    It 'copies the whole tree, empty folders and timestamps included, and says how long it took' {
        $destination = Join-Path $TestDrive "run1-$([guid]::NewGuid())"
        $output = Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $destination 6>&1
        $result = $output | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Mode'] }
        $messages = ($output | Where-Object { $_ -is [Management.Automation.InformationRecord] }) -join "`n"

        $result.Mode | Should -Be 'Copied'
        $result.Files | Should -Be 2
        $result.ReusedFrom | Should -BeNullOrEmpty
        Test-Path (Join-Path $destination 'Manuals\Empty') -PathType Container | Should -BeTrue
        Get-Content (Join-Path $destination 'x64\ZEN\Setup\ZEN.msi') -Raw | Should -Be (Get-Content (Join-Path $script:source 'x64\ZEN\Setup\ZEN.msi') -Raw)
        (Get-Item (Join-Path $destination 'Setup.exe')).LastWriteTimeUtc | Should -Be (Get-Item (Join-Path $script:source 'Setup.exe')).LastWriteTimeUtc
        $messages | Should -Match 'Copying 2 files'
        $messages | Should -Match '100%'
        $messages | Should -Match 'Copied 2 files .* in '
    }

    It 'hard-links an earlier identical copy instead of copying again' {
        $earlier = Join-Path $TestDrive "run1-$([guid]::NewGuid())"
        Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $earlier 6>$null | Out-Null
        $destination = Join-Path $TestDrive "run2-$([guid]::NewGuid())"

        $result = Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $destination -ReuseFrom @((Join-Path $TestDrive 'missing'), $earlier) 6>$null

        $result.Mode | Should -Be 'Linked'
        $result.ReusedFrom | Should -Be (Get-Item $earlier).FullName
        Test-Path (Join-Path $destination 'Manuals\Empty') -PathType Container | Should -BeTrue
        Get-FileId (Join-Path $destination 'x64\ZEN\Setup\ZEN.msi') | Should -Be (Get-FileId (Join-Path $earlier 'x64\ZEN\Setup\ZEN.msi'))
        Get-FileId (Join-Path $destination 'x64\ZEN\Setup\ZEN.msi') | Should -Not -Be (Get-FileId (Join-Path $script:source 'x64\ZEN\Setup\ZEN.msi'))
    }

    It 'copies when the earlier copy differs from the staged media' {
        $earlier = Join-Path $TestDrive "run1-$([guid]::NewGuid())"
        Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $earlier 6>$null | Out-Null
        Set-Content -LiteralPath (Join-Path $earlier 'install.ps1') -Value 'extra'
        $changed = Join-Path $TestDrive "run1b-$([guid]::NewGuid())"
        Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $changed 6>$null | Out-Null
        Set-Content -LiteralPath (Join-Path $changed 'Setup.exe') -Value 'patched by a postDownloadScript'
        $destination = Join-Path $TestDrive "run2-$([guid]::NewGuid())"

        $result = Copy-RecipeHarnessStagedMedia -Source $script:source -Destination $destination -ReuseFrom @($earlier, $changed) 6>$null

        $result.Mode | Should -Be 'Copied'
        Get-FileId (Join-Path $destination 'Setup.exe') | Should -Not -Be (Get-FileId (Join-Path $changed 'Setup.exe'))
    }
}
