BeforeAll {
    $script:repoRoot = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    Import-Module (Join-Path $script:repoRoot 'Tests\RecipeHarness\RecipeTestSupport.psm1') -Force
}

Describe 'Import-RecipeHarnessCustomModule' {
    BeforeEach {
        $script:root = Join-Path $TestDrive "root-$([guid]::NewGuid().ToString('N'))"
    }

    AfterEach {
        Remove-Module HarnessProbeA, HarnessProbeB -Force -ErrorAction SilentlyContinue
    }

    It 'imports every custom module into the global scope, as a Yardstick run does' {
        $custom = New-Item -ItemType Directory -Path (Join-Path $script:root 'Modules\Custom') -Force
        Set-Content -LiteralPath (Join-Path $custom 'HarnessProbeA.psm1') -Value 'function Get-HarnessProbeA { "a" }'
        Set-Content -LiteralPath (Join-Path $custom 'HarnessProbeB.psm1') -Value 'function Get-HarnessProbeB { "b" }'
        Set-Content -LiteralPath (Join-Path $custom 'notes.txt') -Value 'not a module'

        Import-RecipeHarnessCustomModule -YardstickDevPath $script:root

        # A recipe script runs in a new scope, so the functions must be global.
        & ([scriptblock]::Create('Get-HarnessProbeA; Get-HarnessProbeB')) | Should -Be @('a', 'b')
        (Get-Module HarnessProbeA).Path | Should -Be (Join-Path $custom 'HarnessProbeA.psm1')
    }

    It 'does nothing when there is no Modules\Custom folder' {
        New-Item -ItemType Directory -Path $script:root -Force | Out-Null
        { Import-RecipeHarnessCustomModule -YardstickDevPath $script:root } | Should -Not -Throw
    }

    It 'stops when a custom module fails to import' {
        $custom = New-Item -ItemType Directory -Path (Join-Path $script:root 'Modules\Custom') -Force
        Set-Content -LiteralPath (Join-Path $custom 'HarnessProbeA.psm1') -Value 'throw "broken module"'
        { Import-RecipeHarnessCustomModule -YardstickDevPath $script:root } | Should -Throw '*broken module*'
    }
}
