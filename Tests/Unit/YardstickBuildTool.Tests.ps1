BeforeAll {
    $Global:LogLocation = $TestDrive
    $Global:LogFile = "test.log"
    Import-Module powershell-yaml -ErrorAction Stop
    Import-Module "$PSScriptRoot\..\..\Modules\YardstickSupport.psm1" -Force

    function New-TestFolder {
        param([string]$Name)
        (New-Item -ItemType Directory -Path (Join-Path $TestDrive "$Name-$([guid]::NewGuid().ToString('N'))")).FullName
    }

    function Get-TextHash {
        param([string]$Text)
        $bytes = [Text.Encoding]::UTF8.GetBytes($Text)
        ([Security.Cryptography.SHA256]::HashData($bytes) | ForEach-Object { $_.ToString('X2') }) -join ''
    }
}

Describe 'Get-YardstickBuildToolName' {
    It 'lists 7zip' {
        Get-YardstickBuildToolName | Should -Contain '7zip'
    }
}

Describe 'Get-YardstickBuildTool' {
    BeforeEach {
        $script:tools = New-TestFolder 'tools'
        $script:installed = New-TestFolder 'installed'
        # A stand-in tool, so no test touches the network or the real 7-Zip.
        InModuleScope YardstickSupport -Parameters @{ Installed = $script:installed; ExeHash = (Get-TextHash 'tool'); DllHash = (Get-TextHash 'codecs'); PayloadHash = (Get-TextHash 'payload') } {
            param($Installed, $ExeHash, $DllHash, $PayloadHash)
            $script:SavedBuildTools = $Script:YardstickBuildTools
            $Script:YardstickBuildTools = [ordered]@{
                'faketool' = [pscustomobject]@{
                    DisplayName      = 'Fake Tool'
                    Executable       = 'yds-fake-tool.exe'
                    Folder           = 'FakeTool'
                    Installed        = @(Join-Path $Installed 'yds-fake-tool.exe')
                    Version          = '1.0'
                    Downloads        = @(@{ File = 'payload.bin'; Uri = 'https://example.invalid/payload.bin'; Sha256 = $PayloadHash })
                    Files            = [ordered]@{ 'yds-fake-tool.exe' = $ExeHash; 'yds-fake-tool.dll' = $DllHash }
                    Unpack           = {
                        param([string]$Work, [string]$Destination)
                        New-Item -ItemType Directory -Path $Destination -Force | Out-Null
                        [IO.File]::WriteAllText((Join-Path $Destination 'yds-fake-tool.exe'), 'tool')
                        [IO.File]::WriteAllText((Join-Path $Destination 'yds-fake-tool.dll'), 'codecs')
                    }
                }
            }
        }
        Mock -ModuleName YardstickSupport Invoke-WebRequest { [IO.File]::WriteAllText($OutFile, 'payload') }
    }

    AfterEach {
        InModuleScope YardstickSupport { $Script:YardstickBuildTools = $script:SavedBuildTools }
    }

    It 'refuses a name it does not know' {
        { Get-YardstickBuildTool -Name 'nope' -ToolsPath $script:tools } | Should -Throw "Unknown build tool 'nope'*"
    }

    It 'matches the name case-insensitively' {
        $path = Get-YardstickBuildTool -Name 'FakeTool' -ToolsPath $script:tools
        $path | Should -Be (Join-Path $script:tools 'FakeTool\1.0\yds-fake-tool.exe')
    }

    It 'uses a copy directly in Tools before an installed one' {
        [IO.File]::WriteAllText((Join-Path $script:tools 'yds-fake-tool.exe'), 'old copy')
        [IO.File]::WriteAllText((Join-Path $script:installed 'yds-fake-tool.exe'), 'installed')
        Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools | Should -Be (Join-Path $script:tools 'yds-fake-tool.exe')
        Should -Invoke -ModuleName YardstickSupport Invoke-WebRequest -Times 0
    }

    It 'uses an installed copy without downloading' {
        [IO.File]::WriteAllText((Join-Path $script:installed 'yds-fake-tool.exe'), 'installed')
        Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools | Should -Be (Join-Path $script:installed 'yds-fake-tool.exe')
        Should -Invoke -ModuleName YardstickSupport Invoke-WebRequest -Times 0
    }

    It 'downloads, checks and unpacks the pinned copy when there is none, then reuses it' {
        $expected = Join-Path $script:tools 'FakeTool\1.0\yds-fake-tool.exe'
        Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools | Should -Be $expected
        Get-Content -LiteralPath $expected -Raw | Should -Be 'tool'
        # The pinned copy wins from now on, even over an installed one.
        [IO.File]::WriteAllText((Join-Path $script:installed 'yds-fake-tool.exe'), 'installed')
        Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools | Should -Be $expected
        Should -Invoke -ModuleName YardstickSupport Invoke-WebRequest -Times 1 -Exactly
        @(Get-ChildItem -LiteralPath (Join-Path $script:tools 'FakeTool') -Force | Where-Object Name -like '*.partial') | Should -BeNullOrEmpty
    }

    It 'refuses a download that does not match its pinned hash and leaves nothing behind' {
        Mock -ModuleName YardstickSupport Invoke-WebRequest { [IO.File]::WriteAllText($OutFile, 'tampered') }
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools } | Should -Throw 'Build machine: Fake Tool is not installed*failed SHA-256 validation*'
        Test-Path -LiteralPath (Join-Path $script:tools 'FakeTool\1.0') | Should -BeFalse
        @(Get-ChildItem -LiteralPath (Join-Path $script:tools 'FakeTool') -Force) | Should -BeNullOrEmpty
    }

    It 'refuses a pinned copy that was changed' {
        New-Item -ItemType Directory -Path (Join-Path $script:tools 'FakeTool\1.0') -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $script:tools 'FakeTool\1.0\yds-fake-tool.exe'), 'changed')
        [IO.File]::WriteAllText((Join-Path $script:tools 'FakeTool\1.0\yds-fake-tool.dll'), 'codecs')
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools } | Should -Throw "Build machine: *does not match the pinned Fake Tool 1.0 release (yds-fake-tool.exe does not match*"
    }

    It 'refuses a pinned copy whose other pinned files were changed or removed' {
        $folder = Join-Path $script:tools 'FakeTool\1.0'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $folder 'yds-fake-tool.exe'), 'tool')
        [IO.File]::WriteAllText((Join-Path $folder 'yds-fake-tool.dll'), 'replaced')
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools } | Should -Throw '*(yds-fake-tool.dll does not match its pinned SHA-256)*'
        Remove-Item -LiteralPath (Join-Path $folder 'yds-fake-tool.dll')
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools } | Should -Throw '*(yds-fake-tool.dll is missing)*'
        Should -Invoke -ModuleName YardstickSupport Invoke-WebRequest -Times 0
    }

    It 'refuses a release that unpacks without one of its pinned files' {
        InModuleScope YardstickSupport {
            $Script:YardstickBuildTools['faketool'].Unpack = {
                param([string]$Work, [string]$Destination)
                New-Item -ItemType Directory -Path $Destination -Force | Out-Null
                [IO.File]::WriteAllText((Join-Path $Destination 'yds-fake-tool.exe'), 'tool')
            }
        }
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools } | Should -Throw '*not the pinned one: yds-fake-tool.dll is missing*'
        Test-Path -LiteralPath (Join-Path $script:tools 'FakeTool\1.0') | Should -BeFalse
    }

    It 'only looks with -NoDownload' {
        { Get-YardstickBuildTool -Name faketool -ToolsPath $script:tools -NoDownload } | Should -Throw 'Build machine: Fake Tool (yds-fake-tool.exe) was not found*'
        Should -Invoke -ModuleName YardstickSupport Invoke-WebRequest -Times 0
    }
}

Describe 'Get-YardstickRecipeBuildTool' {
    It 'lists each declared tool with the recipes that need it' {
        $recipes = New-TestFolder 'recipes'
        Set-Content -LiteralPath (Join-Path $recipes 'ghostscript.yaml') -Value "id: ghostscript`nbuildTools: [7zip]"
        Set-Content -LiteralPath (Join-Path $recipes 'actilife.yaml') -Value "id: actilife`nbuildTools:`n  - 7zip"
        Set-Content -LiteralPath (Join-Path $recipes 'plain.yaml') -Value "id: plain"
        $tools = @(Get-YardstickRecipeBuildTool -RecipesPath $recipes)
        $tools.Count | Should -Be 1
        $tools[0].Name | Should -Be '7zip'
        @($tools[0].Recipes | Sort-Object) | Should -Be @('actilife', 'ghostscript')
    }

    It 'finds quoted keys and flow mappings' {
        $recipes = New-TestFolder 'recipes'
        Set-Content -LiteralPath (Join-Path $recipes 'quoted.yaml') -Value "id: quoted`n`"buildTools`": [7zip]"
        Set-Content -LiteralPath (Join-Path $recipes 'flowbase.yaml') -Value '{"id": "flowbase", "buildTools": ["7zip"]}'
        Set-Content -LiteralPath (Join-Path $recipes 'flowchild.yaml') -Value '{"id": "flowchild", "base": "flowbase"}'
        $tools = @(Get-YardstickRecipeBuildTool -RecipesPath $recipes)
        $tools.Count | Should -Be 1
        @($tools[0].Recipes | Sort-Object) | Should -Be @('flowbase', 'flowchild', 'quoted')
    }

    It 'reads only the first copy of a recipe in more than one recipe folder, as a run does' {
        $first = New-TestFolder 'first'
        $second = New-TestFolder 'second'
        Set-Content -LiteralPath (Join-Path $first 'app.yaml') -Value "id: app"
        Set-Content -LiteralPath (Join-Path $second 'app.yaml') -Value "id: app`nbuildTools: [7zip]"
        @(Get-YardstickRecipeBuildTool -RecipesPath $first, $second) | Should -BeNullOrEmpty
    }

    It 'includes tools inherited from a disabled base recipe' {
        $recipes = New-TestFolder 'recipes'
        New-Item -ItemType Directory -Path (Join-Path $recipes 'Disabled') | Out-Null
        Set-Content -LiteralPath (Join-Path $recipes 'Disabled\family.yaml') -Value "id: family`nbuildTools: [7zip]"
        Set-Content -LiteralPath (Join-Path $recipes 'member.yaml') -Value "id: member`nbase: family"
        $tools = @(Get-YardstickRecipeBuildTool -RecipesPath $recipes)
        $tools.Count | Should -Be 1
        $tools[0].Recipes | Should -Be @('member')
    }

    It 'applies overrides and includes variants' {
        $recipes = New-TestFolder 'recipes'
        Set-Content -LiteralPath (Join-Path $recipes 'plain.yaml') -Value "id: plain`ndisplayName: Plain"
        Set-Content -LiteralPath (Join-Path $recipes 'other.yaml') -Value "id: other`ndisplayName: Other"
        Set-Content -LiteralPath (Join-Path $recipes 'dropped.yaml') -Value "id: dropped`ndisplayName: Dropped`nbuildTools: [7zip]"
        $overrides = @{
            plain        = @{ buildTools = @('7zip') }
            'other-lab'  = @{ variantOf = 'other'; displayName = 'Other (Lab)'; buildTools = @('7zip') }
            dropped      = @{ buildTools = @() }
        }
        $tools = @(Get-YardstickRecipeBuildTool -RecipesPath $recipes -Overrides $overrides)
        $tools.Count | Should -Be 1
        @($tools[0].Recipes | Sort-Object) | Should -Be @('other-lab', 'plain')
    }
}

Describe 'Test-RecipeSchema buildTools' {
    BeforeAll {
        function New-ToolRecipe($BuildTools) {
            @{
                id = 'testapp'; displayName = 'Test App'; detectionType = 'msi'; iconFile = 'testapp.png'
                description = 'A test application'; publisher = 'Test Publisher'
                installScript = 'msiexec /i installer.msi /qn'; uninstallScript = 'msiexec /x {GUID} /qn'
                buildTools = $BuildTools
            }
        }
    }

    It 'accepts a list of known tools without warning about the field' {
        $result = Test-RecipeSchema -Recipe (New-ToolRecipe ([System.Collections.Generic.List[object]]@('7zip'))) -RecipeId 'testapp'
        $result.Errors | Should -BeNullOrEmpty
        $result.Warnings | Where-Object { $_ -match 'buildTools' } | Should -BeNullOrEmpty
    }

    It 'reports an unknown tool' {
        $result = Test-RecipeSchema -Recipe (New-ToolRecipe ([System.Collections.Generic.List[object]]@('winrar'))) -RecipeId 'testapp'
        $result.Errors | Should -Contain "Unknown build tool 'winrar' in 'buildTools'. Known build tools: 7zip"
    }

    It 'reports a single name that is not a list' {
        $result = Test-RecipeSchema -Recipe (New-ToolRecipe '7zip') -RecipeId 'testapp'
        $result.Errors | Should -Contain "Field 'buildTools' must be a list of build tool names, such as [7zip]"
    }
}
