BeforeAll {
    $script:repoRoot = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    Import-Module (Join-Path $script:repoRoot 'Tests\RecipeHarness\RecipeTestSupport.psm1') -Force
}

Describe 'Compare-DetectionValue with versions' {
    It 'treats missing trailing parts as zero (<Actual> <Operator> <Expected>)' -ForEach @(
        @{ Actual = '1.0.9273'; Expected = '1.0.9273.0'; Operator = 'greaterThanOrEqual' }
        @{ Actual = '1.0.9273'; Expected = '1.0.9273.0'; Operator = 'equal' }
        @{ Actual = '1.0.9273.0'; Expected = '1.0.9273'; Operator = 'lessThanOrEqual' }
        @{ Actual = '5'; Expected = '5.0.0.0'; Operator = 'equal' }
        @{ Actual = '2.1'; Expected = '2.1.0'; Operator = 'equal' }
    ) {
        Compare-DetectionValue -Actual $Actual -Expected $Expected -Operator $Operator -Kind version | Should -BeTrue
    }

    It 'still orders different versions (<Actual> <Operator> <Expected>)' -ForEach @(
        @{ Actual = '1.0.9272'; Expected = '1.0.9273.0'; Operator = 'greaterThanOrEqual'; Result = $false }
        @{ Actual = '1.0.9273.1'; Expected = '1.0.9273'; Operator = 'greaterThan'; Result = $true }
        @{ Actual = '1.0.9273'; Expected = '1.0.9273.0'; Operator = 'greaterThan'; Result = $false }
        @{ Actual = '1.0.9273'; Expected = '1.0.9273.0'; Operator = 'notEqual'; Result = $false }
    ) {
        Compare-DetectionValue -Actual $Actual -Expected $Expected -Operator $Operator -Kind version | Should -Be $Result
    }
}

Describe 'ConvertTo-ComparableVersion' {
    It 'pads to four parts' {
        (ConvertTo-ComparableVersion '1.0.9273').ToString() | Should -Be '1.0.9273.0'
        (ConvertTo-ComparableVersion '7').ToString() | Should -Be '7.0.0.0'
    }
}
