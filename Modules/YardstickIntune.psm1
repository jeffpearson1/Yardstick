Set-StrictMode -Version 3.0

# Every request goes through Invoke-YardstickGraphRequest. Imported here so this
# module works on its own; no -Force, so an already-loaded copy is reused.
Import-Module (Join-Path $PSScriptRoot 'YardstickLog.psm1')
Import-Module (Join-Path $PSScriptRoot 'YardstickGraph.psm1')

function Get-YardstickPropertyValue {
    param($InputObject, [Parameter(Mandatory)][string]$Name)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $null
    }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}

function ConvertTo-YardstickGraphDate {
    <#
    .SYNOPSIS
    Formats a DateTime for Graph, optionally converting it to UTC first.

    .DESCRIPTION
    Graph carries two different kinds of date in this module and they must not
    be serialized the same way.

    Detection rule dates (createdDate/modifiedDate) name a real instant, so the
    host's offset is meaningful and -AsUtc converts before formatting.

    Install time settings do not. Intune stores the literal wall clock an admin
    typed into the portal and tacks a cosmetic Z onto it; when useLocalTime is
    true the client reads it back in its own timezone, and when useLocalTime is
    false it is already UTC. Either way the number is the answer and converting
    it shifts the deployment by the build host's offset - which is how an
    11:00 PM deployment moved 14 days forward came back as 4:00 AM the next day
    on a UTC-5 host. Those callers leave -AsUtc off.

    .PARAMETER AsUtc
    Convert to UTC before formatting. For values that denote an instant rather
    than a wall clock.
    #>
    param(
        [Parameter(Mandatory)][datetime]$InputObject,
        [switch]$AsUtc
    )
    $value = if ($AsUtc) { $InputObject.ToUniversalTime() } else { $InputObject }
    return $value.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [cultureinfo]::InvariantCulture)
}

function ConvertTo-YardstickWallClock {
    <#
    .SYNOPSIS
    Reads a Graph date as the wall clock it displays, with no timezone shift.

    .DESCRIPTION
    The same install time setting reaches us as three different types, and left
    alone each reports a different .Hour for one stored value of "23:00:00Z":

      - PowerShell 7 ConvertFrom-Json yields a DateTime of Kind Utc, hour 23.
      - A [datetime] cast of the raw string reinterprets it into the host's
        timezone, hour 18 on a UTC-5 host.
      - A DateTimeOffset carries the offset separately.

    Returning Kind Unspecified in every case keeps the displayed wall clock and
    stops anything downstream from converting it again.
    #>
    param([Parameter(Mandatory)]$InputObject)
    $value = if ($InputObject -is [datetime]) {
        $InputObject
    }
    elseif ($InputObject -is [datetimeoffset]) {
        $InputObject.DateTime
    }
    else {
        # RoundtripKind honours the trailing Z as "this is already the value"
        # instead of treating it as an instant to be moved into local time.
        [datetime]::Parse([string]$InputObject, [cultureinfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::RoundtripKind)
    }
    return [datetime]::SpecifyKind($value, [System.DateTimeKind]::Unspecified)
}

function New-YardstickWin32AppDetectionRuleFile {
    [CmdletBinding(DefaultParameterSetName = 'Existence')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Existence')][switch]$Existence,
        [Parameter(Mandatory, ParameterSetName = 'DateModified')][switch]$DateModified,
        [Parameter(Mandatory, ParameterSetName = 'DateCreated')][switch]$DateCreated,
        [Parameter(Mandatory, ParameterSetName = 'Version')][switch]$Version,
        [Parameter(Mandatory, ParameterSetName = 'Size')][switch]$Size,
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$FileOrFolder,
        [bool]$Check32BitOn64System = $false,
        [Parameter(Mandatory, ParameterSetName = 'Existence')][ValidateSet('exists', 'doesNotExist')][string]$DetectionType,
        [Parameter(Mandatory, ParameterSetName = 'DateModified')]
        [Parameter(Mandatory, ParameterSetName = 'DateCreated')]
        [Parameter(Mandatory, ParameterSetName = 'Version')]
        [Parameter(Mandatory, ParameterSetName = 'Size')]
        [ValidateSet('equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'lessThanOrEqual', 'lessThan')]
        [string]$Operator,
        [Parameter(Mandatory, ParameterSetName = 'DateModified')]
        [Parameter(Mandatory, ParameterSetName = 'DateCreated')]
        [datetime]$DateTimeValue,
        [Parameter(Mandatory, ParameterSetName = 'Version')][string]$VersionValue,
        [Parameter(Mandatory, ParameterSetName = 'Size')][string]$SizeInMBValue
    )

    $rule = [ordered]@{
        '@odata.type'          = '#microsoft.graph.win32LobAppFileSystemDetection'
        operator               = if ($PSCmdlet.ParameterSetName -eq 'Existence') { 'notConfigured' } else { $Operator }
        detectionValue         = $null
        path                   = $Path
        fileOrFolderName       = $FileOrFolder
        check32BitOn64System   = $Check32BitOn64System
        detectionType          = $DetectionType
    }
    switch ($PSCmdlet.ParameterSetName) {
        'DateModified' { $rule.detectionType = 'modifiedDate'; $rule.detectionValue = ConvertTo-YardstickGraphDate $DateTimeValue -AsUtc }
        'DateCreated'  { $rule.detectionType = 'createdDate';  $rule.detectionValue = ConvertTo-YardstickGraphDate $DateTimeValue -AsUtc }
        'Version'      { $rule.detectionType = 'version';      $rule.detectionValue = $VersionValue }
        'Size'         { $rule.detectionType = 'sizeInMB';     $rule.detectionValue = $SizeInMBValue }
    }
    return $rule
}

function New-YardstickWin32AppDetectionRuleMsi {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ProductCode,
        [ValidateSet('notConfigured', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'lessThanOrEqual', 'lessThan')]
        [string]$ProductVersionOperator = 'notConfigured',
        [string]$ProductVersion = ''
    )
    return [ordered]@{
        '@odata.type'          = '#microsoft.graph.win32LobAppProductCodeDetection'
        productCode            = $ProductCode
        productVersionOperator = $ProductVersionOperator
        productVersion         = $ProductVersion
    }
}

function New-YardstickWin32AppDetectionRuleRegistry {
    [CmdletBinding(DefaultParameterSetName = 'Existence')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Existence')][switch]$Existence,
        [Parameter(Mandatory, ParameterSetName = 'StringComparison')][switch]$StringComparison,
        [Parameter(Mandatory, ParameterSetName = 'IntegerComparison')][switch]$IntegerComparison,
        [Parameter(Mandatory, ParameterSetName = 'VersionComparison')][switch]$VersionComparison,
        [Parameter(Mandatory)][string]$KeyPath,
        [string]$ValueName = $null,
        [bool]$Check32BitOn64System = $false,
        [Parameter(Mandatory, ParameterSetName = 'Existence')][ValidateSet('exists', 'doesNotExist')][string]$DetectionType,
        [Parameter(Mandatory, ParameterSetName = 'StringComparison')][ValidateSet('equal', 'notEqual')][string]$StringComparisonOperator,
        [Parameter(Mandatory, ParameterSetName = 'IntegerComparison')][ValidateSet('equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'lessThanOrEqual', 'lessThan')][string]$IntegerComparisonOperator,
        [Parameter(Mandatory, ParameterSetName = 'VersionComparison')][ValidateSet('equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'lessThanOrEqual', 'lessThan')][string]$VersionComparisonOperator,
        [Parameter(Mandatory, ParameterSetName = 'StringComparison')][string]$StringComparisonValue,
        [Parameter(Mandatory, ParameterSetName = 'IntegerComparison')][string]$IntegerComparisonValue,
        [Parameter(Mandatory, ParameterSetName = 'VersionComparison')][string]$VersionComparisonValue
    )

    $rule = [ordered]@{
        '@odata.type'        = '#microsoft.graph.win32LobAppRegistryDetection'
        operator             = 'notConfigured'
        detectionValue       = $null
        keyPath              = $KeyPath
        valueName            = $ValueName
        check32BitOn64System = $Check32BitOn64System
        detectionType        = $DetectionType
    }
    switch ($PSCmdlet.ParameterSetName) {
        'StringComparison'  { $rule.operator = $StringComparisonOperator;  $rule.detectionValue = $StringComparisonValue;  $rule.detectionType = 'string' }
        'IntegerComparison' { $rule.operator = $IntegerComparisonOperator; $rule.detectionValue = $IntegerComparisonValue; $rule.detectionType = 'integer' }
        'VersionComparison' { $rule.operator = $VersionComparisonOperator; $rule.detectionValue = $VersionComparisonValue; $rule.detectionType = 'version' }
    }
    return $rule
}

function New-YardstickWin32AppDetectionRuleScript {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ScriptFile,
        [bool]$EnforceSignatureCheck = $false,
        [bool]$RunAs32Bit = $false
    )
    if (-not (Test-Path -LiteralPath $ScriptFile -PathType Leaf)) { throw "Detection script does not exist: $ScriptFile" }
    $content = Get-Content -LiteralPath $ScriptFile -Raw -Encoding UTF8
    return [ordered]@{
        '@odata.type'         = '#microsoft.graph.win32LobAppPowerShellScriptDetection'
        enforceSignatureCheck = $EnforceSignatureCheck
        runAs32Bit             = $RunAs32Bit
        scriptContent          = [convert]::ToBase64String([text.encoding]::UTF8.GetBytes($content))
    }
}

function New-YardstickWin32AppRequirementRule {
    [CmdletBinding()]
    param(
        [ValidateSet('none', 'x64', 'x86', 'arm64', 'x64x86', 'AllWithARM64')]
        [string]$Architecture = 'none',
        [Parameter(Mandatory)]
        [ValidateSet('W10_1607', 'W10_1703', 'W10_1709', 'W10_1803', 'W10_1809', 'W10_1903', 'W10_1909', 'W10_2004', 'W10_20H2', 'W10_21H1', 'W10_21H2', 'W10_22H2', 'W11_21H2', 'W11_22H2', 'W11_23H2', 'W11_24H2')]
        [Alias('MinimumSupportedOperatingSystem')]
        [string]$MinimumSupportedWindowsRelease,
        [int]$MinimumFreeDiskSpaceInMB,
        [int]$MinimumMemoryInMB,
        [int]$MinimumNumberOfProcessors,
        [int]$MinimumCPUSpeedInMHz
    )
    $architectures = @{ none = $null; x64 = 'x64'; x86 = 'x86'; arm64 = 'arm64'; x64x86 = 'x64,x86'; AllWithARM64 = 'x64,x86,arm64' }
    $releases = @{
        W10_1607 = '1607'; W10_1703 = '1703'; W10_1709 = '1709'; W10_1803 = '1803'; W10_1809 = '1809'
        W10_1903 = '1903'; W10_1909 = '1909'; W10_2004 = '2004'; W10_20H2 = '2H20'; W10_21H1 = '21H1'
        W10_21H2 = 'Windows10_21H2'; W10_22H2 = 'Windows10_22H2'; W11_21H2 = 'Windows11_21H2'
        W11_22H2 = 'Windows11_22H2'; W11_23H2 = 'Windows11_23H2'; W11_24H2 = 'Windows11_24H2'
    }
    $rule = [ordered]@{
        allowedArchitectures              = $architectures[$Architecture]
        applicableArchitectures           = 'none'
        minimumSupportedWindowsRelease    = $releases[$MinimumSupportedWindowsRelease]
    }
    foreach ($entry in @(
        @{ Name = 'minimumFreeDiskSpaceInMB'; Value = $MinimumFreeDiskSpaceInMB; Bound = 'MinimumFreeDiskSpaceInMB' }
        @{ Name = 'minimumMemoryInMB'; Value = $MinimumMemoryInMB; Bound = 'MinimumMemoryInMB' }
        @{ Name = 'minimumNumberOfProcessors'; Value = $MinimumNumberOfProcessors; Bound = 'MinimumNumberOfProcessors' }
        @{ Name = 'minimumCpuSpeedInMHz'; Value = $MinimumCPUSpeedInMHz; Bound = 'MinimumCPUSpeedInMHz' }
    )) {
        if ($PSBoundParameters.ContainsKey($entry.Bound)) { $rule[$entry.Name] = $entry.Value }
    }
    return $rule
}

function New-YardstickWin32AppIcon {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$FilePath)
    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) { throw "Icon does not exist: $FilePath" }
    $extension = [io.path]::GetExtension($FilePath).ToLowerInvariant()
    if ($extension -notin '.png', '.jpg', '.jpeg') { throw "Unsupported icon extension '$extension'." }
    return [ordered]@{
        type  = if ($extension -eq '.png') { 'image/png' } else { 'image/jpeg' }
        value = [convert]::ToBase64String([io.file]::ReadAllBytes((Resolve-Path -LiteralPath $FilePath).ProviderPath))
    }
}

function Get-YardstickHttpStatusCode {
    param([Parameter(Mandatory)]$ErrorRecord)
    try {
        $response = $ErrorRecord.Exception.Response
        if ($null -eq $response) { return $null }
        return [int]$response.StatusCode
    } catch {
        return $null
    }
}

function Get-YardstickWin32App {
    [CmdletBinding(DefaultParameterSetName = 'Default')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'DisplayName')][string]$DisplayName,
        [Parameter(Mandatory, ParameterSetName = 'ID')][string]$ID,
        # Return $null instead of throwing when the app does not exist (404).
        [Parameter(ParameterSetName = 'ID')][switch]$AllowMissing
    )
    if ($PSCmdlet.ParameterSetName -eq 'ID') {
        try {
            return Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$ID"
        } catch {
            if ($AllowMissing -and (Get-YardstickHttpStatusCode -ErrorRecord $_) -eq 404) { return $null }
            throw
        }
    }
    $win32Filter = "isof('microsoft.graph.win32LobApp')"
    if ($PSCmdlet.ParameterSetName -eq 'DisplayName') {
        # One exact name per request. Graph answers displayName eq like an indexed
        # lookup (about a second, even while Intune is degraded), whereas
        # contains(), startswith(), OR-chained names and unpaged lists make Intune
        # read its whole catalog and time out with 504 when it is slow. Exact
        # matching is case-sensitive; Get-SameAppAllVersions covers casing drift.
        $quotedName = [uri]::EscapeDataString($DisplayName.Replace("'", "''"))
        $apps = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps?`$filter=$win32Filter and displayName eq '$quotedName'")
        # $filter on mobileApps is not documented by Microsoft, so never rely on it
        # having been applied: keep only the exact name.
        return @($apps | Where-Object { $_.displayName -ceq $DisplayName })
    }
    # The whole Win32 list. Pages of 100 keep each request well inside the gateway
    # timeout; a single page of ~1000 apps (about 3 MB) failed with 504 under load.
    return @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps?`$filter=$win32Filter&`$top=100")
}

function Set-YardstickWin32App {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ID,
        [string]$DisplayName,
        [string]$Description,
        [string]$Publisher,
        [string]$AppVersion,
        [string]$Owner,
        [string]$InstallCommandLine,
        [string]$UninstallCommandLine,
        [bool]$AllowAvailableUninstall
    )
    $body = [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp' }
    $map = @{
        DisplayName = 'displayName'; Description = 'description'; Publisher = 'publisher'; AppVersion = 'displayVersion'
        Owner = 'owner'; InstallCommandLine = 'installCommandLine'; UninstallCommandLine = 'uninstallCommandLine'
        AllowAvailableUninstall = 'allowAvailableUninstall'
    }
    foreach ($name in $map.Keys) {
        if ($PSBoundParameters.ContainsKey($name)) { $body[$map[$name]] = $PSBoundParameters[$name] }
    }
    Invoke-YardstickGraphRequest -ApiVersion beta -Method Patch -Resource "deviceAppManagement/mobileApps/$ID" -Body $body | Out-Null
    return Get-YardstickWin32App -ID $ID
}

function Remove-YardstickWin32App {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID)
    Invoke-YardstickGraphRequest -ApiVersion beta -Method Delete -Resource "deviceAppManagement/mobileApps/$ID" | Out-Null
}

function Get-YardstickWin32AppAssignment {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID)
    $app = Get-YardstickWin32App -ID $ID
    foreach ($assignment in @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$ID/assignments")) {
        $target = Get-YardstickPropertyValue $assignment 'target'
        $settings = Get-YardstickPropertyValue $assignment 'settings'
        $targetType = Get-YardstickPropertyValue $target '@odata.type'
        [pscustomobject]@{
            ID                           = Get-YardstickPropertyValue $assignment 'id'
            Type                         = $targetType
            AppName                      = Get-YardstickPropertyValue $app 'displayName'
            FilterID                     = Get-YardstickPropertyValue $target 'deviceAndAppManagementAssignmentFilterId'
            FilterType                   = Get-YardstickPropertyValue $target 'deviceAndAppManagementAssignmentFilterType'
            GroupID                      = Get-YardstickPropertyValue $target 'groupId'
            GroupName                    = $null
            Intent                       = Get-YardstickPropertyValue $assignment 'intent'
            GroupMode                    = if ($targetType -eq '#microsoft.graph.exclusionGroupAssignmentTarget') { 'Exclude' } elseif ($targetType -eq '#microsoft.graph.groupAssignmentTarget') { 'Include' } else { $null }
            DeliveryOptimizationPriority = Get-YardstickPropertyValue $settings 'deliveryOptimizationPriority'
            Notifications                = Get-YardstickPropertyValue $settings 'notifications'
            RestartSettings              = Get-YardstickPropertyValue $settings 'restartSettings'
            InstallTimeSettings          = Get-YardstickPropertyValue $settings 'installTimeSettings'
        }
    }
}

function New-YardstickAssignmentBody {
    param(
        [Parameter(Mandatory)][string]$TargetType,
        [string]$GroupID,
        [Parameter(Mandatory)][string]$Intent,
        [string]$Notification = 'showAll',
        [datetime]$AvailableTime,
        [datetime]$DeadlineTime,
        [bool]$UseLocalTime = $false,
        [string]$DeliveryOptimizationPriority = 'notConfigured',
        [object]$RestartSettings,
        [string]$FilterID,
        [string]$FilterMode = 'Include'
    )
    $target = [ordered]@{
        '@odata.type' = $TargetType
        deviceAndAppManagementAssignmentFilterId = if ($FilterID) { $FilterID } else { $null }
        deviceAndAppManagementAssignmentFilterType = if ($FilterID) { $FilterMode.ToLowerInvariant() } else { 'none' }
    }
    if ($GroupID) { $target.groupId = $GroupID }
    $body = [ordered]@{
        '@odata.type' = '#microsoft.graph.mobileAppAssignment'
        intent        = $Intent
        target        = $target
        settings      = $null
    }
    if ($TargetType -ne '#microsoft.graph.exclusionGroupAssignmentTarget') {
        $body.settings = [ordered]@{
            '@odata.type'                 = '#microsoft.graph.win32LobAppAssignmentSettings'
            notifications                 = $Notification
            restartSettings               = $RestartSettings
            deliveryOptimizationPriority  = $DeliveryOptimizationPriority
            installTimeSettings           = $null
        }
        if ($PSBoundParameters.ContainsKey('AvailableTime') -or $PSBoundParameters.ContainsKey('DeadlineTime')) {
            # No -AsUtc: Intune stores these as the wall clock the admin sees,
            # not as an instant. See ConvertTo-YardstickGraphDate.
            $body.settings.installTimeSettings = [ordered]@{
                useLocalTime     = $UseLocalTime
                startDateTime    = if ($PSBoundParameters.ContainsKey('AvailableTime')) { ConvertTo-YardstickGraphDate $AvailableTime } else { $null }
                deadlineDateTime = if ($PSBoundParameters.ContainsKey('DeadlineTime')) { ConvertTo-YardstickGraphDate $DeadlineTime } else { $null }
            }
        }
    }
    return $body
}

function Add-YardstickWin32AppAssignment {
    param(
        [Parameter(Mandatory)][string]$ID,
        [Parameter(Mandatory)][string]$TargetType,
        [string]$GroupID,
        [Parameter(Mandatory)][string]$Intent,
        [string]$Notification = 'showAll',
        [datetime]$AvailableTime,
        [datetime]$DeadlineTime,
        [bool]$UseLocalTime = $false,
        [string]$DeliveryOptimizationPriority = 'notConfigured',
        [object]$RestartSettings,
        [string]$FilterID,
        [string]$FilterMode = 'Include'
    )
    $bodyParams = @{
        TargetType = $TargetType; GroupID = $GroupID; Intent = $Intent; Notification = $Notification
        UseLocalTime = $UseLocalTime; DeliveryOptimizationPriority = $DeliveryOptimizationPriority
        RestartSettings = $RestartSettings; FilterID = $FilterID; FilterMode = $FilterMode
    }
    if ($PSBoundParameters.ContainsKey('AvailableTime')) { $bodyParams.AvailableTime = $AvailableTime }
    if ($PSBoundParameters.ContainsKey('DeadlineTime')) { $bodyParams.DeadlineTime = $DeadlineTime }
    $body = New-YardstickAssignmentBody @bodyParams
    try {
        return Invoke-YardstickGraphRequest -ApiVersion beta -Method Post -Resource "deviceAppManagement/mobileApps/$ID/assignments" -Body $body
    } catch {
        # Intune answers a duplicate target/intent pair with a BadRequest instead of returning the
        # existing assignment, so resolve it here and keep the add idempotent for callers.
        # The service text lives in ErrorDetails, which is what the error record stringifies to.
        $errorText = @("$_", $_.Exception.Message) -join ' '
        if ($errorText -notmatch 'MobileApp Assignment already exists') { throw }
        $existing = @(Get-YardstickWin32AppAssignmentMatch -ID $ID -TargetType $TargetType -GroupID $GroupID -Intent $Intent -FilterID $FilterID -FilterMode $FilterMode)
        if ($existing.Count -eq 0) { throw }
        return $existing[0]
    }
}

function Get-YardstickWin32AppAssignmentMatch {
    param(
        [Parameter(Mandatory)][string]$ID,
        [Parameter(Mandatory)][string]$TargetType,
        [string]$GroupID,
        [Parameter(Mandatory)][string]$Intent,
        [string]$FilterID,
        [string]$FilterMode = 'Include'
    )
    $expectedFilterID = if ($FilterID) { $FilterID } else { '' }
    $expectedFilterMode = if ($expectedFilterID) { $FilterMode.ToLowerInvariant() } else { 'none' }
    return @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$ID/assignments" | Where-Object {
        $target = Get-YardstickPropertyValue $_ 'target'
        $existingFilterID = Get-YardstickPropertyValue $target 'deviceAndAppManagementAssignmentFilterId'
        $existingFilterMode = Get-YardstickPropertyValue $target 'deviceAndAppManagementAssignmentFilterType'
        $existingFilterID = if ($existingFilterID) { $existingFilterID } else { '' }
        $existingFilterMode = if ($existingFilterID) { ([string]$existingFilterMode).ToLowerInvariant() } else { 'none' }
        ((Get-YardstickPropertyValue $_ 'intent') -eq $Intent) -and
        ((Get-YardstickPropertyValue $target '@odata.type') -eq $TargetType) -and
        ((-not $GroupID) -or ((Get-YardstickPropertyValue $target 'groupId') -eq $GroupID)) -and
        ($existingFilterID -eq $expectedFilterID) -and
        ($existingFilterMode -eq $expectedFilterMode)
    })
}

function Add-YardstickWin32AppAssignmentGroup {
    [CmdletBinding(DefaultParameterSetName = 'GroupInclude')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'GroupInclude')][switch]$Include,
        [Parameter(Mandatory, ParameterSetName = 'GroupExclude')][switch]$Exclude,
        [Parameter(Mandatory)][string]$ID,
        [Parameter(Mandatory)][string]$GroupID,
        [Parameter(Mandatory)][ValidateSet('required', 'available', 'uninstall')][string]$Intent,
        [string]$Notification = 'showAll',
        [datetime]$AvailableTime,
        [datetime]$DeadlineTime,
        [bool]$UseLocalTime = $false,
        [string]$DeliveryOptimizationPriority = 'notConfigured',
        [object]$RestartSettings,
        [string]$FilterName,
        [string]$FilterID,
        [ValidateSet('Include', 'Exclude', 'include', 'exclude')][string]$FilterMode = 'Include'
    )
    if ($FilterName -and -not $FilterID) {
        $filters = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource 'deviceManagement/assignmentFilters')
        $FilterID = @($filters | Where-Object displayName -eq $FilterName | Select-Object -ExpandProperty id) | Select-Object -First 1
        if (-not $FilterID) { throw "Assignment filter '$FilterName' was not found." }
    }
    $params = @{
        ID = $ID; GroupID = $GroupID; Intent = $Intent; Notification = $Notification; UseLocalTime = $UseLocalTime
        DeliveryOptimizationPriority = $DeliveryOptimizationPriority; RestartSettings = $RestartSettings; FilterID = $FilterID; FilterMode = $FilterMode
        TargetType = if ($Exclude) { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
    }
    if ($PSBoundParameters.ContainsKey('AvailableTime')) { $params.AvailableTime = $AvailableTime }
    if ($PSBoundParameters.ContainsKey('DeadlineTime')) { $params.DeadlineTime = $DeadlineTime }
    return Add-YardstickWin32AppAssignment @params
}

function Add-YardstickWin32AppAssignmentAllDevices {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ID,
        [Parameter(Mandatory)][ValidateSet('required', 'available', 'uninstall')][string]$Intent,
        [string]$Notification = 'showAll', [datetime]$AvailableTime, [datetime]$DeadlineTime,
        [bool]$UseLocalTime = $false, [string]$DeliveryOptimizationPriority = 'notConfigured', [object]$RestartSettings,
        [string]$FilterName, [string]$FilterID, [string]$FilterMode = 'Include'
    )
    if ($FilterName -and -not $FilterID) {
        $FilterID = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource 'deviceManagement/assignmentFilters' | Where-Object displayName -eq $FilterName | Select-Object -ExpandProperty id) | Select-Object -First 1
        if (-not $FilterID) { throw "Assignment filter '$FilterName' was not found." }
    }
    $params = @{ ID = $ID; TargetType = '#microsoft.graph.allDevicesAssignmentTarget'; Intent = $Intent; Notification = $Notification; UseLocalTime = $UseLocalTime; DeliveryOptimizationPriority = $DeliveryOptimizationPriority; RestartSettings = $RestartSettings; FilterID = $FilterID; FilterMode = $FilterMode }
    if ($PSBoundParameters.ContainsKey('AvailableTime')) { $params.AvailableTime = $AvailableTime }
    if ($PSBoundParameters.ContainsKey('DeadlineTime')) { $params.DeadlineTime = $DeadlineTime }
    return Add-YardstickWin32AppAssignment @params
}

function Add-YardstickWin32AppAssignmentAllUsers {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ID,
        [Parameter(Mandatory)][ValidateSet('required', 'available', 'uninstall')][string]$Intent,
        [string]$Notification = 'showAll', [datetime]$AvailableTime, [datetime]$DeadlineTime,
        [bool]$UseLocalTime = $false, [string]$DeliveryOptimizationPriority = 'notConfigured', [object]$RestartSettings,
        [string]$FilterName, [string]$FilterID, [string]$FilterMode = 'Include'
    )
    if ($FilterName -and -not $FilterID) {
        $FilterID = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource 'deviceManagement/assignmentFilters' | Where-Object displayName -eq $FilterName | Select-Object -ExpandProperty id) | Select-Object -First 1
        if (-not $FilterID) { throw "Assignment filter '$FilterName' was not found." }
    }
    $params = @{ ID = $ID; TargetType = '#microsoft.graph.allLicensedUsersAssignmentTarget'; Intent = $Intent; Notification = $Notification; UseLocalTime = $UseLocalTime; DeliveryOptimizationPriority = $DeliveryOptimizationPriority; RestartSettings = $RestartSettings; FilterID = $FilterID; FilterMode = $FilterMode }
    if ($PSBoundParameters.ContainsKey('AvailableTime')) { $params.AvailableTime = $AvailableTime }
    if ($PSBoundParameters.ContainsKey('DeadlineTime')) { $params.DeadlineTime = $DeadlineTime }
    return Add-YardstickWin32AppAssignment @params
}

function Remove-YardstickAssignmentsByTarget {
    param([string]$ID, [string]$TargetType, [string]$GroupID, [string]$AssignmentID)
    if ($AssignmentID) {
        Invoke-YardstickGraphRequest -ApiVersion beta -Method Delete -Resource "deviceAppManagement/mobileApps/$ID/assignments/$AssignmentID" | Out-Null
        return
    }
    foreach ($assignment in @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$ID/assignments")) {
        # All Devices and All Users targets have no groupId, and reading a missing
        # property throws under StrictMode, so go through Get-YardstickPropertyValue.
        $target = Get-YardstickPropertyValue $assignment 'target'
        if ($GroupID) {
            if ((Get-YardstickPropertyValue $target 'groupId') -ne $GroupID) { continue }
        } elseif ((Get-YardstickPropertyValue $target '@odata.type') -ne $TargetType) { continue }
        Invoke-YardstickGraphRequest -ApiVersion beta -Method Delete -Resource "deviceAppManagement/mobileApps/$ID/assignments/$($assignment.id)" | Out-Null
    }
}

function Remove-YardstickWin32AppAssignmentGroup {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][string]$GroupID, [string]$AssignmentID)
    Remove-YardstickAssignmentsByTarget -ID $ID -GroupID $GroupID -AssignmentID $AssignmentID
}
function Remove-YardstickWin32AppAssignmentAllDevices {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [string]$AssignmentID)
    Remove-YardstickAssignmentsByTarget -ID $ID -TargetType '#microsoft.graph.allDevicesAssignmentTarget' -AssignmentID $AssignmentID
}
function Remove-YardstickWin32AppAssignmentAllUsers {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [string]$AssignmentID)
    Remove-YardstickAssignmentsByTarget -ID $ID -TargetType '#microsoft.graph.allLicensedUsersAssignmentTarget' -AssignmentID $AssignmentID
}

function Remove-YardstickWin32AppAssignment {
    [CmdletBinding(DefaultParameterSetName = 'ID')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ID')][string]$ID,
        [Parameter(Mandatory, ParameterSetName = 'DisplayName')][string]$DisplayName
    )
    $apps = if ($PSCmdlet.ParameterSetName -eq 'DisplayName') { @(Get-YardstickWin32App -DisplayName $DisplayName) } else { @(Get-YardstickWin32App -ID $ID) }
    foreach ($app in $apps) {
        foreach ($assignment in @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$($app.id)/assignments")) {
            Invoke-YardstickGraphRequest -ApiVersion beta -Method Delete -Resource "deviceAppManagement/mobileApps/$($app.id)/assignments/$($assignment.id)" | Out-Null
        }
    }
}

function Get-YardstickWin32AppRelationship {
    param([Parameter(Mandatory)][string]$ID, [string]$ODataType)
    $relationships = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$ID/relationships")
    if ($ODataType) { return @($relationships | Where-Object { $_.'@odata.type' -eq $ODataType }) }
    return $relationships
}

function Get-YardstickWin32AppDependency { [CmdletBinding()] param([Parameter(Mandatory)][string]$ID) return @(Get-YardstickWin32AppRelationship -ID $ID -ODataType '#microsoft.graph.mobileAppDependency') }
function Get-YardstickWin32AppSupersedence { [CmdletBinding()] param([Parameter(Mandatory)][string]$ID) return @(Get-YardstickWin32AppRelationship -ID $ID -ODataType '#microsoft.graph.mobileAppSupersedence') }

function New-YardstickWin32AppDependency {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][ValidateSet('AutoInstall', 'Detect')][string]$DependencyType)
    if (-not (Get-YardstickWin32App -ID $ID -AllowMissing)) { return $null }
    return [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; dependencyType = $DependencyType.ToLowerInvariant(); targetId = $ID }
}

function New-YardstickWin32AppSupersedence {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][ValidateSet('Replace', 'Update')][string]$SupersedenceType)
    if (-not (Get-YardstickWin32App -ID $ID -AllowMissing)) { return $null }
    return [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppSupersedence'; supersedenceType = $SupersedenceType.ToLowerInvariant(); targetId = $ID }
}

function Set-YardstickWin32AppRelationships {
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Relationships)
    Invoke-YardstickGraphRequest -ApiVersion beta -Method Post -Resource "deviceAppManagement/mobileApps/$ID/updateRelationships" -Body @{ relationships = @($Relationships) } | Out-Null
}

function Add-YardstickWin32AppDependency {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][object[]]$Dependency)
    $supersedence = @(Get-YardstickWin32AppSupersedence -ID $ID | Where-Object { $targetType = Get-YardstickPropertyValue $_ 'targetType'; ($targetType -eq 'child') -or (-not $targetType) })
    Set-YardstickWin32AppRelationships -ID $ID -Relationships (@($Dependency) + $supersedence)
}

function Add-YardstickWin32AppSupersedence {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID, [Parameter(Mandatory)][object[]]$Supersedence)
    $dependencies = @(Get-YardstickWin32AppDependency -ID $ID | Where-Object { $targetType = Get-YardstickPropertyValue $_ 'targetType'; ($targetType -eq 'child') -or (-not $targetType) })
    Set-YardstickWin32AppRelationships -ID $ID -Relationships (@($Supersedence) + $dependencies)
}

function Remove-YardstickWin32AppDependency {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID)
    $supersedence = @(Get-YardstickWin32AppSupersedence -ID $ID | Where-Object { $targetType = Get-YardstickPropertyValue $_ 'targetType'; ($targetType -eq 'child') -or (-not $targetType) })
    Set-YardstickWin32AppRelationships -ID $ID -Relationships $supersedence
}

function Remove-YardstickWin32AppSupersedence {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ID)
    $dependencies = @(Get-YardstickWin32AppDependency -ID $ID | Where-Object { $targetType = Get-YardstickPropertyValue $_ 'targetType'; ($targetType -eq 'child') -or (-not $targetType) })
    Set-YardstickWin32AppRelationships -ID $ID -Relationships $dependencies
}

function Resolve-YardstickIntuneWinAppUtil {
    [CmdletBinding()]
    param([string]$ToolsPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'Tools'))

    $toolPath = Join-Path $ToolsPath 'IntuneWinAppUtil.exe'
    $expectedHash = 'C1BA45B5CB939E84AF064BB7FF4B38FB3DFE33C8DC1078FD9B157672EAE671F6'
    if (Test-Path -LiteralPath $toolPath -PathType Leaf) {
        $actualHash = (Get-FileHash -LiteralPath $toolPath -Algorithm SHA256).Hash
        if ($actualHash -eq $expectedHash) { return $toolPath }
        throw "IntuneWinAppUtil.exe at '$toolPath' does not match the pinned Microsoft release hash."
    }
    if (-not (Test-Path -LiteralPath $ToolsPath)) { New-Item -ItemType Directory -Path $ToolsPath -Force | Out-Null }
    $downloadPath = "$toolPath.download"
    $downloadUri = 'https://raw.githubusercontent.com/microsoft/Microsoft-Win32-Content-Prep-Tool/1d6cfcbdf8c28edc596337031f74df951f38f718/IntuneWinAppUtil.exe'
    try {
        # Timeouts explicitly: module session state does not inherit the runner's
        # global PSDefaultParameterValues. -TimeoutSec bounds the wait for response
        # headers and -OperationTimeoutSeconds the gap between body reads, so neither
        # can truncate a slow download that is still moving. -OperationTimeoutSeconds
        # only exists from PowerShell 7.4, and Yardstick still supports 7.0, where
        # passing it would fail before any request is made.
        $timeouts = @{ TimeoutSec = 120 }
        if ($PSVersionTable.PSVersion -ge [version]'7.4') { $timeouts['OperationTimeoutSeconds'] = 120 }
        Invoke-WebRequest -Uri $downloadUri -OutFile $downloadPath -UseBasicParsing @timeouts -ErrorAction Stop
        $actualHash = (Get-FileHash -LiteralPath $downloadPath -Algorithm SHA256).Hash
        if ($actualHash -ne $expectedHash) { throw "Downloaded IntuneWinAppUtil.exe failed SHA-256 validation." }
        Move-Item -LiteralPath $downloadPath -Destination $toolPath -Force
    } finally {
        if (Test-Path -LiteralPath $downloadPath) { Remove-Item -LiteralPath $downloadPath -Force }
    }
    return $toolPath
}

function ConvertTo-YardstickExitCodeText {
    <#
    .SYNOPSIS
        Renders a process exit code as decimal plus hex and, for Win32 or HRESULT
        values, the Windows message: -2147024891 -> "-2147024891 (0x80070005: Access is denied)".
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$ExitCode)
    $hex = '0x{0:X8}' -f $ExitCode
    $win32 = if (($ExitCode -band 0xFFFF0000) -eq 0x80070000) { $ExitCode -band 0xFFFF } elseif ($ExitCode -ge 0 -and $ExitCode -lt 65536) { $ExitCode } else { $null }
    $message = $null
    if ($null -ne $win32 -and $win32 -ne 0) {
        $text = ([ComponentModel.Win32Exception]::new([int]$win32)).Message
        if ($text -and $text -notmatch '^Unknown error') { $message = $text }
    }
    if ($message) { return "$ExitCode ($hex`: $message)" }
    return "$ExitCode ($hex)"
}

function Remove-YardstickIntuneWinTemp {
    <#
    .SYNOPSIS
        Deletes the %TEMP%\<guid>\IntuneWinPackage staging folders IntuneWinAppUtil.exe
        leaves behind when it fails (each is the full, encrypted payload).
    .DESCRIPTION
        Only folders named like a GUID whose sole child is IntuneWinPackage are touched.
        Select them with -OlderThanMinutes (stale orphans, safe while another packager
        runs) and/or -CreatedAfter (everything one failed run just made).
    #>
    [CmdletBinding()]
    param(
        [int]$OlderThanMinutes = -1,
        [datetime]$CreatedAfter
    )
    $guid = '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'
    $removed = 0
    foreach ($dir in @(Get-ChildItem -LiteralPath $env:TEMP -Directory -ErrorAction SilentlyContinue | Where-Object Name -match $guid)) {
        $children = @(Get-ChildItem -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue)
        if ($children.Count -ne 1 -or $children[0].Name -ne 'IntuneWinPackage') { continue }
        $selected = $false
        if ($OlderThanMinutes -ge 0 -and $dir.LastWriteTime -lt (Get-Date).AddMinutes(-$OlderThanMinutes)) { $selected = $true }
        if ($PSBoundParameters.ContainsKey('CreatedAfter') -and $dir.CreationTime -ge $CreatedAfter) { $selected = $true }
        if (-not $selected) { continue }
        try { Remove-Item -LiteralPath $dir.FullName -Recurse -Force -ErrorAction Stop; $removed++ } catch {
            Write-YardstickIntuneLog "Could not remove leftover packager folder '$($dir.FullName)': $($_.Exception.Message)" -Level Warning
        }
    }
    return $removed
}

function New-YardstickWin32AppPackage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [Parameter(Mandatory)][string]$SetupFile,
        [Parameter(Mandatory)][string]$OutputFolder,
        [switch]$Force,
        [string]$IntuneWinAppUtilPath,
        # 0 waits indefinitely, which is what -Wait used to do. Callers should pass
        # the packagingTimeoutMinutes preference instead.
        [ValidateRange(0, 1440)]
        [int]$TimeoutMinutes = 30,
        # Where to keep the packager's own output plus the launch context. Failures
        # always quote the tail of the output in the exception; this keeps the whole thing.
        [string]$LogPath
    )
    if (-not (Test-Path -LiteralPath $SourceFolder -PathType Container)) { throw "Source folder does not exist: $SourceFolder" }
    if (-not (Test-Path -LiteralPath (Join-Path $SourceFolder $SetupFile) -PathType Leaf)) { throw "Setup file '$SetupFile' does not exist in '$SourceFolder'." }
    if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }
    if (-not $IntuneWinAppUtilPath) { $IntuneWinAppUtilPath = Resolve-YardstickIntuneWinAppUtil }
    if (-not (Test-Path -LiteralPath $IntuneWinAppUtilPath -PathType Leaf)) { throw "IntuneWinAppUtil.exe does not exist: $IntuneWinAppUtilPath" }

    $packagePath = Join-Path $OutputFolder "$([io.path]::GetFileNameWithoutExtension($SetupFile)).intunewin"
    if ((Test-Path -LiteralPath $packagePath) -and -not $Force) {
        return [pscustomobject]@{ Name = [io.path]::GetFileName($packagePath); Path = $packagePath }
    }
    $arguments = @('-c', ('"{0}"' -f $SourceFolder), '-s', ('"{0}"' -f $SetupFile), '-o', ('"{0}"' -f $OutputFolder), '-q')
    # Give the tool its own console. Shared via -NoNewWindow, its progress-bar cursor
    # writes can leave our console handle unusable and every later Write-Host throws.
    #
    # -PassThru without -Wait, then an explicit bounded WaitForExit: IntuneWinAppUtil
    # compresses large payloads and has been seen to sit on a locked source file, and
    # a plain -Wait gives the runner no way out of that.
    $launchedAt = (Get-Date).AddSeconds(-5)
    $stdoutPath = Join-Path $env:TEMP "iwau-$([guid]::NewGuid().ToString('N')).out.txt"
    $stderrPath = Join-Path $env:TEMP "iwau-$([guid]::NewGuid().ToString('N')).err.txt"
    # Launch context, so a failure that only happens in some sessions or launch modes
    # can be told apart from a bad payload without reproducing it by hand.
    $toolHash = try { (Get-FileHash -LiteralPath $IntuneWinAppUtilPath -Algorithm SHA256 -ErrorAction Stop).Hash } catch { 'unavailable' }
    $context = @(
        "Started   : $((Get-Date).ToString('o'))"
        "Tool      : $IntuneWinAppUtilPath (SHA256 $toolHash)"
        "Arguments : $($arguments -join ' ')"
        "Launch    : Start-Process -WindowStyle Hidden, output redirected (UseShellExecute=false)"
        "User      : $env:USERDOMAIN\$env:USERNAME, session $([Diagnostics.Process]::GetCurrentProcess().SessionId), PID $PID"
        "TEMP      : $env:TEMP"
        "Source    : $SourceFolder"
        "Output    : $OutputFolder"
    )
    $process = Start-Process -FilePath $IntuneWinAppUtilPath -ArgumentList $arguments -PassThru -WindowStyle Hidden `
        -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
    $failure = $null
    $exitCode = $null
    if ($TimeoutMinutes -gt 0) {
        if (-not $process.WaitForExit($TimeoutMinutes * 60 * 1000)) {
            try { Stop-Process -Id $process.Id -Force -ErrorAction Stop } catch {
                Write-YardstickIntuneLog "Could not kill the stalled IntuneWinAppUtil.exe (PID $($process.Id)): $($_.Exception.Message)" -Level Warning
            }
            $failure = "IntuneWinAppUtil.exe did not finish within $TimeoutMinutes minute(s) and was terminated."
        }
    } else {
        $process.WaitForExit()
    }
    if (-not $failure) {
        $exitCode = $process.ExitCode
        if ($exitCode -ne 0) {
            $failure = "IntuneWinAppUtil.exe exited with code $(ConvertTo-YardstickExitCodeText -ExitCode $exitCode)."
        } elseif (-not (Test-Path -LiteralPath $packagePath -PathType Leaf)) {
            $failure = "IntuneWinAppUtil.exe did not create the expected package: $packagePath"
        }
    }
    $output = @(
        foreach ($file in $stdoutPath, $stderrPath) {
            if (Test-Path -LiteralPath $file -PathType Leaf) { Get-Content -LiteralPath $file -ErrorAction SilentlyContinue }
        }
    ) | Where-Object { $_ -and $_.ToString().Trim() }
    Remove-Item -LiteralPath $stdoutPath, $stderrPath -Force -ErrorAction SilentlyContinue
    if ($LogPath) {
        try {
            $resultLine = if ($failure) { "Result    : FAILED - $failure" } else { 'Result    : succeeded' }
            $logParent = Split-Path -Parent $LogPath
            if ($logParent -and -not (Test-Path -LiteralPath $logParent)) { New-Item -ItemType Directory -Path $logParent -Force | Out-Null }
            Set-Content -LiteralPath $LogPath -Value (@($context) + $resultLine + '' + '--- IntuneWinAppUtil.exe output ---' + $output) -Encoding UTF8
        } catch {
            Write-YardstickIntuneLog "Could not write the packager log '$LogPath': $($_.Exception.Message)" -Level Warning
        }
    }
    if ($failure) {
        Remove-YardstickIntuneWinTemp -CreatedAfter $launchedAt | Out-Null
        # Lead with the tool's own error and exception lines; stack frames alone say little.
        $keyLines = @($output | Where-Object { $_ -match '^ERROR\s+[A-Za-z]' -or $_ -match 'Exception' } | Where-Object { $_ -notmatch 'FATAL ERROR' } | Select-Object -First 5)
        $tail = $(if ($keyLines.Count) { $keyLines } else { @($output | Select-Object -Last 8) }) -join [Environment]::NewLine
        $detail = if ($tail) { "$failure Last tool output:$([Environment]::NewLine)$tail" } else { "$failure The tool wrote no output." }
        if ($LogPath) { $detail += "$([Environment]::NewLine)Full packager log: $LogPath" }
        throw $detail
    }
    return [pscustomobject]@{ Name = [io.path]::GetFileName($packagePath); Path = $packagePath }
}

function Get-YardstickWin32AppMetadata {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$FilePath)
    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) { throw "Package does not exist: $FilePath" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    $archive = [io.compression.zipfile]::OpenRead((Resolve-Path -LiteralPath $FilePath).ProviderPath)
    try {
        $entry = @($archive.Entries | Where-Object Name -eq 'detection.xml') | Select-Object -First 1
        if (-not $entry) { throw "Package '$FilePath' does not contain detection.xml." }
        $stream = $entry.Open()
        $reader = [io.streamreader]::new($stream)
        try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose(); $stream.Dispose() }
    } finally { $archive.Dispose() }
}

function Expand-YardstickWin32AppContent {
    param([Parameter(Mandatory)][string]$FilePath, [Parameter(Mandatory)][string]$FileName)
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    $extractRoot = Join-Path ([io.path]::GetTempPath()) ('yardstick-intunewin-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $extractRoot -Force | Out-Null
    $target = Join-Path $extractRoot ([io.path]::GetFileName($FileName))
    $archive = [io.compression.zipfile]::OpenRead((Resolve-Path -LiteralPath $FilePath).ProviderPath)
    try {
        $entry = @($archive.Entries | Where-Object Name -eq ([io.path]::GetFileName($FileName))) | Select-Object -First 1
        if (-not $entry) { throw "Package '$FilePath' does not contain encrypted content '$FileName'." }
        [io.compression.zipfileextensions]::ExtractToFile($entry, $target, $true)
    } catch {
        Remove-Item -LiteralPath $extractRoot -Recurse -Force -ErrorAction SilentlyContinue
        throw
    } finally { $archive.Dispose() }
    return $target
}

function Wait-YardstickIntuneFileProcessing {
    param([Parameter(Mandatory)][string]$Resource, [Parameter(Mandatory)][string]$Stage, [int]$TimeoutSeconds = 900, [int]$PollSeconds = 5)
    $deadline = [datetime]::UtcNow.AddSeconds($TimeoutSeconds)
    do {
        $file = Invoke-YardstickGraphRequest -ApiVersion beta -Resource $Resource
        switch ($file.uploadState) {
            "$($Stage)Success" { return $file }
            "$($Stage)Failed" { throw "Intune file operation '$Stage' failed." }
            "$($Stage)TimedOut" { throw "Intune file operation '$Stage' timed out in the service." }
        }
        if ([datetime]::UtcNow -ge $deadline) { throw "Timed out waiting for Intune file operation '$Stage'." }
        Start-Sleep -Seconds $PollSeconds
    } while ($true)
}


function Write-YardstickIntuneLog {
    # One seam for this module's logging, so tests can mock it in one place.
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('Info', 'Detail', 'Warning', 'Error')][string]$Level = 'Info'
    )
    Write-Log $Message -Level $Level
}

function ConvertTo-YardstickUploadUri {
    <#
    .SYNOPSIS
    Pairs a content file's SAS URI with the moment Intune says it stops working.

    .DESCRIPTION
    azureStorageUriExpirationDateTime names a real instant, so it is normalised
    to UTC rather than read as a wall clock. It is left null when the service
    omits it; callers fall back to a fixed lifetime in that case.
    #>
    param([Parameter(Mandatory)]$File)
    $expiresAt = $null
    $raw = Get-YardstickPropertyValue $File 'azureStorageUriExpirationDateTime'
    if ($raw -is [datetime]) {
        # An Unspecified kind means something stripped the trailing Z; Graph
        # only ever sends UTC here, so say so rather than let ToUniversalTime
        # shift it by the build host's offset.
        $expiresAt = if ($raw.Kind -eq [datetimekind]::Unspecified) {
            [datetime]::SpecifyKind($raw, [datetimekind]::Utc)
        } else { $raw.ToUniversalTime() }
    }
    elseif ($raw -is [datetimeoffset]) { $expiresAt = $raw.UtcDateTime }
    elseif ($raw) {
        $parsed = [datetime]::MinValue
        if ([datetime]::TryParse([string]$raw, [cultureinfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
            $expiresAt = $parsed.ToUniversalTime()
        }
    }
    return [pscustomobject]@{
        Uri       = [string](Get-YardstickPropertyValue $File 'azureStorageUri')
        ExpiresAt = $expiresAt
        # Stamped on receipt rather than read from the service, which publishes
        # no issue time. Only ever used to judge whether a rejection arrived too
        # soon after minting to be a genuine expiry, so seconds of skew between
        # this and the service's own clock do not matter.
        IssuedAt  = [datetime]::UtcNow
    }
}

function Get-YardstickUploadUriRenewalTime {
    <#
    .SYNOPSIS
    Decides when to renew an upload SAS, preferring the expiry Intune published.

    .PARAMETER Margin
    How far ahead of the stated expiry to renew, so a chunk already in flight
    cannot land after the signature dies.

    .PARAMETER FallbackLifetime
    Used when the service did not publish an expiry. A guess, but a bounded one.
    #>
    param(
        [Parameter(Mandatory)]$UploadUri,
        [timespan]$Margin = [timespan]::FromMinutes(5),
        [timespan]$FallbackLifetime = [timespan]::FromMinutes(7)
    )
    $now = [datetime]::UtcNow
    if (-not $UploadUri.ExpiresAt) { return $now.Add($FallbackLifetime) }
    $renewAt = $UploadUri.ExpiresAt.Subtract($Margin)
    # A window shorter than the margin would otherwise renew on every chunk.
    $floor = $now.AddMinutes(1)
    if ($renewAt -lt $floor) { return $floor }
    return $renewAt
}

function Test-YardstickTerminalRenewalFailure {
    <#
    .SYNOPSIS
    True when an upload signature can never be renewed again.

    .DESCRIPTION
    renewUpload only starts when the file's uploadState is one of the *Success
    states. Once a renewal lands on azureStorageUriRenewalFailed - or times out
    in the service - the state is terminal and is not Success, so every further
    renewUpload comes back 400 "SAS renewal can not be started until status for
    SAS request or prior a renewal has transitioned to 'Success'". Waiting does
    not clear it either, because only a renewal could move the state and
    renewals are precisely what is blocked.

    Seen on 2026-09-29: firefox.arm64 renewed once, got Failed, then spent two
    more attempts collecting that 400 before discarding a packaged upload.
    #>
    param([Parameter(Mandatory)][string]$Message)
    return ($Message -match "Intune file operation 'azureStorageUriRenewal' (failed|timed out)") -or
           ($Message -match 'SAS renewal can not be started')
}

function Update-YardstickIntuneUploadUri {
    <#
    .SYNOPSIS
    Renews the Azure upload signature for an Intune content file.

    .DESCRIPTION
    Retries exist for a renewal that never reached the service-side state
    machine - a dropped connection, a 5xx from Graph - where re-POSTing
    renewUpload is genuinely a fresh start. A renewal that ran and *failed* is
    not that: it leaves the file permanently unrenewable, so it is reported
    immediately rather than retried. Recovering from that needs a new upload
    location, which is the caller's job.

    Only the renewal is replayed; blocks already staged against the blob are
    untouched.
    #>
    param(
        [Parameter(Mandatory)][string]$FileResource,
        [ValidateRange(1, 10)][int]$MaximumAttempts = 3
    )
    $backoff = @(5, 10)
    for ($attempt = 1; ; $attempt++) {
        try {
            Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource "$FileResource/renewUpload" -Body @{} | Out-Null
            $file = Wait-YardstickIntuneFileProcessing -Resource $FileResource -Stage 'azureStorageUriRenewal'
            return ConvertTo-YardstickUploadUri -File $file
        } catch {
            $detail = "$_"
            if (Test-YardstickTerminalRenewalFailure -Message $detail) {
                throw "The upload signature can no longer be renewed and this content file is unusable: $detail"
            }
            if ($attempt -ge $MaximumAttempts) { throw }
            $delay = $backoff[[math]::Min($attempt - 1, $backoff.Count - 1)]
            Write-YardstickIntuneLog "Upload signature renewal failed (attempt $attempt/$MaximumAttempts): $detail. Retrying in $delay second(s)." -Level Warning
            Start-Sleep -Seconds $delay
        }
    }
}

function Get-YardstickHttpErrorDetail {
    <#
    .SYNOPSIS
    Pulls the most informative text out of a failed web request.

    .DESCRIPTION
    ErrorDetails carries the service's response body, which is where Azure
    actually explains itself; Exception.Message alone is just the status line.
    Azure prefixes that body with a byte order mark, which otherwise ends up
    glued to the front of the message in the log.
    #>
    param([Parameter(Mandatory)]$ErrorRecord)
    $detail = if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $ErrorRecord.ErrorDetails.Message
    } else { $ErrorRecord.Exception.Message }
    return ([string]$detail).Trim([char]0xFEFF, ' ', "`t", "`r", "`n")
}

function Test-YardstickSasRejection {
    <#
    .SYNOPSIS
    True when Azure rejected the shared access signature rather than the request.

    .DESCRIPTION
    Intune hands out a SAS backed by a stored access policy on the container -
    the si= parameter - instead of one that carries its own expiry. When the
    service drops that policy the signature stops verifying and Azure answers
    403 AuthenticationFailed with "SAS identifier cannot be found for specified
    signed identifier". Nothing about the request is wrong, so renewing the SAS
    and replaying it is the fix. That is why this is sorted out from the plain
    403 that means we genuinely are not allowed to do this, which stays fatal.
    #>
    param([string]$Detail, $StatusCode)
    if ($StatusCode -and $StatusCode -notin 401, 403) { return $false }
    return $Detail -match 'SAS identifier cannot be found|AuthenticationFailed|AuthorizationFailure|Signature did not match'
}

function Invoke-YardstickBlobRequestWithRetry {
    <#
    .SYNOPSIS
    PUTs one blob request, renewing the SAS and replaying it when Azure rejects
    the signature.

    .DESCRIPTION
    Renewal mints a new SAS against the same blob, so blocks already staged stay
    staged and only the rejected request needs replaying.

    .OUTPUTS
    The upload URI actually used - renewed or not - so the caller keeps sending
    against a signature that still works.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Put')][string]$Method,
        [Parameter(Mandatory)]$UploadUri,
        [Parameter(Mandatory)][string]$FileResource,
        [Parameter(Mandatory)][string]$Query,
        [Parameter(Mandatory)][byte[]]$Body,
        [hashtable]$Headers = @{},
        [string]$ContentType = 'application/octet-stream',
        [string]$Label = 'blob request',
        [int]$MaximumRetryCount = 5,
        # Intune's SAS is backed by a stored access policy, and Azure Storage
        # does not always see that policy the instant Intune mints the URI. A
        # rejection this soon after issuance is propagation lag, not a dropped
        # policy, and replaying the same signature costs one request. Renewing
        # instead is what put the 2026-09-29 firefox.arm64 upload into a state
        # it could never be renewed out of.
        [timespan]$SasPropagationWindow = [timespan]::FromSeconds(90),
        # Azure documents up to 30 s for a stored access policy to take effect.
        # Five replays wait 3+6+9+12+15 = 45 s in all; two (9 s) was not always
        # enough - grammarly's block 9 needed both on 2026-11-23.
        [int]$MaximumSasReplays = 5,
        # Deliberately generous. Unlike a GET, a PUT sends its whole body before
        # response headers arrive, so this timeout does bound the upload itself -
        # 10 minutes for an 8 MB block is a floor of roughly 0.1 Mbps, which no
        # working connection will hit, while still cutting loose a dead socket.
        [int]$TimeoutSec = 600
    )
    $sasReplays = 0
    for ($attempt = 0; $attempt -le $MaximumRetryCount; $attempt++) {
        try {
            $separator = if ($UploadUri.Uri.Contains('?')) { '&' } else { '?' }
            Invoke-WebRequest -Method $Method -Uri "$($UploadUri.Uri)$separator$Query" -Body $Body -Headers $Headers -ContentType $ContentType -UseBasicParsing -TimeoutSec $TimeoutSec -ErrorAction Stop | Out-Null
            return $UploadUri
        } catch {
            $status = $null
            # Not every failure carries an HTTP response - a dropped connection
            # mid-chunk raises an exception with no Response at all, and under
            # StrictMode reaching for one directly throws from inside the
            # handler instead of retrying.
            $response = Get-YardstickPropertyValue $_.Exception 'Response'
            if ($response) {
                try { $status = [int]$response.StatusCode } catch { $status = $null }
            }
            $detail = Get-YardstickHttpErrorDetail -ErrorRecord $_
            $sasRejected = Test-YardstickSasRejection -Detail $detail -StatusCode $status
            $retryable = $sasRejected -or (-not $status) -or ($status -in 408, 429) -or ($status -ge 500)
            if ($attempt -ge $MaximumRetryCount -or -not $retryable) {
                throw "$Label failed after $($attempt + 1) attempt(s): $detail"
            }
            $statusText = if ($status) { "HTTP $status" } else { 'no response' }
            # IssuedAt is read defensively: an upload URI built before this
            # field existed, or by a caller that hand-rolls the object, just
            # falls through to the renewal path as it always did.
            $issuedAt = Get-YardstickPropertyValue $UploadUri 'IssuedAt'
            $age = if ($issuedAt) { [datetime]::UtcNow - $issuedAt } else { $null }
            $propagating = $sasRejected -and $age -and $age -lt $SasPropagationWindow -and $sasReplays -lt $MaximumSasReplays
            # A rejection of a just-minted signature is expected and handled, so it
            # is not worth a warning in the run log.
            $level = if ($propagating) { 'Detail' } else { 'Warning' }
            Write-YardstickIntuneLog "$Label failed (attempt $($attempt + 1)/$($MaximumRetryCount + 1), $statusText): $detail" -Level $level
            if ($sasRejected) {
                if ($propagating) {
                    $sasReplays++
                    # Waiting out propagation is bounded by MaximumSasReplays, not by
                    # the retry budget, which is for real failures.
                    $attempt--
                    $pause = 3 * $sasReplays
                    Write-YardstickIntuneLog "The upload signature is only $([int]$age.TotalSeconds)s old, so this is most likely a stored access policy that has not propagated. Replaying $Label in $pause second(s) without renewing." -Level Detail
                    Start-Sleep -Seconds $pause
                } else {
                    Write-YardstickIntuneLog "Azure rejected the upload signature. Renewing it and replaying $Label..." -Level Detail
                    $UploadUri = Update-YardstickIntuneUploadUri -FileResource $FileResource
                    # The replay budget is per signature, not per request.
                    $sasReplays = 0
                }
            } else {
                Start-Sleep -Seconds ([math]::Min(30, [math]::Pow(2, $attempt + 1)))
            }
        }
    }
}

function Send-YardstickIntuneContentBlob {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)]$UploadUri,
        [Parameter(Mandatory)][string]$FileResource,
        [int]$ChunkSize = 8MB
    )
    $resolvedPath = (Resolve-Path -LiteralPath $FilePath).ProviderPath
    $blockCount = [math]::Max(1, [math]::Ceiling((Get-Item -LiteralPath $resolvedPath).Length / $ChunkSize))
    $stream = [io.file]::OpenRead($resolvedPath)
    $blockIds = [collections.generic.list[string]]::new()
    $renewAt = Get-YardstickUploadUriRenewalTime -UploadUri $UploadUri
    # Uploading a multi-gigabyte package can legitimately outlast the watchdog's
    # whole stage budget, so report each committed block as progress. Resolved
    # once, and guarded: this module is imported on its own by the unit tests, and
    # each module gets its own session state rather than seeing YardstickSupport's.
    $reportProgress = Get-Command Update-YardstickWatchdogProgress -ErrorAction SilentlyContinue
    try {
        $index = 0
        $buffer = [byte[]]::new($ChunkSize)
        while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            if ([datetime]::UtcNow -ge $renewAt) {
                $UploadUri = Update-YardstickIntuneUploadUri -FileResource $FileResource
                $renewAt = Get-YardstickUploadUriRenewalTime -UploadUri $UploadUri
            }
            $blockId = [convert]::ToBase64String([text.encoding]::ASCII.GetBytes($index.ToString('D6')))
            $blockIds.Add($blockId)
            # Assigning from an if-expression would unroll the array to Object[] and get stringified on the wire.
            [byte[]]$payload = $buffer
            if ($read -ne $buffer.Length) {
                $payload = [byte[]]::new($read)
                [array]::Copy($buffer, $payload, $read)
            }
            $sent = Invoke-YardstickBlobRequestWithRetry -Method Put -UploadUri $UploadUri -FileResource $FileResource `
                -Query "comp=block&blockid=$([uri]::EscapeDataString($blockId))" `
                -Body $payload -Headers @{ 'x-ms-blob-type' = 'BlockBlob' } `
                -Label "Block $($index + 1) of $blockCount"
            # A renewal inside the retry helper replaces the URI our deadline was calculated from.
            if ($sent.Uri -ne $UploadUri.Uri) { $renewAt = Get-YardstickUploadUriRenewalTime -UploadUri $sent }
            $UploadUri = $sent
            $index++
            if ($reportProgress) { & $reportProgress }
        }
    } finally {
        $stream.Dispose()
    }

    $blockXml = [text.stringbuilder]::new()
    [void]$blockXml.Append('<?xml version="1.0" encoding="utf-8"?><BlockList>')
    foreach ($blockId in $blockIds) { [void]$blockXml.Append("<Latest>$blockId</Latest>") }
    [void]$blockXml.Append('</BlockList>')
    Invoke-YardstickBlobRequestWithRetry -Method Put -UploadUri $UploadUri -FileResource $FileResource `
        -Query 'comp=blocklist' -Body ([text.encoding]::UTF8.GetBytes($blockXml.ToString())) `
        -ContentType 'application/xml' -Label 'Block list commit' | Out-Null
}

function Get-YardstickDefaultReturnCode {
    return @(
        [ordered]@{ returnCode = 0;    type = 'success' }
        [ordered]@{ returnCode = 1707; type = 'success' }
        [ordered]@{ returnCode = 3010; type = 'softReboot' }
        [ordered]@{ returnCode = 1641; type = 'hardReboot' }
        [ordered]@{ returnCode = 1618; type = 'retry' }
    )
}

function Resolve-YardstickScopeTagIds {
    param([string[]]$ScopeTagName)
    if (-not $ScopeTagName) { return @('0') }
    $tags = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource 'deviceManagement/roleScopeTags')
    $ids = @(
        foreach ($name in $ScopeTagName) {
            $match = @($tags | Where-Object displayName -eq $name)
            if ($match.Count -ne 1) { throw "Could not resolve a unique Intune scope tag named '$name'." }
            $match[0].id
        }
    )
    return $ids
}

function Resolve-YardstickCategoryIds {
    param([string[]]$CategoryName)
    if (-not $CategoryName) { return @() }
    $categories = @(Invoke-YardstickGraphRequest -ApiVersion beta -Resource 'deviceAppManagement/mobileAppCategories')
    $ids = @(
        foreach ($name in $CategoryName) {
            # -eq is case-insensitive, so recipes can write 'productivity' for the built-in 'Productivity'.
            $match = @($categories | Where-Object displayName -eq $name)
            if ($match.Count -ne 1) { throw "Could not resolve a unique Intune app category named '$name'." }
            $match[0].id
        }
    )
    return @($ids | Select-Object -Unique)
}

function New-YardstickWin32AppBody {
    param(
        [Parameter(Mandatory)][xml]$Metadata,
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][string]$Publisher,
        [Parameter(Mandatory)][string]$InstallCommandLine,
        [Parameter(Mandatory)][string]$UninstallCommandLine,
        [Parameter(Mandatory)]$DetectionRule,
        [Parameter(Mandatory)]$RequirementRule,
        [ValidateSet('system', 'user')][string]$InstallExperience = 'system',
        [ValidateSet('basedOnReturnCode', 'allow', 'suppress', 'force')][string]$RestartBehavior = 'basedOnReturnCode',
        $Icon,
        [string]$AppVersion,
        [string]$Owner,
        [int]$MaximumInstallationTimeInMinutes = 60,
        [switch]$AllowAvailableUninstall,
        [switch]$Featured,
        [string[]]$ScopeTagName
    )
    $applicationInfo = $Metadata.ApplicationInfo
    # Graph rejects empty strings for these flag enums, so keep unset values as null.
    $allowedArchitectures = Get-YardstickPropertyValue $RequirementRule 'allowedArchitectures'
    if ([string]::IsNullOrWhiteSpace([string]$allowedArchitectures)) { $allowedArchitectures = $null } else { $allowedArchitectures = [string]$allowedArchitectures }
    $applicableArchitectures = Get-YardstickPropertyValue $RequirementRule 'applicableArchitectures'
    if ([string]::IsNullOrWhiteSpace([string]$applicableArchitectures)) { $applicableArchitectures = 'none' } else { $applicableArchitectures = [string]$applicableArchitectures }
    $minimumSupportedWindowsRelease = Get-YardstickPropertyValue $RequirementRule 'minimumSupportedWindowsRelease'
    if ([string]::IsNullOrWhiteSpace([string]$minimumSupportedWindowsRelease)) { $minimumSupportedWindowsRelease = $null } else { $minimumSupportedWindowsRelease = [string]$minimumSupportedWindowsRelease }
    $body = [ordered]@{
        '@odata.type'                    = '#microsoft.graph.win32LobApp'
        displayName                      = $DisplayName
        description                      = $Description
        publisher                        = $Publisher
        displayVersion                   = $AppVersion
        developer                        = ''
        owner                            = $Owner
        notes                            = ''
        informationUrl                   = $null
        privacyInformationUrl            = $null
        isFeatured                       = [bool]$Featured
        fileName                         = [string]$applicationInfo.FileName
        setupFilePath                    = [string]$applicationInfo.SetupFile
        installCommandLine               = $InstallCommandLine
        uninstallCommandLine             = $UninstallCommandLine
        installExperience                = [ordered]@{
            runAsAccount               = $InstallExperience
            deviceRestartBehavior      = $RestartBehavior
            maxRunTimeInMinutes        = $MaximumInstallationTimeInMinutes
        }
        minimumSupportedWindowsRelease  = $minimumSupportedWindowsRelease
        applicableArchitectures         = $applicableArchitectures
        allowedArchitectures            = $allowedArchitectures
        minimumFreeDiskSpaceInMB         = Get-YardstickPropertyValue $RequirementRule 'minimumFreeDiskSpaceInMB'
        minimumMemoryInMB                = Get-YardstickPropertyValue $RequirementRule 'minimumMemoryInMB'
        minimumNumberOfProcessors        = Get-YardstickPropertyValue $RequirementRule 'minimumNumberOfProcessors'
        minimumCpuSpeedInMHz             = Get-YardstickPropertyValue $RequirementRule 'minimumCpuSpeedInMHz'
        msiInformation                   = $null
        runAs32bit                       = $false
        allowAvailableUninstall          = [bool]$AllowAvailableUninstall
        detectionRules                   = @($DetectionRule)
        returnCodes                      = @(Get-YardstickDefaultReturnCode)
        largeIcon                        = if ($Icon) {
            [ordered]@{
                '@odata.type' = '#microsoft.graph.mimeContent'
                type          = if ($Icon -is [collections.IDictionary]) { Get-YardstickPropertyValue $Icon 'type' } else { 'image/png' }
                value         = if ($Icon -is [collections.IDictionary]) { Get-YardstickPropertyValue $Icon 'value' } else { [string]$Icon }
            }
        } else { $null }
        roleScopeTagIds                  = @(Resolve-YardstickScopeTagIds -ScopeTagName $ScopeTagName)
    }
    return $body
}

function New-YardstickUploadToken {
    # Stored in the app's notes. Identifies one upload attempt.
    return "Created by Yardstick, upload $([datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')) $([guid]::NewGuid().ToString('N').Substring(0, 8))"
}

function Remove-YardstickUnfinishedApp {
    <#
    .SYNOPSIS
    Deletes an app a failed create left behind, identified by its upload token.

    .DESCRIPTION
    Only an app whose notes carry exactly this attempt's token is removed, so
    nothing else with the same name is touched. Best effort: a failure is logged.
    #>
    param(
        [Parameter(Mandatory)][string]$DisplayName,
        [AllowNull()][AllowEmptyString()][string]$UploadToken
    )
    if (-not $UploadToken) { return }
    try {
        $orphans = @(Get-YardstickWin32App -DisplayName $DisplayName | Where-Object { [string]$_.notes -ceq $UploadToken })
        if ($orphans.Count -eq 0) {
            Write-YardstickIntuneLog "Intune may have created $DisplayName before the create request failed. If an unpublished copy appears, delete it." -Level Warning
            return
        }
        foreach ($orphan in $orphans) {
            Write-YardstickIntuneLog "Removing $DisplayName ($($orphan.id)), which Intune created even though the create request failed." -Level Warning
            Remove-YardstickWin32App -ID $orphan.id -ErrorAction Stop
        }
    } catch {
        Write-YardstickIntuneLog "Could not check for an app left behind by the failed create of ${DisplayName}: $($_.Exception.Message)" -Level Warning
    }
}

function Add-YardstickWin32App {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$Description,
        [Parameter(Mandatory)][string]$Publisher,
        [Parameter(Mandatory)][string]$InstallCommandLine,
        [Parameter(Mandatory)][string]$UninstallCommandLine,
        [Parameter(Mandatory)]$DetectionRule,
        [Parameter(Mandatory)]$RequirementRule,
        [ValidateSet('system', 'user')][string]$InstallExperience = 'system',
        [ValidateSet('basedOnReturnCode', 'allow', 'suppress', 'force')][string]$RestartBehavior = 'basedOnReturnCode',
        $Icon,
        [string]$AppVersion,
        [string]$Owner,
        [int]$MaximumInstallationTimeInMinutes = 60,
        [switch]$AllowAvailableUninstall,
        [switch]$Featured,
        [string[]]$ScopeTagName,
        [string[]]$Category,
        [int]$UploadRetryDelaySeconds = 60
    )
    # Resolved before anything is created so a misspelt category fails without leaving an app behind.
    $categoryIds = @(Resolve-YardstickCategoryIds -CategoryName $Category)
    $metadata = Get-YardstickWin32AppMetadata -FilePath $FilePath
    $applicationInfo = $metadata.ApplicationInfo
    $expandedContent = $null
    try {
        $bodyParameters = @{}
        foreach ($key in $PSBoundParameters.Keys) {
            if ($key -notin 'FilePath', 'Category', 'UploadRetryDelaySeconds') { $bodyParameters[$key] = $PSBoundParameters[$key] }
        }
        $body = New-YardstickWin32AppBody @bodyParameters -Metadata $metadata
        $expandedContent = Expand-YardstickWin32AppContent -FilePath $FilePath -FileName ([string]$applicationInfo.FileName)
        $encryptedSize = (Get-Item -LiteralPath $expandedContent).Length
        $fileBody = [ordered]@{
            '@odata.type' = '#microsoft.graph.mobileAppContentFile'
            name          = [io.path]::GetFileName($FilePath)
            size          = [int64]$applicationInfo.UnencryptedContentSize
            sizeEncrypted = [int64]$encryptedSize
            manifest      = $null
            isDependency  = $false
        }
        $encryptionInfo = $applicationInfo.EncryptionInfo
        $commitBody = [ordered]@{
            fileEncryptionInfo = [ordered]@{
                encryptionKey        = [string]$encryptionInfo.EncryptionKey
                macKey               = [string]$encryptionInfo.MacKey
                initializationVector = [string]$encryptionInfo.InitializationVector
                mac                  = [string]$encryptionInfo.Mac
                profileIdentifier    = [string]$encryptionInfo.ProfileIdentifier
                fileDigest           = [string]$encryptionInfo.FileDigest
                fileDigestAlgorithm  = [string]$encryptionInfo.FileDigestAlgorithm
            }
        }
        # A content file whose signature dies, or whose commit Intune fails or
        # times out (both seen while Azure storage is answering ServerBusy), can
        # never be rescued in place. Nor can a new content version be added
        # beside it: Intune refuses "before the first content version is
        # committed". So a retry removes the half-made app and starts again from
        # a fresh one. The re-upload costs bandwidth; the alternative is
        # discarding a package that already survived download, packaging and
        # encryption.
        $uploadAttempts = 2
        for ($uploadAttempt = 1; ; $uploadAttempt++) {
            $app = $null
            try {
                # Every app Yardstick creates carries a token naming this attempt, so a
                # copy a failed attempt left behind can be told apart from anything else
                # with the same name. The create is not resent after a server error: a
                # 5xx or a timeout can arrive after Intune made the app, and resending it
                # makes a second one.
                $uploadToken = New-YardstickUploadToken
                $body.notes = $uploadToken
                $app = Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource 'deviceAppManagement/mobileApps' -Body $body -NoRetryOnServerError
                # Categories are a navigation property, so Graph ignores them on the create body.
                foreach ($categoryId in $categoryIds) {
                    Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$($app.id)/categories/`$ref" `
                        -Body @{ '@odata.id' = "https://graph.microsoft.com/beta/deviceAppManagement/mobileAppCategories/$categoryId" } | Out-Null
                }
                $contentVersion = Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$($app.id)/microsoft.graph.win32LobApp/contentVersions" -Body @{}
                $fileResource = "deviceAppManagement/mobileApps/$($app.id)/microsoft.graph.win32LobApp/contentVersions/$($contentVersion.id)/files"
                $contentFile = Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource $fileResource -Body $fileBody
                $contentFileResource = "$fileResource/$($contentFile.id)"
                $contentFile = Wait-YardstickIntuneFileProcessing -Resource $contentFileResource -Stage 'azureStorageUriRequest'
                Send-YardstickIntuneContentBlob -FilePath $expandedContent -UploadUri (ConvertTo-YardstickUploadUri -File $contentFile) -FileResource $contentFileResource
                Invoke-YardstickGraphRequest -Method Post -ApiVersion beta -Resource "$contentFileResource/commit" -Body $commitBody | Out-Null
                Wait-YardstickIntuneFileProcessing -Resource $contentFileResource -Stage 'commitFile' | Out-Null
                Invoke-YardstickGraphRequest -Method Patch -ApiVersion beta -Resource "deviceAppManagement/mobileApps/$($app.id)" -Body ([ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; committedContentVersion = [string]$contentVersion.id }) | Out-Null
                # The app is complete from here on. A failed read-back must not reach
                # the catch below, which would delete a finished upload.
                try {
                    return Get-YardstickWin32App -ID $app.id
                } catch {
                    Write-YardstickIntuneLog "Uploaded $DisplayName as $($app.id), but could not read it back: $($_.Exception.Message). Continuing with the app Intune returned when it was created." -Level Warning
                    $app | Add-Member -NotePropertyName committedContentVersion -NotePropertyValue ([string]$contentVersion.id) -Force
                    return $app
                }
            } catch {
                $failure = $_
                if ($app -and $app.id) {
                    try { Remove-YardstickWin32App -ID $app.id -ErrorAction Stop } catch { Write-YardstickIntuneLog "Could not remove the incomplete Intune app $($app.id): $($_.Exception.Message)" -Level Warning }
                }
                if ($uploadAttempt -ge $uploadAttempts) {
                    if (-not $app) { Remove-YardstickUnfinishedApp -DisplayName $DisplayName -UploadToken $uploadToken }
                    throw $failure
                }
                Write-YardstickIntuneLog "Intune upload failed (attempt $uploadAttempt/$uploadAttempts): $failure. Starting over with a fresh app in $UploadRetryDelaySeconds seconds." -Level Warning
                # Give a busy storage account a moment before asking it for more.
                Start-Sleep -Seconds $UploadRetryDelaySeconds
                # The create itself failed, so there is no id to remove - but Intune
                # may have made the app before the error. Name lookups lag a new app,
                # so this is checked after the wait.
                if (-not $app) { Remove-YardstickUnfinishedApp -DisplayName $DisplayName -UploadToken $uploadToken }
            }
        }
    } finally {
        if ($expandedContent) {
            $extractRoot = Split-Path -Parent $expandedContent
            if (Test-Path -LiteralPath $extractRoot) { Remove-Item -LiteralPath $extractRoot -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
}

Export-ModuleMember -Function @(
    # Exported for YardstickSupport, which rebases install times across apps.
    'ConvertTo-YardstickWallClock',
    # Exported for Install-Yardstick.ps1 and Test-YardstickSetup.ps1.
    'Resolve-YardstickIntuneWinAppUtil',
    'New-YardstickWin32AppDetectionRuleFile',
    'New-YardstickWin32AppDetectionRuleMsi',
    'New-YardstickWin32AppDetectionRuleRegistry',
    'New-YardstickWin32AppDetectionRuleScript',
    'New-YardstickWin32AppRequirementRule',
    'New-YardstickWin32AppIcon',
    'New-YardstickWin32AppPackage',
    'ConvertTo-YardstickExitCodeText',
    'Remove-YardstickIntuneWinTemp',
    'Get-YardstickWin32App',
    'Add-YardstickWin32App',
    'Set-YardstickWin32App',
    'Remove-YardstickWin32App',
    'Get-YardstickWin32AppAssignment',
    'Add-YardstickWin32AppAssignment',
    'Add-YardstickWin32AppAssignmentGroup',
    'Add-YardstickWin32AppAssignmentAllDevices',
    'Add-YardstickWin32AppAssignmentAllUsers',
    'Remove-YardstickWin32AppAssignment',
    'Remove-YardstickWin32AppAssignmentGroup',
    'Remove-YardstickWin32AppAssignmentAllDevices',
    'Remove-YardstickWin32AppAssignmentAllUsers',
    'Get-YardstickWin32AppRelationship',
    'Get-YardstickWin32AppDependency',
    'Get-YardstickWin32AppSupersedence',
    'New-YardstickWin32AppDependency',
    'New-YardstickWin32AppSupersedence',
    'Add-YardstickWin32AppDependency',
    'Add-YardstickWin32AppSupersedence',
    'Remove-YardstickWin32AppDependency',
    'Remove-YardstickWin32AppSupersedence'
)
