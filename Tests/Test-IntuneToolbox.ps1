[CmdletBinding()]
param([switch]$RunScaleBenchmark)
$ErrorActionPreference = 'Stop'
$script:CheckCount = 0

function Assert-IntuneTest {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "FAIL: $Message" }
    $script:CheckCount++
    Write-Host "PASS: $Message"
}

$toolboxRoot = Split-Path $PSScriptRoot -Parent
$sourcePaths = @(
    'Invoke-IntuneToolbox-GUI.ps1',
    'Shared\Invoke-IntuneToolboxOperation.ps1',
    'Shared\Set-ToolboxTaskbar.ps1',
    'Shared\Invoke-IntuneGraphWithRetry.ps1',
    'Features\Get-IntuneProfiles.ps1',
    'Features\Invoke-IntuneProfileAssignment.ps1',
    'Features\Rename-IntuneProfiles.ps1',
    'Features\Remove-IntuneProfiles.ps1',
    'Features\Invoke-AutopilotGroupTagOperation.ps1',
    'Features\Invoke-IntuneDeviceAction.ps1',
    'Features\Get-IntuneDeviceLookup.ps1',
    'Features\Search-IntuneAssignmentTargets.ps1',
    'Features\Search-IntuneSettings.ps1',
    'Features\Search-IntuneAuditEvents.ps1',
    'Shared\Get-IntuneDuplicateDeviceAnalysis.ps1',
    'Features\Get-IntuneDuplicateDevices.ps1',
    'Features\Remove-IntuneDuplicateDevices.ps1',
    'Tests\Test-IntuneDuplicateDevices.ps1',
    'Tests\Invoke-IntuneDuplicateScanDiagnostic.ps1'
)
foreach ($relativePath in $sourcePaths) {
    $tokens = $null; $parseErrors = $null
    [void][Management.Automation.Language.Parser]::ParseFile((Join-Path $toolboxRoot $relativePath), [ref]$tokens, [ref]$parseErrors)
    Assert-IntuneTest ($parseErrors.Count -eq 0) "PowerShell syntax: $relativePath"
}

$guiAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $toolboxRoot 'Invoke-IntuneToolbox-GUI.ps1'), [ref]$null, [ref]$null)

$profileOutputAssignment = $guiAst.Find({
    param($node)
    $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$profileOutputAction'
}, $true)
$profileOutput = $profileOutputAssignment.Right.Find({
    param($node)
    $node -is [Management.Automation.Language.ScriptBlockExpressionAst]
}, $true).ScriptBlock.GetScriptBlock()
$previewBag = [System.Collections.Concurrent.ConcurrentBag[PSCustomObject]]::new()
$sortProfiles = @(foreach ($countValue in @(10, 2, 0, 1, [string][char]0x2014, '-', $null, '')) {
    $sortProfile = [PSCustomObject]@{ CurrentName = "Profile $($previewBag.Count)"; Succeeded = $countValue }
    & $profileOutput $sortProfile
    $expectedSortValue = if ($countValue -is [int]) { $countValue } else { -1 }
    Assert-IntuneTest ($sortProfile.SucceededSortValue -is [int] -and
        $sortProfile.SucceededSortValue -eq $expectedSortValue -and
        [object]::Equals($sortProfile.Succeeded, $countValue)) 'Succeeded sort key is numeric and preserves the displayed value'
    $sortProfile
})
Assert-IntuneTest ($previewBag.Count -eq $sortProfiles.Count) 'Profile output collects all normalized profiles'

$global:IntuneMockState = @{
    Writes = 0
    LastBody = $null
    Requests = [System.Collections.Generic.List[object]]::new()
    MultiGroup = $false
    FailNextWrite = ''
    FailAssignmentRead = $false
    FailAssignmentPageTwo = $false
    EmptyAssignments = $false
    AssignmentExtra = @()
    IncompleteAssignmentRead = $false
}
function global:Get-MgContext {
    [PSCustomObject]@{ Account = 'tester@example.test'; TenantId = '11111111-1111-1111-1111-111111111111'; Scopes = @('DeviceManagementConfiguration.Read.All') }
}
function global:Connect-MgGraph { throw 'Unexpected sign-in in an offline test.' }
function global:Invoke-MgGraphRequest {
    [CmdletBinding()]
    param($Method, $Uri, $Body, $ContentType, $Headers)
    $global:IntuneMockState.Requests.Add([PSCustomObject]@{ Method = $Method; Uri = $Uri; Body = $Body })
    if ($Method -in @('POST', 'PATCH', 'DELETE')) {
        $global:IntuneMockState.Writes++
        $global:IntuneMockState.LastBody = $Body
        if ($global:IntuneMockState.FailNextWrite) {
            $failure = $global:IntuneMockState.FailNextWrite
            $global:IntuneMockState.FailNextWrite = ''
            throw $failure
        }
        return [PSCustomObject]@{}
    }
    if ($Uri -match '/assignments(\?|$)') {
        if ($global:IntuneMockState.FailAssignmentRead) { throw '403 Forbidden reading assignments' }
        if ($global:IntuneMockState.IncompleteAssignmentRead) { return @{} }
        if ($global:IntuneMockState.EmptyAssignments) { return @{ value = @() } }
        if ($global:IntuneMockState.MultiGroup) {
            if ($Uri -like '*page=2') {
                if ($global:IntuneMockState.FailAssignmentPageTwo) { throw '403 Forbidden reading second page' }
                return @{ value = @(@(
                    @{ target = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-keep'; deviceAndAppManagementAssignmentFilterId = 'filter-keep'; deviceAndAppManagementAssignmentFilterType = 'exclude' } },
                    @{ target = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-2' } },
                    @{ target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'group-1' } }
                ) + $global:IntuneMockState.AssignmentExtra) }
            }
            return @{ value = @(
                @{ source = 'direct'; target = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-1'; deviceAndAppManagementAssignmentFilterId = 'filter-old'; deviceAndAppManagementAssignmentFilterType = 'include' } },
                @{ source = 'direct'; target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'group-2'; deviceAndAppManagementAssignmentFilterId = 'filter-excluded'; deviceAndAppManagementAssignmentFilterType = 'include' } },
                @{ source = 'policySets'; target = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-policyset' } }
            ); '@odata.nextLink' = "${Uri}?page=2" }
        }
    }
    if ($Uri -like '*configurationPolicies*assignments*') {
        return [PSCustomObject]@{ value = @(
            [PSCustomObject]@{ source = 'direct'; target = [PSCustomObject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-direct' } },
            [PSCustomObject]@{ source = 'policySets'; target = [PSCustomObject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-policyset' } }
        ) }
    }
    if ($Uri -like '*configurationPolicies*settings*') {
        return [PSCustomObject]@{ value = @([PSCustomObject]@{
            settingDefinitions = @([PSCustomObject]@{ id = 'definition-company'; displayName = 'Company Name'; options = @() })
            settingInstance = [PSCustomObject]@{ settingDefinitionId = 'definition-company'; simpleSettingValue = [PSCustomObject]@{ value = 'Example Corp' } }
        }); '@odata.nextLink' = $null }
    }
    if ($Uri -like '*configurationPolicies*') {
        return [PSCustomObject]@{ value = @([PSCustomObject]@{ id = 'profile-1'; name = 'Company Policy'; platforms = 'windows10' }); '@odata.nextLink' = $null }
    }
    if ($Uri -like '*deviceConfigurations*') {
        return [PSCustomObject]@{ value = @(); '@odata.nextLink' = $null }
    }
    if ($Uri -like '*groupPolicyConfigurations*assignments*') {
        return @{ value = @(
            @{ target = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'group-template' } },
            @{ target = @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } },
            @{ target = @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }
        ) }
    }
    if ($Uri -like '*groupPolicyConfigurations*') {
        if ($Uri -like '*page=2') {
            return @{ value = @(@{ id = 'template-2'; displayName = 'Template BuiltIn'; '@odata.type' = '#microsoft.graph.groupPolicyConfiguration'; policyConfigurationIngestionType = 'builtIn' }) }
        }
        return @{ value = @(@{ id = 'template-1'; displayName = 'Template Firefox'; '@odata.type' = '#microsoft.graph.groupPolicyConfiguration'; policyConfigurationIngestionType = 'custom' })
            '@odata.nextLink' = "${Uri}?page=2" }
    }
    if ($Uri -like '*windowsAutopilotDeviceIdentities*') {
        return [PSCustomObject]@{ value = @(
            [PSCustomObject]@{ id = 'device-1'; serialNumber = 'SERIAL-1'; model = 'Model'; manufacturer = 'Vendor'; displayName = 'PC-1'; groupTag = 'Pilot' }
        ); '@odata.nextLink' = $null }
    }
    if ($Uri -like '*assignmentFilters*') {
        return [PSCustomObject]@{ value = @([PSCustomObject]@{ id = 'filter-1'; displayName = 'Windows Filter'; platform = 'windows10'; rule = '(device.deviceOSType -eq "Windows")' }) }
    }
    if ($Uri -like '*groups*') {
        return [PSCustomObject]@{ value = @([PSCustomObject]@{ id = 'group-1'; displayName = 'Pilot Group' }) }
    }
    throw "Unexpected mocked Graph request: $Method $Uri"
}

$profilePath = Join-Path $toolboxRoot 'Features\Get-IntuneProfiles.ps1'
$profiles = @(& $profilePath -NameFilter 'Company' -ProfileType SettingsCatalog -AssignmentFilter Group -Match 'Company' -Replace 'Pilot' -Prefix 'New ' -SkipGraphConnect -PassThru)
Assert-IntuneTest ($profiles.Count -eq 1 -and $profiles[0].CurrentName -eq 'Company Policy' -and $profiles[0].NewName -eq 'New Pilot Policy' -and $profiles[0].Assignments -eq 'Group (2)') 'Profile filters, assignment summary, and preview naming'

$assignmentPath = Join-Path $toolboxRoot 'Features\Invoke-IntuneProfileAssignment.ps1'
$global:IntuneMockState.Writes = 0
    $assignmentPreview = @(& $assignmentPath -Profiles $profiles[0] -Action Add -TargetType Users -SkipGraphConnect -PassThru -WhatIf)
Assert-IntuneTest ($assignmentPreview.Count -eq 1 -and $assignmentPreview[0].Status -eq 'WhatIf' -and $global:IntuneMockState.Writes -eq 0) 'Assignment WhatIf makes no Graph writes'
$assignmentResult = @(& $assignmentPath -Profiles $profiles[0] -Action Add -TargetType Users -SkipGraphConnect -PassThru -Confirm:$false)
$assignmentBody = $global:IntuneMockState.LastBody | ConvertFrom-Json
Assert-IntuneTest ($assignmentResult[0].Status -eq 'OK' -and $assignmentBody.assignments.Count -eq 2 -and $assignmentBody.assignments.target.groupId -notcontains 'group-policyset') 'Assignment add preserves direct targets and excludes policy-set targets'

$renamePath = Join-Path $toolboxRoot 'Features\Rename-IntuneProfiles.ps1'
$renamePreview = @(& $renamePath -Profiles $profiles[0] -Prefix 'Preview ' -SkipGraphConnect -PassThru -WhatIf)
Assert-IntuneTest ($renamePreview[0].Status -eq 'WhatIf' -and $renamePreview[0].NewName -eq 'Preview Company Policy') 'Rename WhatIf returns proposed names without writing'
$deletePath = Join-Path $toolboxRoot 'Features\Remove-IntuneProfiles.ps1'
$deletePreview = @(& $deletePath -Profiles $profiles[0] -SkipGraphConnect -PassThru -WhatIf)
Assert-IntuneTest ($deletePreview[0].Status -eq 'WhatIf' -and $global:IntuneMockState.Writes -eq 1) 'Delete WhatIf makes no Graph writes'

$templates = @(& $profilePath -ProfileType AdministrativeTemplates -PlatformFilter Windows -IncludeSucceeded -Match Template -Replace Pilot -Prefix 'New ' -SkipGraphConnect -PassThru)
Assert-IntuneTest ($templates.Count -eq 2 -and $templates[0].CurrentName -eq 'Template Firefox' -and
    $templates[0].NewName -eq 'New Pilot Firefox' -and $templates[0].ApiType -eq 'groupPolicyConfigurations' -and
    $templates[0].ProfileType -eq 'Administrative Templates' -and @($templates | Where-Object Succeeded -ne 'N/A').Count -eq 0) 'Administrative Templates inventory follows pages, normalizes names, and reports N/A'
Assert-IntuneTest (@($global:IntuneMockState.Requests | Where-Object Uri -match 'groupPolicyConfigurations.*(deviceStatusOverview|Report)').Count -eq 0) 'Administrative Templates never use unrelated succeeded reporting endpoints'
$defaultProfiles = @(& $profilePath -SkipGraphConnect -PassThru)
Assert-IntuneTest ($defaultProfiles.Count -eq 3 -and @($defaultProfiles | Where-Object ApiType -eq 'groupPolicyConfigurations').Count -eq 2) 'Default profile types include Administrative Templates'
foreach ($platform in @('All', 'Windows', 'iOS', 'macOS')) {
    $filteredTemplates = @(& $profilePath -ProfileType AdministrativeTemplates -PlatformFilter $platform -NameFilter Firefox -SkipGraphConnect -PassThru)
    $expectedCount = if ($platform -in @('All', 'Windows')) { 1 } else { 0 }
    Assert-IntuneTest ($filteredTemplates.Count -eq $expectedCount) "Administrative Templates name and platform filter: $platform"
}
foreach ($assignmentFilter in @('Any', 'Group', 'AllDevices', 'AllUsers', 'None')) {
    $filteredTemplates = @(& $profilePath -ProfileType AdministrativeTemplates -AssignmentFilter $assignmentFilter -SkipGraphConnect -PassThru)
    $expectedCount = if ($assignmentFilter -eq 'None') { 0 } else { 2 }
    Assert-IntuneTest ($filteredTemplates.Count -eq $expectedCount) "Administrative Templates assignment filter: $assignmentFilter"
    if ($assignmentFilter -eq 'Group') {
        Assert-IntuneTest ($filteredTemplates[0].Assignments -eq 'All Devices, All Users, Group (1)') 'Administrative Templates assignment summary includes all target types'
    }
}
$global:IntuneMockState.Requests.Clear()
$renamedTemplate = @(& $renamePath -Profiles $templates[0] -Prefix 'Pilot ' -SkipGraphConnect -PassThru -Confirm:$false)
$renameRequest = $global:IntuneMockState.Requests[0]
Assert-IntuneTest ($renamedTemplate[0].Status -eq 'OK' -and $renameRequest.Method -eq 'PATCH' -and
    $renameRequest.Uri -eq 'https://graph.microsoft.com/beta/deviceManagement/groupPolicyConfigurations/template-1' -and
    ($renameRequest.Body | ConvertFrom-Json).displayName -eq 'Pilot Template Firefox' -and
    @(($renameRequest.Body | ConvertFrom-Json).PSObject.Properties).Count -eq 1) 'Administrative Templates rename uses its own endpoint and displayName-only payload'
$global:IntuneMockState.Requests.Clear()
$global:IntuneMockState.FailNextWrite = '400 Bad Request'
$failedRename = @(& $renamePath -Profiles $templates[0] -Prefix 'Pilot ' -SkipGraphConnect -PassThru -Confirm:$false)
Assert-IntuneTest ($failedRename[0].Status -eq 'Failed' -and $global:IntuneMockState.Requests.Count -eq 1) 'Administrative Templates rename failure never enters Device Configuration fallback'
$global:IntuneMockState.Requests.Clear()
$deletedTemplate = @(& $deletePath -Profiles $templates[0] -SkipGraphConnect -PassThru -Confirm:$false)
Assert-IntuneTest ($deletedTemplate[0].Status -eq 'OK' -and $global:IntuneMockState.Requests[0].Method -eq 'DELETE' -and
    $global:IntuneMockState.Requests[0].Uri -eq 'https://graph.microsoft.com/beta/deviceManagement/groupPolicyConfigurations/template-1') 'Administrative Templates delete uses its own endpoint'

$global:IntuneMockState.MultiGroup = $true
$multiGroups = @(
    [PSCustomObject]@{ Id = 'group-1'; DisplayName = 'First group' },
    [PSCustomObject]@{ Id = 'group-2'; DisplayName = 'Second group' },
    [PSCustomObject]@{ Id = 'GROUP-1'; DisplayName = 'Duplicate ID' }
)
foreach ($apiType in @('configurationPolicies', 'deviceConfigurations', 'groupPolicyConfigurations')) {
    $testProfile = [PSCustomObject]@{ Id = 'test-profile'; CurrentName = 'Test profile'; ProfileType = $apiType; ApiType = $apiType }
    $expectedBase = if ($apiType -eq 'configurationPolicies') { "https://graph.microsoft.com/beta/deviceManagement/configurationPolicies('test-profile')" }
        else { "https://graph.microsoft.com/beta/deviceManagement/$apiType/test-profile" }
    foreach ($action in @('Add', 'Replace')) {
        foreach ($direction in @('include', 'exclude')) {
            $global:IntuneMockState.Requests.Clear()
            $multiResult = @(& $assignmentPath -Profiles $testProfile -Action $action -TargetType Group -TargetGroup $multiGroups `
                -IncludeExclude $direction -AssignmentFilter @{ Id = 'filter-new' } -FilterMode include -SkipGraphConnect -PassThru -Confirm:$false)
            $posts = @($global:IntuneMockState.Requests | Where-Object Method -eq POST)
            $payload = $posts[0].Body | ConvertFrom-Json
            $targetOdata = if ($direction -eq 'include') { '#microsoft.graph.groupAssignmentTarget' } else { '#microsoft.graph.exclusionGroupAssignmentTarget' }
            $newTargets = @($payload.assignments.target | Where-Object { $_.'@odata.type' -eq $targetOdata -and $_.groupId -in $multiGroups.Id })
            $expectedCount = if ($action -eq 'Add') { 5 } elseif ($direction -eq 'include') { 4 } else { 5 }
            Assert-IntuneTest ($multiResult[0].Status -eq 'OK' -and $posts.Count -eq 1 -and $posts[0].Uri -eq "$expectedBase/assign" -and
                $payload.assignments.Count -eq $expectedCount -and $newTargets.Count -eq 2 -and
                @($newTargets | Where-Object deviceAndAppManagementAssignmentFilterId -ne 'filter-new').Count -eq 0 -and
                $payload.assignments.target.groupId -notcontains 'group-policyset') "$apiType $action $direction deduplicates all groups into one complete filtered assignment payload"
            $getCount = @($global:IntuneMockState.Requests | Where-Object Method -eq GET).Count
            Assert-IntuneTest ($getCount -eq 2) "$apiType $action reads every assignment page"
            if ($action -eq 'Add') {
                $kept = @($payload.assignments.target | Where-Object groupId -eq 'group-keep')
                Assert-IntuneTest ($kept.Count -eq 1 -and $kept[0].deviceAndAppManagementAssignmentFilterId -eq 'filter-keep' -and
                    $kept[0].deviceAndAppManagementAssignmentFilterType -eq 'exclude') "$apiType Add preserves unrelated direct assignments and filters from later pages"
            } else {
                $keptType = if ($direction -eq 'include') { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
                $keptTargets = @($payload.assignments.target | Where-Object { $_.'@odata.type' -eq $keptType })
                $filteredId = if ($direction -eq 'include') { 'filter-excluded' } else { 'filter-keep' }
                $filteredType = if ($direction -eq 'include') { 'include' } else { 'exclude' }
                Assert-IntuneTest ($keptTargets.Count -eq $(if ($direction -eq 'include') { 2 } else { 3 }) -and
                    @($keptTargets | Where-Object { $_.deviceAndAppManagementAssignmentFilterId -eq $filteredId -and $_.deviceAndAppManagementAssignmentFilterType -eq $filteredType }).Count -eq 1 -and
                    @($payload.assignments.target | Where-Object { $_.'@odata.type' -eq $targetOdata -and $_.groupId -eq 'group-keep' }).Count -eq 0) "$apiType Replace $direction preserves only the opposite direction and its filters"
            }
        }
    }
    foreach ($removeType in @('include', 'exclude', 'both')) {
        $global:IntuneMockState.Requests.Clear()
        $multiResult = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope Group -RemoveType $removeType -RemoveGroup $multiGroups -SkipGraphConnect -PassThru -Confirm:$false)
        Assert-IntuneTest ($multiResult[0].Status -eq 'OK') "$apiType Remove $removeType succeeds: $($multiResult[0].Error)"
        $posts = @($global:IntuneMockState.Requests | Where-Object Method -eq POST)
        $payload = $posts[0].Body | ConvertFrom-Json
        $expectedCount = if ($removeType -eq 'both') { 1 } else { 3 }
        Assert-IntuneTest ($multiResult[0].Status -eq 'OK' -and $posts.Count -eq 1 -and $posts[0].Uri -eq "$expectedBase/assign" -and
            $payload.assignments.Count -eq $expectedCount -and $payload.assignments.target.groupId -contains 'group-keep' -and
            $payload.assignments.target.groupId -notcontains 'group-policyset') "$apiType Remove $removeType removes all requested groups and preserves unrelated direct targets"
    }
    $global:IntuneMockState.AssignmentExtra = @(
        @{ target = @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = 'filter-devices'; deviceAndAppManagementAssignmentFilterType = 'include' } },
        @{ target = @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }
    )
    foreach ($removeType in @('include', 'exclude', 'both')) {
        $global:IntuneMockState.Requests.Clear()
        $removed = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope All -RemoveType $removeType -SkipGraphConnect -PassThru -Confirm:$false)
        $posts = @($global:IntuneMockState.Requests | Where-Object Method -eq POST)
        $payload = $posts[0].Body | ConvertFrom-Json
        $targets = @($payload.assignments.target)
        $expectedCount = switch ($removeType) { 'include' { 2 } 'exclude' { 5 } 'both' { 0 } }
        $keptType = if ($removeType -eq 'include') { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
        $expectedFilter = if ($removeType -eq 'include') { 'filter-excluded' } else { 'filter-devices' }
        Assert-IntuneTest ($removed[0].Status -eq 'OK' -and $posts.Count -eq 1 -and $posts[0].Uri -eq "$expectedBase/assign" -and
            $payload.assignments.Count -eq $expectedCount -and $targets.groupId -notcontains 'group-policyset' -and
            ($removeType -eq 'both' -or
                (@($targets | Where-Object { $_.'@odata.type' -eq $keptType }).Count -gt 0 -and
                 @($targets | Where-Object deviceAndAppManagementAssignmentFilterId -eq $expectedFilter).Count -eq 1)) -and
            ($removeType -ne 'exclude' -or
                @($targets | Where-Object { $_.'@odata.type' -in @('#microsoft.graph.allDevicesAssignmentTarget', '#microsoft.graph.allLicensedUsersAssignmentTarget') }).Count -eq 2)) "$apiType all-target Remove $removeType preserves the opposite type, filters, and include target kinds"
        Assert-IntuneTest (@($global:IntuneMockState.Requests | Where-Object Method -eq GET).Count -eq 2) "$apiType all-target Remove $removeType reads all pages"
    }
    $global:IntuneMockState.AssignmentExtra = @()
    foreach ($targetType in @('Users', 'Devices')) {
        $global:IntuneMockState.Requests.Clear()
        $allResult = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType $targetType -SkipGraphConnect -PassThru -Confirm:$false)
        $payload = $global:IntuneMockState.LastBody | ConvertFrom-Json
        $expectedType = if ($targetType -eq 'Users') { '#microsoft.graph.allLicensedUsersAssignmentTarget' } else { '#microsoft.graph.allDevicesAssignmentTarget' }
        Assert-IntuneTest ($allResult[0].Status -eq 'OK' -and $payload.assignments.Count -eq 3 -and
            @($payload.assignments.target | Where-Object { $_.'@odata.type' -eq $expectedType }).Count -eq 1 -and
            @($payload.assignments.target | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.exclusionGroupAssignmentTarget' }).Count -eq 2) "$apiType All $targetType replaces includes and preserves exclusions"
    }
    $global:IntuneMockState.AssignmentExtra = @(
        @{ target = @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = 'filter-devices'; deviceAndAppManagementAssignmentFilterType = 'include' } },
        @{ target = @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }
    )
    foreach ($direction in @('include', 'exclude')) {
        $global:IntuneMockState.Requests.Clear()
        $crossKindResult = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups[0] `
            -IncludeExclude $direction -SkipGraphConnect -PassThru -Confirm:$false)
        $targets = @(($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.target)
        $allTargets = @($targets | Where-Object { $_.'@odata.type' -in @('#microsoft.graph.allDevicesAssignmentTarget', '#microsoft.graph.allLicensedUsersAssignmentTarget') })
        Assert-IntuneTest ($crossKindResult[0].Status -eq 'OK' -and
            $allTargets.Count -eq $(if ($direction -eq 'include') { 0 } else { 2 }) -and
            ($direction -eq 'include' -or @($allTargets | Where-Object deviceAndAppManagementAssignmentFilterId -eq 'filter-devices').Count -eq 1)) "$apiType Replace $direction handles All Users and All Devices as includes regardless of filter"
    }
    $global:IntuneMockState.AssignmentExtra = @()
    $global:IntuneMockState.MultiGroup = $false
    $global:IntuneMockState.Requests.Clear()
    $noAllMatch = @(& $assignmentPath -Profiles ([PSCustomObject]@{ Id = 'profile-1'; CurrentName = 'Test'; ApiType = 'configurationPolicies' }) `
        -Action Remove -RemoveScope All -RemoveType exclude -SkipGraphConnect -PassThru -Confirm:$false)
    Assert-IntuneTest ($noAllMatch[0].Status -eq 'OK' -and $noAllMatch[0].Message -like 'No matching*' -and
        @($global:IntuneMockState.Requests | Where-Object Method -eq POST).Count -eq 0) 'All-target removal without matching assignments performs no write'
    $clearedIncludes = @(& $assignmentPath -Profiles ([PSCustomObject]@{ Id = 'profile-1'; CurrentName = 'Test'; ApiType = 'configurationPolicies' }) `
        -Action Remove -RemoveScope All -RemoveType include -SkipGraphConnect -PassThru -Confirm:$false)
    Assert-IntuneTest ($clearedIncludes[0].Status -eq 'OK' -and ($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.Count -eq 0) 'Selective removal sends an empty array when the last direct assignment matches'
    $global:IntuneMockState.MultiGroup = $true
    foreach ($failureCase in @('read', 'late-page', 'incomplete', 'unknown', 'unsafe', 'filter')) {
        $global:IntuneMockState.Requests.Clear()
        $global:IntuneMockState.FailAssignmentRead = $failureCase -eq 'read'
        $global:IntuneMockState.FailAssignmentPageTwo = $failureCase -eq 'late-page'
        $global:IntuneMockState.IncompleteAssignmentRead = $failureCase -eq 'incomplete'
        $global:IntuneMockState.AssignmentExtra = switch ($failureCase) {
            'unknown' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.unknownAssignmentTarget' } }) }
            'unsafe' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'unsafe'; extraProperty = 'value' } }) }
            'filter' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'unsafe'; deviceAndAppManagementAssignmentFilterId = 'filter-without-type' } }) }
            default { @() }
        }
        $failedRemove = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope All -RemoveType include -SkipGraphConnect -PassThru -Confirm:$false)
        Assert-IntuneTest ($failedRemove[0].Status -eq 'Failed' -and $failedRemove[0].Error -and
            @($global:IntuneMockState.Requests | Where-Object Method -eq POST).Count -eq 0) "All-target selective Remove $failureCase failure prevents writes"
    }
    $global:IntuneMockState.FailAssignmentRead = $false
    $global:IntuneMockState.FailAssignmentPageTwo = $false
    $global:IntuneMockState.IncompleteAssignmentRead = $false
    $global:IntuneMockState.AssignmentExtra = @()
    $removedAll = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope All -SkipGraphConnect -PassThru -Confirm:$false)
    Assert-IntuneTest ($removedAll[0].Status -eq 'OK' -and ($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.Count -eq 0) "$apiType Remove All submits an empty assignment array"
    $global:IntuneMockState.Requests.Clear()
    $preview = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups -WhatIf -SkipGraphConnect -PassThru)
    $removePreview = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope All -RemoveType include -WhatIf -SkipGraphConnect -PassThru)
    $renamePreview = @(& $renamePath -Profiles $testProfile -Prefix 'Preview ' -WhatIf -SkipGraphConnect -PassThru)
    $deletePreview = @(& $deletePath -Profiles $testProfile -WhatIf -SkipGraphConnect -PassThru)
    Assert-IntuneTest ($preview[0].Status -eq 'WhatIf' -and $removePreview[0].Status -eq 'WhatIf' -and $renamePreview[0].Status -eq 'WhatIf' -and
        $deletePreview[0].Status -eq 'WhatIf' -and $global:IntuneMockState.Requests.Count -eq 0) "$apiType WhatIf performs no Graph calls for assignment, rename, or delete"
}
$global:IntuneMockState.Requests.Clear()
$singleGroupResult = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups[0] -SkipGraphConnect -PassThru -Confirm:$false)
Assert-IntuneTest ($singleGroupResult[0].Status -eq 'OK' -and ($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.Count -eq 3) 'Existing single TargetGroup argument remains supported with exclusions preserved'
$global:IntuneMockState.EmptyAssignments = $true
$emptyResult = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups[0] -SkipGraphConnect -PassThru -Confirm:$false)
$global:IntuneMockState.EmptyAssignments = $false
Assert-IntuneTest ($emptyResult[0].Status -eq 'OK' -and ($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.Count -eq 1) 'Replace assigns the new target when no assignments exist'
$singleRemove = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope Group -RemoveGroup $multiGroups[0] -SkipGraphConnect -PassThru -Confirm:$false)
Assert-IntuneTest ($singleRemove[0].Status -eq 'OK' -and ($global:IntuneMockState.LastBody | ConvertFrom-Json).assignments.Count -eq 3) 'Existing single RemoveGroup argument remains supported'
$global:IntuneMockState.Requests.Clear()
$noMatch = @(& $assignmentPath -Profiles $testProfile -Action Remove -RemoveScope Group -RemoveGroup @{ Id = 'absent' } -SkipGraphConnect -PassThru -Confirm:$false)
Assert-IntuneTest ($noMatch[0].Status -eq 'OK' -and @($global:IntuneMockState.Requests | Where-Object Method -eq POST).Count -eq 0) 'Unmatched group removal performs no writes'
foreach ($badParameters in @(
    @{ Action = 'Add'; TargetType = 'Group'; TargetGroup = @() },
    @{ Action = 'Replace'; TargetType = 'Group'; TargetGroup = @($multiGroups[0], @{ Id = '' }) },
    @{ Action = 'Remove'; RemoveScope = 'Group'; RemoveGroup = @() },
    @{ Action = 'Remove'; RemoveScope = 'Group'; RemoveGroup = @{ DisplayName = 'Missing ID' } },
    @{ Action = 'Add' },
    @{ Action = 'Add'; TargetType = 'Users'; FilterMode = 'include' },
    @{ Action = 'Replace'; TargetType = 'Users'; IncludeExclude = 'exclude' },
    @{ Action = 'Replace'; TargetType = 'Devices'; IncludeExclude = 'exclude' }
)) {
    $global:IntuneMockState.Requests.Clear()
    $rejected = $false
    try { & $assignmentPath -Profiles $testProfile @badParameters -SkipGraphConnect -PassThru -Confirm:$false | Out-Null }
    catch { $rejected = $true }
    Assert-IntuneTest ($rejected -and $global:IntuneMockState.Requests.Count -eq 0) 'Invalid assignment inputs fail explicitly before Graph calls'
}
$global:IntuneMockState.Requests.Clear()
$global:IntuneMockState.FailAssignmentRead = $true
$readFailure = @(& $assignmentPath -Profiles $testProfile -Action Add -TargetType Group -TargetGroup $multiGroups -SkipGraphConnect -PassThru -Confirm:$false)
$global:IntuneMockState.FailAssignmentRead = $false
Assert-IntuneTest ($readFailure[0].Status -eq 'Failed' -and $readFailure[0].Error -like '*Forbidden*' -and
    @($global:IntuneMockState.Requests | Where-Object Method -eq POST).Count -eq 0) 'Failed assignment reads prevent destructive partial writes'
foreach ($failureCase in @('read', 'late-page', 'incomplete', 'unknown', 'unsafe', 'filter')) {
    $global:IntuneMockState.Requests.Clear()
    $global:IntuneMockState.FailAssignmentRead = $failureCase -eq 'read'
    $global:IntuneMockState.FailAssignmentPageTwo = $failureCase -eq 'late-page'
    $global:IntuneMockState.IncompleteAssignmentRead = $failureCase -eq 'incomplete'
    $global:IntuneMockState.AssignmentExtra = switch ($failureCase) {
        'unknown' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.unknownAssignmentTarget' } }) }
        'unsafe' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'unsafe'; extraProperty = 'value' } }) }
        'filter' { @(@{ target = @{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'unsafe'; deviceAndAppManagementAssignmentFilterId = 'filter-without-type' } }) }
        default { @() }
    }
    $failedReplace = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups `
        -SkipGraphConnect -PassThru -Confirm:$false)
    Assert-IntuneTest ($failedReplace[0].Status -eq 'Failed' -and $failedReplace[0].Error -and
        @($global:IntuneMockState.Requests | Where-Object Method -eq POST).Count -eq 0) "Replace $failureCase failure prevents writes"
}
$global:IntuneMockState.FailAssignmentRead = $false
$global:IntuneMockState.FailAssignmentPageTwo = $false
$global:IntuneMockState.IncompleteAssignmentRead = $false
$global:IntuneMockState.AssignmentExtra = @()
$global:IntuneMockState.Requests.Clear()
$global:IntuneMockState.FailNextWrite = '503 ServiceUnavailable'
$retried = @(& $assignmentPath -Profiles $testProfile -Action Replace -TargetType Group -TargetGroup $multiGroups -SkipGraphConnect -PassThru -Confirm:$false)
$retryPosts = @($global:IntuneMockState.Requests | Where-Object Method -eq POST)
Assert-IntuneTest ($retried[0].Status -eq 'OK' -and $retryPosts.Count -eq 2 -and $retryPosts[0].Body -eq $retryPosts[1].Body) 'Retried group assignment retains the complete target set'
$testProfile.ApiType = 'unsupported'
foreach ($operationPath in @($assignmentPath, $renamePath, $deletePath)) {
    $global:IntuneMockState.Requests.Clear()
    $operationParameters = if ($operationPath -eq $assignmentPath) { @{ Action = 'Replace'; TargetType = 'Users' } } else { @{} }
    $unknownResult = @(& $operationPath -Profiles $testProfile @operationParameters -SkipGraphConnect -PassThru -Confirm:$false)
    Assert-IntuneTest ($unknownResult[0].Status -eq 'Failed' -and $unknownResult[0].Error -like '*Unsupported profile API type*' -and
        $global:IntuneMockState.Requests.Count -eq 0) 'Unknown API types fail instead of falling through to Device Configuration'
}
$paginatedTemplates = @(& $profilePath -ProfileType AdministrativeTemplates -AssignmentFilter Group -SkipGraphConnect -PassThru)
Assert-IntuneTest ($paginatedTemplates[0].Assignments -eq 'Group (6)') 'Inventory summaries read every assignment page'
$global:IntuneMockState.MultiGroup = $false

$targetsPath = Join-Path $toolboxRoot 'Features\Search-IntuneAssignmentTargets.ps1'
$groups = @(& $targetsPath -Action Groups -SearchTerm Pilot -SkipGraphConnect -PassThru)
$filters = @(& $targetsPath -Action Filters -SkipGraphConnect -PassThru)
Assert-IntuneTest ($groups[0].Id -eq 'group-1' -and $filters[0].Id -eq 'filter-1') 'Assignment group and filter lookup outputs'

$settingsPath = Join-Path $toolboxRoot 'Features\Search-IntuneSettings.ps1'
$settings = @(& $settingsPath -SearchTerm 'company' -Profiles $profiles -SkipGraphConnect -PassThru)
Assert-IntuneTest ($settings.Count -eq 1 -and $settings[0].SettingName -eq 'Company Name' -and $settings[0].Value -eq 'Example Corp') 'Settings Search extracts definition names and values'

$state = [hashtable]::Synchronized(@{ RequestedTenant = ''; ExpectedTenant = '22222222-2222-2222-2222-222222222222'; Connected = $false })
$tenantRejected = $false
try {
    & (Join-Path $toolboxRoot 'Shared\Invoke-IntuneToolboxOperation.ps1') -Path $profilePath `
        -Parameters @{ ProfileType = @('SettingsCatalog'); SkipGraphConnect = $true; PassThru = $true } `
        -Modules @() -Scopes @() -State $state
} catch { $tenantRejected = $_.Exception.Message -like '*tenant*' }
Assert-IntuneTest $tenantRejected 'Shared worker rejects a context from a different tenant'

& (Join-Path $PSScriptRoot 'Test-IntuneDuplicateDevices.ps1') -RunScaleBenchmark:$RunScaleBenchmark

$auditTestRows = @(& {
    $auditPath = Join-Path $toolboxRoot 'Features\Search-IntuneAuditEvents.ps1'
    $start = [datetime]'2026-11-12'
    $end = [datetime]'2026-11-13'
    $startUtc = [TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($start, [DateTimeKind]::Unspecified))
    $endUtc = [TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($end.AddDays(1), [DateTimeKind]::Unspecified))
    $userActor = @{ userPrincipalName = 'Admin@contoso.test'; userId = 'admin-id'; ipAddress = '192.0.2.1'; applicationDisplayName = 'Intune portal' }
    $target = @{ displayName = "Pilot [*]'Policy"; resourceId = 'target-1'; type = 'Policy'; modifiedProperties = @(
        @{ displayName = 'Description'; oldValue = 'Before'; newValue = 'After' },
        @{ displayName = 'Optional'; oldValue = $null; newValue = '' }
    ) }
    $fixtures = @(
        @{ id = 'event-1'; activityDateTime = $startUtc.ToString('o'); activity = 'Update policy'; activityType = 'Update'; activityOperationType = 'PATCH'; activityResult = 'Success'; category = 'Configuration'; correlationId = 'correlation-1'; actor = $userActor; resources = @(@{ displayName = 'Other'; resourceId = 'other-id' }, $target) },
        @{ id = 'event-2'; activityDateTime = $startUtc.AddHours(1).ToString('o'); displayName = 'App operation'; actor = @{ applicationDisplayName = 'Automation'; applicationId = 'app-id' }; resources = @($target) },
        @{ id = 'event-3'; activityDateTime = $startUtc.AddHours(2).ToString('o'); actor = @{ userPrincipalName = 'Someone@contoso.test' }; resources = @($target) },
        @{ id = 'event-4'; activityDateTime = $endUtc.AddTicks(-1).ToString('o'); resources = @(@{ displayName = "Pilot [*]'Policy" }) },
        @{ id = 'event-5'; activityDateTime = $startUtc.AddHours(3).ToString('o'); actor = $userActor; resources = @() },
        @{ id = 'outside-end'; activityDateTime = $endUtc.ToString('o'); actor = $userActor; resources = @($target) },
        @{ id = 'outside-start'; activityDateTime = $startUtc.AddTicks(-1).ToString('o'); actor = $userActor; resources = @($target) }
    )
    $mock = @{ Calls = [System.Collections.Generic.List[object]]::new(); Failure = ''; Retry = $false; Sleeps = 0; Scopes = @('DeviceManagementApps.ReadWrite.All') }
    function Get-MgContext { [PSCustomObject]@{ TenantId = 'audit-tenant'; Scopes = $mock.Scopes } }
    function Connect-MgGraph { throw 'Offline audit tests must not sign in.' }
    function Start-Sleep { param($Seconds) $mock.Sleeps++ }
    function Invoke-MgGraphRequest {
        [CmdletBinding()]
        param($Uri, $Method, $OutputType)
        $mock.Calls.Add(@{ Uri = $Uri; Method = $Method })
        if ($mock.Retry) { $mock.Retry = $false; throw '503 ServiceUnavailable' }
        if ($Uri -like '*skiptoken*') {
            if ($mock.Failure -eq 'late') { throw '403 Forbidden on second audit page' }
            if ($mock.Failure -eq 'invalid') { return @{ unexpected = 'not a collection' } }
            return @{ value = @($fixtures | Select-Object -Skip 3); '@odata.nextLink' = if ($mock.Failure -eq 'repeat') { $Uri } else { $null } }
        }
        return [PSCustomObject]@{ value = @($fixtures | Select-Object -First 3); '@odata.nextLink' = 'https://graph.microsoft.com/beta/deviceManagement/auditEvents?$skiptoken=second' }
    }
    $logs = [System.Collections.Generic.List[string]]::new()
    $log = { param($Message, $Level) $logs.Add("$Level $Message") }
    $common = @{ StartDate = $start; EndDate = $end; SkipGraphConnect = $true; PassThru = $true; LogAction = $log }
    $report = & $auditPath @common -Target 'pIlOt' -AsReport
    Assert-IntuneTest ($report.Completed -and $report.Rows.Count -eq 4 -and $report.PageCount -eq 2 -and $report.ScannedCount -eq 7) 'Audit target search retrieves all pages without duplicating multi-target events'
    Assert-IntuneTest ($report.Rows[0].Id -eq 'event-4' -and $report.Rows[-1].Id -eq 'event-1') 'Audit results sort newest first with inclusive local end-date boundaries'
    $initialUri = [uri]::UnescapeDataString($mock.Calls[0].Uri)
    $expectedFilter = "activityDateTime ge $($startUtc.ToString('o').Substring(0, 19))Z and activityDateTime lt $($endUtc.ToString('o').Substring(0, 19))Z"
    Assert-IntuneTest ($initialUri -eq "https://graph.microsoft.com/beta/deviceManagement/auditEvents?`$filter=$expectedFilter" -and
        @($mock.Calls | Where-Object { $_.Method -ne 'GET' }).Count -eq 0) 'Audit request uses exact UTC date bounds and read-only GET requests'
    Assert-IntuneTest ($report.Rows[2].InitiatedBy -eq 'Automation' -and $report.Rows[0].InitiatedBy -eq 'Not supplied') 'Audit target search includes application-only and missing-actor events'
    Assert-IntuneTest ($report.Rows[3].OperationKind -eq 'Update' -and $report.Rows[2].OperationKind -eq 'Other' -and
        $report.Rows[0].OperationKind -eq 'Unknown') 'Audit rows classify PATCH as Update, unrecognized names as Other, and missing operations as Unknown'
    $kindFunction = [Management.Automation.Language.Parser]::ParseFile($auditPath, [ref]$null, [ref]$null).Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-IntuneAuditOperationKind'
    }, $true)
    . ([scriptblock]::Create($kindFunction.Extent.Text))
    $kindCases = @(
        @{ Args = @{ OperationType = 'Create' }; Expected = 'Create' },
        @{ Args = @{ OperationType = 'POST' }; Expected = 'Create' },
        @{ Args = @{ OperationType = ' delete ' }; Expected = 'Delete' },
        @{ Args = @{ OperationType = 'Patch' }; Expected = 'Update' },
        @{ Args = @{ OperationType = 'PUT' }; Expected = 'Update' },
        @{ Args = @{ OperationType = 'Action'; Activity = 'Delete device' }; Expected = 'Other' },
        @{ Args = @{ ActivityType = 'Delete DeviceConfiguration' }; Expected = 'Delete' },
        @{ Args = @{ ActivityType = ' '; Activity = 'create policy' }; Expected = 'Create' },
        @{ Args = @{ Activity = 'Wipe ManagedDevice' }; Expected = 'Other' },
        @{ Args = @{}; Expected = 'Unknown' }
    )
    $wrongKinds = @($kindCases | Where-Object { $p = $_.Args; (Get-IntuneAuditOperationKind @p) -ne $_.Expected })
    Assert-IntuneTest ($wrongKinds.Count -eq 0) 'Audit operation kind uses the operation type case-insensitively before falling back to the activity verb'
    $users = @(& $auditPath @common -User 'ADMIN')
    Assert-IntuneTest ($users.Count -eq 2 -and 'event-5' -in $users.Id) 'Audit user-only matching is case-insensitive and permits events without targets'
    $both = @(& $auditPath @common -User ' ADMIN-ID ' -Target " [*]' ")
    Assert-IntuneTest ($both.Count -eq 1 -and $both[0].Id -eq 'event-1' -and $both[0].TargetNames -like 'Other; Pilot*') 'Audit combines user ID and literal punctuation target matching with AND'
    $noMatch = & $auditPath @common -User 'Automation' -AsReport
    Assert-IntuneTest ($noMatch.Completed -and $null -ne $noMatch.Rows -and $noMatch.Rows.Count -eq 0) 'Application names do not satisfy the User filter; successful empty searches carry a complete report'
    $noMatch = & $auditPath @common -Target 'Pilot*' -AsReport
    Assert-IntuneTest ($noMatch.Rows.Count -eq 0) 'Audit partial matching treats wildcard characters literally'
    $preserved = $both[0].ResourcesJson | ConvertFrom-Json
    Assert-IntuneTest ($preserved.Count -eq 2 -and $preserved[1].modifiedProperties[0].oldValue -eq 'Before' -and
        $preserved[1].modifiedProperties[0].newValue -eq 'After' -and
        $null -eq $preserved[1].modifiedProperties[1].oldValue -and $preserved[1].modifiedProperties[1].newValue -eq '') 'Audit results retain every target and distinguish null/empty changed values'
    Assert-IntuneTest ($both[0].TimestampUtc -match '\+00:00$' -and
        [DateTimeOffset]::Parse($both[0].TimestampUtc).UtcDateTime -eq $startUtc -and
        $both[0].Event.actor.ipAddress -eq '192.0.2.1') 'Audit retains unambiguous UTC timestamps and complete actor details'
    $originalDate = $fixtures[0].activityDateTime
    foreach ($typedDate in @([DateTimeOffset]$startUtc, $startUtc, $startUtc.ToLocalTime(),
        [datetime]::SpecifyKind($startUtc, [DateTimeKind]::Unspecified))) {
        $fixtures[0].activityDateTime = $typedDate
        $typedRows = @(& $auditPath @common -User 'admin-id' -Target Pilot)
        Assert-IntuneTest ($typedRows.Count -eq 1 -and $typedRows[0].Timestamp.UtcDateTime -eq $startUtc) 'Audit handles SDK timestamps as DateTimeOffset, UTC/local DateTime, and unspecified UTC without culture conversion'
    }
    $fixtures[0].activityDateTime = $originalDate
    foreach ($invalid in @(
        @{ User = ' '; Target = "`t"; StartDate = $start; EndDate = $end },
        @{ Target = 'Pilot'; StartDate = $end; EndDate = $start },
        @{ Target = 'Pilot'; StartDate = 'not-a-date'; EndDate = $end },
        @{ Target = 'Pilot'; StartDate = ''; EndDate = $end },
        @{ Target = 'Pilot'; StartDate = [datetime]::MinValue; EndDate = $end }
    )) {
        $before = $mock.Calls.Count
        $rejected = $false
        try { & $auditPath @invalid -SkipGraphConnect -PassThru -LogAction $log | Out-Null } catch { $rejected = $true }
        Assert-IntuneTest ($rejected -and $mock.Calls.Count -eq $before) 'Invalid audit criteria/date rejected before network activity'
    }
    $mock.Scopes = @('User.Read')
    $rejected = $false
    try { & $auditPath @common -Target Pilot | Out-Null } catch { $rejected = $_.Exception.Message -like '*DeviceManagementApps.Read.All*' }
    Assert-IntuneTest $rejected 'Audit requires the Apps read permission'
    $mock.Scopes = @('DeviceManagementApps.Read.All')
    $rejected = $false
    try { & $auditPath @common -Target Pilot -TenantId 'another-tenant' | Out-Null } catch { $rejected = $_.Exception.Message -like '*tenant*' }
    Assert-IntuneTest $rejected 'Standalone audit search rejects a different signed-in tenant'
    $mock.Retry = $true
    $retried = & $auditPath @common -Target Pilot -AsReport
    Assert-IntuneTest ($retried.Completed -and $retried.Rows.Count -eq 4 -and $mock.Sleeps -eq 1 -and
        @($logs | Where-Object { $_ -like '*retry 1*' }).Count -eq 1) 'Audit reuses transient retry handling and reports retries'
    foreach ($failure in @('late', 'invalid', 'repeat')) {
        $mock.Failure = $failure
        $published = [System.Collections.Generic.List[object]]::new()
        $failed = $false
        try { & $auditPath @common -Target Pilot -AsReport | ForEach-Object { $published.Add($_) } } catch { $failed = $true }
        Assert-IntuneTest ($failed -and $published.Count -eq 0) "Audit $failure page failure publishes no partial or successful-empty report"
    }
    $auditAst = [Management.Automation.Language.Parser]::ParseFile($auditPath, [ref]$null, [ref]$null)
    $dateFunction = $auditAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Get-IntuneAuditDateWindow'
    }, $true)
    . ([scriptblock]::Create($dateFunction.Extent.Text))
    $dstZone = [TimeZoneInfo]::FindSystemTimeZoneById('W. Europe Standard Time')
    foreach ($dstCase in @(
        @{ Date = [datetime]'2026-03-29'; Hours = 23; Start = '2026-03-28T23:00:00Z'; End = '2026-03-29T22:00:00Z' },
        @{ Date = [datetime]'2026-10-25'; Hours = 25; Start = '2026-10-24T22:00:00Z'; End = '2026-10-25T23:00:00Z' }
    )) {
        $bounds = Get-IntuneAuditDateWindow -StartDate $dstCase.Date -EndDate $dstCase.Date -TimeZone $dstZone
        Assert-IntuneTest (($bounds.EndUtc - $bounds.StartUtc).TotalHours -eq $dstCase.Hours -and
            ($bounds.StartUtc.ToString('o').Substring(0, 19) + 'Z') -eq $dstCase.Start -and
            ($bounds.EndUtc.ToString('o').Substring(0, 19) + 'Z') -eq $dstCase.End) 'Local audit calendar day converts each boundary independently across daylight saving'
    }
    $report.Rows
})

$ui = . (Join-Path $toolboxRoot 'Invoke-IntuneToolbox-GUI.ps1') -ValidateOnly
Assert-IntuneTest (-not $ui.Connected -and $ui.MissingFeatures.Count -eq 0) 'ValidateOnly builds disconnected UI and resolves all feature paths'
$sourceVisibility = @(foreach ($index in 0..3) {
    $CmbDASource.SelectedIndex = $index
    ($PanelDAGroup, $PanelDACsv, $PanelDAList | ForEach-Object { [string]$_.Visibility }) -join ','
})
Assert-IntuneTest (($sourceVisibility -join '|') -eq 'Collapsed,Collapsed,Collapsed|Visible,Collapsed,Collapsed|Collapsed,Visible,Collapsed|Collapsed,Collapsed,Visible') 'Device Actions shows only the input panel for the chosen source'
$CmbDASource.SelectedIndex = 0
& {
    $ui.Window.FindName('NavDeviceLookup').IsChecked = $true
    Assert-IntuneTest ($MainTabs.SelectedIndex -eq 7 -and $MainTabs.Items.Count -eq 8 -and $TxtPageTitle.Text -eq 'Device Lookup' -and
        $ListDLDevices.View.Columns.Count -eq 14 -and
        $ListDLDevices.View.Columns[0].DisplayMemberBinding.Path.Path -eq 'DeviceName' -and
        $ListDLDevices.View.Columns[1].DisplayMemberBinding.Path.Path -eq 'SerialNumber' -and
        $ListDLDevices.View.Columns[2].DisplayMemberBinding.Path.Path -eq 'Manufacturer' -and
        $ListDLDevices.View.Columns[3].DisplayMemberBinding.Path.Path -eq 'Model' -and
        $ListDLDevices.View.Columns[9].DisplayMemberBinding.Path.Path -eq 'EnrolledDate' -and
        -not $BtnDLExport.IsEnabled) 'Device Lookup is a separate navigable page with the requested property table'
    $startLookup = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Start-DeviceLookup'
    }, $true).Body.GetScriptBlock()
    $lookupMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $lookupMocks.Add('New-IntuneToolboxFeatureWorker', {
        param($RelativePath, $Parameters, $Scopes, $OutputAction)
        $global:IntuneMockState.LookupParameters = $Parameters
        $global:IntuneMockState.LookupFeature = $RelativePath
        $global:IntuneMockState.LookupScopes = $Scopes
        [PSCustomObject]@{ OutputAction = $OutputAction; PermissionError = '' }
    })
    $lookupMocks.Add('Invoke-InBackground', {
        param($Worker, $Buttons, $BusyLabel, $LogBox, $LogScroll, $DarkMode, $OnComplete)
        $global:IntuneMockState.LookupCompletion = $OnComplete
        foreach ($status in @('Found', 'NotFound', 'Failed')) {
            & $Worker.OutputAction ([PSCustomObject]@{
                DeviceName = "PC-$status"; SerialNumber = "SERIAL-$status"; Manufacturer = 'Contoso'; Model = 'Model A'
                OperatingSystem = 'Windows'; OSBuild = '10.0.26100.1234'
                EncryptionState = 'Unknown'; Compliance = 'unknown'; EnrollmentProfile = 'Pilot,Profile'; EnrolledDate = '2026-03-04 12:00:00 +01:00'
                LookupStatus = $status; InputName = "PC-$status"; Id = "id-$status"; Details = 'Details'; TenantId = 'lookup-tenant'
            })
        }
    })
    [void]$startLookup.InvokeWithContext($lookupMocks, $null, @(@{ DeviceName = 'PC-001' }))
    Assert-IntuneTest ($script:DeviceLookupState.Busy -and -not $TxtDLName.IsEnabled -and -not $BtnDLLookup.IsEnabled -and
        -not $BtnDLImportCsv.IsEnabled -and -not $BtnDLExport.IsEnabled -and -not $BtnDLClear.IsEnabled -and
        $global:IntuneMockState.LookupFeature -eq 'Get-IntuneDeviceLookup.ps1' -and
        $global:IntuneMockState.LookupScopes -contains 'DeviceManagementManagedDevices.Read.All' -and
        $global:IntuneMockState.LookupParameters.DeviceName -eq 'PC-001') 'Device lookup uses the feature worker with read scope and disables conflicting controls'
    & $global:IntuneMockState.LookupCompletion
    Assert-IntuneTest (-not $script:DeviceLookupState.Busy -and $ListDLDevices.Items.Count -eq 3 -and $BtnDLExport.IsEnabled -and
        $BtnDLLookup.IsEnabled -and $TxtDLCounters.Text -like '*1 found | 1 not found | 1 failed') 'Lookup completion publishes all outcomes and restores controls'
    $exportPath = Join-Path ([IO.Path]::GetTempPath()) ('IntuneLookupExport-' + [guid]::NewGuid().ToString('N') + '.csv')
    try {
        $ListDLDevices.SelectedIndex = 0
        Export-DeviceLookupCsv -Path $exportPath
        $exported = @(Import-Csv -LiteralPath $exportPath)
        Assert-IntuneTest ($exported.Count -eq 3 -and ($exported.LookupStatus -join ',') -eq 'Found,NotFound,Failed' -and
            (@($exported[0].PSObject.Properties.Name)[0..4] -join ',') -eq 'DeviceName,SerialNumber,Manufacturer,Model,OperatingSystem' -and
            $exported[0].SerialNumber -eq 'SERIAL-Found' -and $exported[0].Manufacturer -eq 'Contoso' -and
            $exported[0].Model -eq 'Model A' -and $exported[0].OSBuild -eq '10.0.26100.1234' -and $exported[0].EnrollmentProfile -eq 'Pilot,Profile' -and
            $exported[0].EnrolledDate -eq '2026-03-04 12:00:00 +01:00' -and
            $exported[0].TenantId -eq 'lookup-tenant') 'Lookup CSV exports all rows and requested fields, not just selection'
    } finally { if (Test-Path -LiteralPath $exportPath) { Remove-Item -LiteralPath $exportPath -Force } }
    $global:IntuneMockState.LookupParameters = $null
    [void]$startLookup.InvokeWithContext($lookupMocks, $null, @(@{ DeviceName = ' ' }))
    Assert-IntuneTest ($null -eq $global:IntuneMockState.LookupParameters -and $ListDLDevices.Items.Count -eq 3) 'Blank GUI device name is logged without starting a worker or replacing results'
    [void]$startLookup.InvokeWithContext($lookupMocks, $null, @(@{ CsvPath = 'C:\synthetic-devices.csv' }))
    Assert-IntuneTest ($ListDLDevices.Items.Count -eq 0 -and $script:DeviceLookupState.Rows.Count -eq 0 -and
        $global:IntuneMockState.LookupParameters.CsvPath -eq 'C:\synthetic-devices.csv' -and
        $TxtDLCsvFile.Text -eq 'synthetic-devices.csv') 'CSV lookup passes the path to the feature and replaces previous results'
    & $global:IntuneMockState.LookupCompletion
    Clear-DeviceLookupReport
    Assert-IntuneTest ($ListDLDevices.Items.Count -eq 0 -and -not $BtnDLExport.IsEnabled -and $DLEmptyState.Visibility -eq 'Visible') 'Clearing lookup removes exportable results and restores the empty state'
    $ui.Window.FindName('NavProfileManagement').IsChecked = $true
}
$taskbarHandle = [Windows.Interop.WindowInteropHelper]::new($ui.Window).Handle
Assert-IntuneTest ($ui.Window.Icon -and [ToolboxTaskbar.WindowProperties]::Read($taskbarHandle, 5) -eq 'BlomqvistDK.IntuneToolbox' -and [ToolboxTaskbar.WindowProperties]::Read($taskbarHandle, 4) -eq 'Intune Toolbox') 'Intune GUI has its own icon and window taskbar identity'
$otherWindow = [Windows.Window]::new()
try {
    $otherHandle = [Windows.Interop.WindowInteropHelper]::new($otherWindow).EnsureHandle()
    Assert-IntuneTest (-not [ToolboxTaskbar.WindowProperties]::Read($otherHandle, 5)) 'Toolbox identity does not alter another window in the same process'
} finally { $otherWindow.Close() }
$missingIconRejected = $false
try {
    Set-ToolboxTaskbar -Window $ui.Window -IconPath (Join-Path $toolboxRoot 'missing-toolbox-test.ico') -LauncherPath (Join-Path $toolboxRoot 'Invoke-IntuneToolbox-GUI.ps1') -AppId 'test.missing' -DisplayName 'Test'
} catch { $missingIconRejected = $_.Exception.Message -like '*taskbar file not found*' }
Assert-IntuneTest $missingIconRejected 'Missing toolbox icon is reported explicitly'

function New-IntuneAPTestRow {
    param([string]$Serial, [string]$Tag = 'Pilot', [string]$ManagedDeviceId = 'managed-1', [string]$UpdateStatus = '', [bool]$Eligible = $true)
    [PSCustomObject]@{
        RecordType = 'Device'; RequestedSerial = $Serial; SerialNumber = $Serial; DeviceName = "PC-$Serial"; GroupTag = $Tag
        ProfileName = 'Assigned profile'; EnrollmentProfile = "Enrollment-$Serial"
        CsvTag = ''; CsvIssue = ''; LookupStatus = $(if ($Eligible) { 'Found' } else { 'Not found' }); Eligible = $Eligible
        AutopilotId = $(if ($Eligible) { "ap-$Serial" } else { '' }); ManagedDeviceId = $ManagedDeviceId
        UpdateStatus = $UpdateStatus; FreshStartStatus = ''; Details = ''
    }
}
Assert-IntuneTest ($ListDevices.View.Columns.Count -eq 12 -and $ListDevices.View.Columns[4].DisplayMemberBinding.Path.Path -eq 'ProfileName' -and
    $ListDevices.View.Columns[5].DisplayMemberBinding.Path.Path -eq 'EnrollmentProfile' -and $script:APActionButtons.Count -eq 11 -and
    $BtnAPFreshStart -and $ChkAPSync -and $BtnAPImportCsv -and -not $BtnAPLookup.IsEnabled -and
    $AutopilotEmptyState.Visibility -eq 'Visible') 'Autopilot tab exposes the group tag tool controls with lookup disabled until input'
$TxtAPSerials.Text = "abc1, ABC1;`r`nxyz2"
Assert-IntuneTest ((@(Get-APSerialInput $TxtAPSerials.Text) -join '|') -eq 'abc1|xyz2' -and $BtnAPLookup.IsEnabled) 'Autopilot serial input splits, de-duplicates case-insensitively, and enables lookup'
$TxtAPSerials.Text = ''

$script:APOperationContext = @{ ReplaceAll = $true }
$script:APOperationResults = [System.Collections.Generic.List[object]]::new()
Complete-APDeviceLookup
Assert-IntuneTest ($script:APRows.Count -eq 0) 'Autopilot empty lookup result leaves the device list unchanged'
$script:APOperationResults.Add((New-IntuneAPTestRow 'SER-1'))
$script:APOperationResults.Add((New-IntuneAPTestRow 'SER-2' -ManagedDeviceId '' -Tag 'Production'))
$script:APOperationResults.Add((New-IntuneAPTestRow 'SER-3' -Eligible $false))
Complete-APDeviceLookup
Assert-IntuneTest ($script:APRows.Count -eq 3 -and $ListDevices.Items.Count -eq 3 -and $TxtCountFound.Text -eq '2' -and
    $AutopilotEmptyState.Visibility -eq 'Collapsed' -and $BtnAPExport.IsEnabled) 'Autopilot lookup completion binds rows and counters'
$script:APOperationContext = @{}
$script:APOperationResults = [System.Collections.Generic.List[object]]::new()
$script:APOperationResults.Add((New-IntuneAPTestRow 'ser-1' -Tag 'Updated'))
Complete-APDeviceLookup
Assert-IntuneTest ($script:APRows.Count -eq 3 -and $script:APRows[0].GroupTag -eq 'Updated') 'Autopilot lookup merges refreshed rows by normalized serial'

$TxtAPDeviceFilter.Text = 'production'
Assert-IntuneTest ($ListDevices.Items.Count -eq 1 -and $ListDevices.Items[0].RequestedSerial -eq 'SER-2') 'Autopilot device filter matches tags case-insensitively'
$TxtAPDeviceFilter.Text = 'enrollment-ser-2'
Assert-IntuneTest ($ListDevices.Items.Count -eq 1 -and $ListDevices.Items[0].RequestedSerial -eq 'SER-2') 'Autopilot device filter matches enrollment profiles'
$TxtAPDeviceFilter.Text = ''
foreach ($item in @($ListDevices.Items)) { [void]$ListDevices.SelectedItems.Add($item) }
$TxtNewTag.Text = 'Updated'
$apPlan = Get-APUpdatePlan -Rows @(Get-APSelectedEligibleRows) -Mode ApplyTag -Tag $TxtNewTag.Text
Assert-IntuneTest (@(Get-APSelectedEligibleRows).Count -eq 2 -and $apPlan.Changes.Count -eq 1 -and $apPlan.Changes[0].Serial -eq 'SER-2' -and
    $apPlan.Skipped.Count -eq 1 -and $BtnAPApplyTag.IsEnabled -and $BtnAPApplyTag.Content -eq 'Apply to 2 selected') 'Autopilot tag plan ignores ineligible rows and skips unchanged tags'
Assert-IntuneTest (@(Get-APSelectedFreshStartRows).Count -eq 1 -and @(Get-APSelectedFreshStartRows)[0].RequestedSerial -eq 'ser-1' -and
    $BtnAPFreshStart.IsEnabled) 'Autopilot Fresh Start only targets found rows with a managed device'
$TxtNewTag.Text = 'x' * 129
Assert-IntuneTest (-not $BtnAPApplyTag.IsEnabled -and $TxtAPTagHint.Text -like '*exceeds 128*') 'Autopilot rejects group tags longer than 128 characters'
$TxtNewTag.Text = ''
$apExportPath = Join-Path ([IO.Path]::GetTempPath()) ("IntuneToolboxAP-" + [guid]::NewGuid().ToString('N') + '.csv')
try {
    Export-APDeviceRows -Path $apExportPath
    $apExported = @(Import-Csv -LiteralPath $apExportPath)
    Assert-IntuneTest ($apExported.Count -eq 3 -and $apExported[1].GroupTag -eq 'Production' -and
        $apExported[1].EnrollmentProfile -eq 'Enrollment-SER-2' -and $apExported[1].ProfileName -eq 'Assigned profile') 'Autopilot export writes every loaded row and both profile fields'
} finally { Remove-Item -LiteralPath $apExportPath -ErrorAction SilentlyContinue }
$script:APRows.Clear()
Update-APDeviceView
function Find-IntuneColumnHeader {
    param($Visual, $Column)
    if ($Visual -is [System.Windows.Controls.GridViewColumnHeader] -and $Visual.Column -eq $Column) { return $Visual }
    for ($childIndex = 0; $childIndex -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Visual); $childIndex++) {
        $foundHeader = Find-IntuneColumnHeader -Visual ([System.Windows.Media.VisualTreeHelper]::GetChild($Visual, $childIndex)) -Column $Column
        if ($foundHeader) { return $foundHeader }
    }
}
function Test-IntuneLoadingTheme {
    $savedTab = $MainTabs.SelectedIndex
    $savedTheme = $script:IsDarkMode
    try {
        foreach ($case in @(
            @{ Name = 'ListApps'; Tab = 5 },
            @{ Name = 'ListProfiles'; Tab = 0 },
            @{ Name = 'ListGroups'; Tab = 0 }
        )) {
            $control = $window.FindName($case.Name)
            $parent = [System.Windows.LogicalTreeHelper]::GetParent($control)
            $savedItems = @($control.Items)
            $savedSelection = @($control.SelectedItems)
            $savedEnabled = $control.IsEnabled
            $savedParentEnabled = $parent.IsEnabled
            try {
                $MainTabs.SelectedIndex = $case.Tab
                $control.Items.Clear()
                foreach ($populated in @($false, $true)) {
                    if ($populated) {
                        [void]$control.Items.Add([PSCustomObject]@{ CurrentName = 'Theme B'; DisplayName = 'Theme B' })
                        [void]$control.Items.Add([PSCustomObject]@{ CurrentName = 'Theme A'; DisplayName = 'Theme A' })
                    }
                    for ($themePass = 0; $themePass -lt 2; $themePass++) {
                        foreach ($state in @('Enabled', 'Disabled', 'InheritedDisabled', 'Restored')) {
                            $parent.IsEnabled = $state -ne 'InheritedDisabled'
                            $control.IsEnabled = $state -ne 'Disabled'
                            [void]$control.ApplyTemplate()
                            $window.UpdateLayout()
                            $surface = [System.Windows.Media.VisualTreeHelper]::GetChild($control, 0)
                            Assert-IntuneTest ($surface.Background.Color -eq $window.Resources['InputBgBrush'].Color -and
                                $surface.BorderBrush.Color -eq $window.Resources['BorderBrush2'].Color) "$($case.Name) rendered surface retains theme colors: dark=$script:IsDarkMode populated=$populated state=$state"
                            if ($control -is [System.Windows.Controls.ListView]) {
                                $header = Find-IntuneColumnHeader $control $control.View.Columns[0]
                                Assert-IntuneTest ($null -ne $header) "$($case.Name) retains GridView headers"
                                $headerSurface = $header.Template.FindName('HeaderBorder', $header)
                                Assert-IntuneTest ($headerSurface.Background.Color -eq $window.Resources['SurfaceBrush'].Color) "$($case.Name) header retains the theme surface in $state"
                            }
                        }
                        $control.IsEnabled = $false
                        $BtnThemeToggle.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
                        $window.UpdateLayout()
                        Assert-IntuneTest ($surface.Background.Color -eq $window.Resources['InputBgBrush'].Color) "$($case.Name) disabled surface updates when the theme changes"
                        $control.IsEnabled = $true
                    }
                }
                [void]$control.SelectedItems.Add($control.Items[0])
                [void]$control.SelectedItems.Add($control.Items[1])
                Assert-IntuneTest ($control.SelectedItems.Count -eq 2) "$($case.Name) retains multi-selection"
                if ($control -is [System.Windows.Controls.ListView]) {
                    $header = Find-IntuneColumnHeader $control $control.View.Columns[0]
                    $gripper = $header.Template.FindName('PART_HeaderGripper', $header)
                    Assert-IntuneTest ($null -ne $gripper) "$($case.Name) retains its column resize grip"
                    $columnWidth = $header.Column.ActualWidth
                    $drag = [System.Windows.Controls.Primitives.DragDeltaEventArgs]::new(12, 0)
                    $drag.RoutedEvent = [System.Windows.Controls.Primitives.Thumb]::DragDeltaEvent
                    $gripper.RaiseEvent($drag)
                    Assert-IntuneTest ($header.Column.Width -eq ($columnWidth + 12)) "$($case.Name) column resize grip changes the column width"
                    $header.Column.Width = $columnWidth
                }
            } finally {
                $parent.IsEnabled = $savedParentEnabled
                $control.IsEnabled = $savedEnabled
                $control.Items.Clear()
                foreach ($item in $savedItems) { [void]$control.Items.Add($item) }
                foreach ($item in $savedSelection) { [void]$control.SelectedItems.Add($item) }
            }
        }
    } finally {
        if ($script:IsDarkMode -ne $savedTheme) {
            $BtnThemeToggle.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        }
        $MainTabs.SelectedIndex = $savedTab
    }
}
function Wait-IntuneBackground {
    param([scriptblock]$Until, [int]$TimeoutSeconds = 20)
    $waitTimer = [Diagnostics.Stopwatch]::StartNew()
    while (-not (& $Until) -and $waitTimer.Elapsed.TotalSeconds -lt $TimeoutSeconds) {
        $frame = [System.Windows.Threading.DispatcherFrame]::new()
        [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
            [System.Windows.Threading.DispatcherPriority]::Background, [Action]{ $frame.Continue = $false })
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
        Start-Sleep -Milliseconds 50
    }
}
function Get-IntuneLogText {
    param($LogBox)
    [System.Windows.Documents.TextRange]::new($LogBox.Document.ContentStart, $LogBox.Document.ContentEnd).Text
}
function New-IntuneTestCompletion {
    param([switch]$WorkerFailed, [hashtable]$CancelHandle)
    $backgroundFunction = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-InBackground'
    }, $true)
    $captureStatements = @($backgroundFunction.Body.EndBlock.Statements | Where-Object {
        $_.Extent.Text -like '$captured*' -or $_.Extent.Text -like '$timer.Add_Tick(*'
    })
    $Buttons = @()
    $savedContent = @{}
    $savedEnabled = @{}
    $OnComplete = $null
    $OverlayMessage = ''
    $handle = [PSCustomObject]@{ IsCompleted = $true }
    $ps = [PSCustomObject]@{ WorkerFailed = [bool]$WorkerFailed }
    $ps | Add-Member -MemberType ScriptMethod -Name EndInvoke -Value { param($handle) if ($this.WorkerFailed) { throw 'Mock worker failure' } }
    $ps | Add-Member -MemberType ScriptMethod -Name Dispose -Value {}
    $pool = [PSCustomObject]@{}
    $pool | Add-Member -MemberType ScriptMethod -Name Close -Value {}
    $pool | Add-Member -MemberType ScriptMethod -Name Dispose -Value {}
    $timer = [PSCustomObject]@{ Callback = $null }
    $timer | Add-Member -MemberType ScriptMethod -Name Stop -Value {}
    $timer | Add-Member -MemberType ScriptMethod -Name Add_Tick -Value { param($callback) $this.Callback = $callback }
    . ([scriptblock]::Create(($captureStatements.Extent.Text -join "`n")))
    return $timer.Callback
}
try {
    $availabilityButton = [System.Windows.Controls.Button]::new()
    $availabilityButton.Name = 'TestAvailability'
    foreach ($availabilityCase in @(
        @{ Available = $true; BusyCount = 0; Expected = $true; Name = 'idle available button' },
        @{ Available = $false; BusyCount = 0; Expected = $false; Name = 'idle unavailable button' },
        @{ Available = $true; BusyCount = 1; Expected = $false; Name = 'busy available button' },
        @{ Available = $true; BusyCount = 2; Expected = $false; Name = 'button shared by busy operations' },
        @{ Available = $false; BusyCount = 1; Expected = $false; Name = 'busy unavailable button' },
        @{ Available = $true; BusyCount = 0; Expected = $true; Name = 'available button after operations finish' }
    )) {
        if ($availabilityCase.BusyCount -gt 0) {
            $script:BusyButtonCounts[$availabilityButton.Name] = $availabilityCase.BusyCount
        } else {
            [void]$script:BusyButtonCounts.Remove($availabilityButton.Name)
        }
        Set-ButtonAvailability -Button $availabilityButton -Available $availabilityCase.Available
        Assert-IntuneTest ($availabilityButton.IsEnabled -eq $availabilityCase.Expected) "Button availability: $($availabilityCase.Name)"
    }

    $ui.Window.ShowActivated = $false
    $ui.Window.ShowInTaskbar = $false
    $ui.Window.WindowStartupLocation = 'Manual'
    $ui.Window.Left = -10000
    $ui.Window.Top = -10000
    $ui.Window.Show()
    $ui.Window.UpdateLayout()
    Test-IntuneLoadingTheme
    $ui.Window.FindName('NavAuditLookup').IsChecked = $true
    Assert-IntuneTest ($MainTabs.SelectedIndex -eq 4 -and $TxtPageTitle.Text -eq 'Audit Lookup' -and
        $DateAuditStart.SelectedDate -eq [datetime]::Today.AddDays(-6) -and $DateAuditEnd.SelectedDate -eq [datetime]::Today -and
        -not $BtnAuditExport.IsEnabled) 'Audit navigation builds with the last seven local calendar dates and no initial export'
    for ($themePass = 0; $themePass -lt 2; $themePass++) {
        $ui.Window.UpdateLayout()
        $unreadableInputs = @(@($DateAuditStart, $DateAuditEnd) | Where-Object {
            $inputBox = $_.Template.FindName('PART_TextBox', $_)
            $null -eq $inputBox -or $inputBox.Background.Color -ne $window.Resources['InputBgBrush'].Color -or
                $inputBox.Foreground.Color -ne $window.Resources['TextBrush'].Color
        })
        Assert-IntuneTest ($unreadableInputs.Count -eq 0) 'Audit date text and background follow the active light/dark theme'
        $BtnThemeToggle.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        $ui.Window.UpdateLayout()
    }
    $auditMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $global:IntuneMockState.AuditOutput = [PSCustomObject]@{ Completed = $true; Rows = $auditTestRows }
    $global:IntuneMockState.AuditWorkerCalls = 0
    $auditMocks.Add('New-IntuneToolboxFeatureWorker', {
        param($RelativePath, $Parameters, $Scopes, $OutputAction)
        $global:IntuneMockState.AuditWorkerCalls++
        $global:IntuneMockState.AuditParameters = $Parameters
        if ($global:IntuneMockState.AuditOutput) { & $OutputAction $global:IntuneMockState.AuditOutput }
        return {}
    })
    $auditMocks.Add('Invoke-InBackground', {
        param($Worker, $Buttons, $BusyLabel, $LogBox, $LogScroll, $OnComplete)
        & $OnComplete
    })
    $auditSearchFunction = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Start-IntuneAuditSearch'
    }, $true).Body.GetScriptBlock()
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.AuditWorkerCalls -eq 0 -and
        (Get-IntuneLogText $TxtAuditLog) -like '*Enter a User*') 'Audit UI rejects blank criteria with a visible warning'
    $TxtAuditTarget.Text = 'Pilot'
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($ListAuditEvents.Items.Count -eq 4 -and $BtnAuditExport.IsEnabled -and
        $global:IntuneMockState.AuditParameters.AsReport -and -not $script:AuditState.Busy -and
        $global:IntuneMockState.AuditParameters.StartDate -eq [datetime]::Today.AddDays(-6) -and
        $global:IntuneMockState.AuditParameters.EndDate -eq [datetime]::Today) 'Audit UI publishes only a completed report and preserves local calendar inputs without culture swaps'
    $ui.Window.UpdateLayout()
    $auditTimeHeader = Find-IntuneColumnHeader -Visual $ListAuditEvents -Column $ListAuditEvents.View.Columns[0]
    $auditTimeHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Assert-IntuneTest ($ListAuditEvents.Items.SortDescriptions[0].PropertyName -eq 'Timestamp' -and
        $ListAuditEvents.Items[0].Id -eq 'event-1') 'Audit timestamp header sorts typed instants rather than localized display strings'
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($ListAuditEvents.Items.SortDescriptions.Count -eq 0 -and $ListAuditEvents.Items[0].Id -eq 'event-4' -and
        $ListAuditEvents.View.Columns[0].Header -eq 'Timestamp (local)') 'New audit search resets prior column sorting and restores newest-first order'
    $ListAuditEvents.SelectedIndex = 3
    Assert-IntuneTest ($TxtAuditDetails.Text -like '*correlation-1*' -and $TxtAuditDetails.Text -like '*192.0.2.1*' -and
        $TxtAuditDetails.Text -like '*Other*' -and $TxtAuditDetails.Text -like '*Old value: Before*New value: After*' -and
        $TxtAuditDetails.Text -like '*Old value: Not supplied*New value: (empty)*') 'Selected audit event shows actor, every target, and old/new property values'
    $ListAuditEvents.SelectedIndex = 0
    Assert-IntuneTest ($TxtAuditDetails.Text -like '*Changed properties: Not supplied*') 'Audit details explicitly identify missing changed properties'
    $auditCsv = [IO.Path]::GetTempFileName()
    try {
        $dialog = [PSCustomObject]@{ FileName = $auditCsv }
        $auditExportPipeline = $guiAst.Find({
            param($node)
            $node -is [Management.Automation.Language.PipelineAst] -and $node.Extent.Text -like '$script:AuditState.Report.Rows*Export-Csv*'
        }, $true)
        & ([scriptblock]::Create($auditExportPipeline.Extent.Text))
        $csvRows = @(Import-Csv -LiteralPath $auditCsv)
        $csvTargets = $csvRows[-1].ResourcesJson | ConvertFrom-Json
        Assert-IntuneTest ($csvRows.Count -eq 4 -and $csvRows[0].TimestampUtc -match '\+00:00$' -and
            $csvTargets.Count -eq 2 -and $csvTargets[1].modifiedProperties[0].oldValue -eq 'Before' -and
            ($csvRows[-1].ActorJson | ConvertFrom-Json).ipAddress -eq '192.0.2.1') 'Audit CSV exports all results with UTC timestamps and intact actor/target/change JSON'
        Assert-IntuneTest ($csvRows[-1].OperationKind -eq 'Update' -and $csvRows[0].OperationKind -eq 'Unknown') 'Audit CSV includes the operation type classification'
    } finally { Remove-Item -LiteralPath $auditCsv -Force }
    $colorRows = @('Create', 'Delete', 'Update', 'Other', 'Unknown') | ForEach-Object -Begin { $offset = 0 } -Process {
        $offset++
        [PSCustomObject]@{ Id = "color-$_"; OperationKind = $_; Operation = "$_ op"; Timestamp = [DateTimeOffset]::UtcNow.AddMinutes(-$offset)
            TimestampLocal = ''; TimestampUtc = ''; Event = [PSCustomObject]@{ actor = $null; resources = @() } }
    }
    $global:IntuneMockState.AuditOutput = [PSCustomObject]@{ Completed = $true; Rows = $colorRows }
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    $ui.Window.UpdateLayout()
    function Find-IntuneVisualText {
        param($Visual, [string]$Text)
        if ($Visual -is [System.Windows.Controls.TextBlock] -and $Visual.Text -eq $Text) { return $Visual }
        for ($childIndex = 0; $childIndex -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Visual); $childIndex++) {
            $found = Find-IntuneVisualText -Visual ([System.Windows.Media.VisualTreeHelper]::GetChild($Visual, $childIndex)) -Text $Text
            if ($found) { return $found }
        }
    }
    function Get-IntuneAuditColorMismatches {
        $expectedKeys = @{ Create = 'AuditCreateBrush'; Delete = 'AuditDeleteBrush'; Update = 'AuditUpdateBrush'; Other = 'AuditOtherBrush' }
        @(for ($rowIndex = 0; $rowIndex -lt $ListAuditEvents.Items.Count; $rowIndex++) {
            $row = $ListAuditEvents.Items[$rowIndex]
            $container = $ListAuditEvents.ItemContainerGenerator.ContainerFromIndex($rowIndex)
            $operationText = Find-IntuneVisualText -Visual $container -Text $row.Operation
            $typeText = Find-IntuneVisualText -Visual $container -Text $row.OperationKind
            if ($expectedKeys.ContainsKey($row.OperationKind)) {
                $expected = $window.Resources[$expectedKeys[$row.OperationKind]].Color
                if ($container.BorderBrush.Color -ne $expected -or $container.BorderThickness.Left -ne 4 -or
                    $operationText.Foreground.Color -ne $expected -or $typeText.Foreground.Color -ne $expected) { $row.OperationKind }
            } elseif ($operationText.Foreground.Color -ne $window.Resources['TextBrush'].Color -and
                $operationText.Foreground.Color -ne $window.Resources['SelectionForeground'].Color) { $row.OperationKind }
        })
    }
    Assert-IntuneTest ((Get-IntuneAuditColorMismatches).Count -eq 0) 'Audit rows show green/red/blue/amber stripes and Operation/Type text, leaving Unknown uncolored'
    $ListAuditEvents.SelectedIndex = 1
    $ui.Window.UpdateLayout()
    Assert-IntuneTest ((Get-IntuneAuditColorMismatches).Count -eq 0 -and
        $ListAuditEvents.ItemContainerGenerator.ContainerFromIndex(1).Background.Color -eq $window.Resources['SelectionBackground'].Color -and
        $TxtAuditDetails.Text -like '*Change type: Delete*') 'Selected audit row keeps its type stripe and color while showing selection and change type'
    $BtnThemeToggle.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    $ui.Window.UpdateLayout()
    Assert-IntuneTest ((Get-IntuneAuditColorMismatches).Count -eq 0 -and
        $window.Resources['AuditDeleteBrush'].Color.ToString() -eq '#FFB91C1C') 'Audit type colors switch to the light-theme palette'
    $BtnThemeToggle.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    $ui.Window.UpdateLayout()
    Assert-IntuneTest ((Get-IntuneAuditColorMismatches).Count -eq 0 -and
        $window.Resources['AuditDeleteBrush'].Color.ToString() -eq '#FFF87171') 'Audit type colors return to the dark-theme palette'
    $legendLabels = @($window.FindName('AuditLegend').Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] } | ForEach-Object Text)
    Assert-IntuneTest (($legendLabels -join ',') -eq 'Create,Delete,Update/Patch,Other' -and
        $ListAuditEvents.View.Columns[1].Header -eq 'Type') 'Audit legend and Type column are shown'
    $auditTypeHeader = Find-IntuneColumnHeader -Visual $ListAuditEvents -Column $ListAuditEvents.View.Columns[1]
    $auditTypeHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    $typeSorted = $ListAuditEvents.Items.SortDescriptions[0].PropertyName -eq 'OperationKind' -and
        $ListAuditEvents.Items[0].OperationKind -eq 'Create' -and $ListAuditEvents.Items[4].OperationKind -eq 'Update' -and
        $ListAuditEvents.View.Columns[1].Header -eq "Type $([char]0x25B2)"
    $auditOperationHeader = Find-IntuneColumnHeader -Visual $ListAuditEvents -Column $ListAuditEvents.View.Columns[2]
    $auditOperationHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Assert-IntuneTest ($typeSorted -and $ListAuditEvents.Items.SortDescriptions[0].PropertyName -eq 'Operation' -and
        $ListAuditEvents.View.Columns[1].Header -eq 'Type') 'Audit Type and Operation columns sort by their own properties'
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($ListAuditEvents.Items.SortDescriptions.Count -eq 0 -and $ListAuditEvents.View.Columns[2].Header -eq 'Operation') 'New audit search resets Type/Operation sorting'
    $global:IntuneMockState.AuditOutput = [PSCustomObject]@{ Completed = $true; Rows = @() }
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($ListAuditEvents.Items.Count -eq 0 -and -not $BtnAuditExport.IsEnabled -and
        $TxtAuditCount.Text -like 'No matching events*' -and $TxtAuditDetails.Text -like 'Select an event*') 'Successful empty audit search clears stale results and details without reporting failure'
    $global:IntuneMockState.AuditOutput = $null
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($null -eq $script:AuditState.Report -and -not $BtnAuditExport.IsEnabled -and
        $TxtAuditCount.Text -like 'Search failed*') 'Failed audit worker cannot appear as a successful no-match search'
    $beforeAuditCalls = $global:IntuneMockState.AuditWorkerCalls
    $DateAuditStart.Text = ''
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.AuditWorkerCalls -eq $beforeAuditCalls -and
        (Get-IntuneLogText $TxtAuditLog) -like '*valid start/end dates*') 'Audit UI rejects blank dates before starting a worker'
    $DateAuditStart.Text = 'not-a-date'
    [void]$auditSearchFunction.InvokeWithContext($auditMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.AuditWorkerCalls -eq $beforeAuditCalls) 'Malformed calendar input cannot silently start a search with a restored date'
    $DateAuditStart.SelectedDate = [datetime]::Today.AddDays(-6)
    $DateAuditStart.Text = [datetime]::Today.AddDays(-6).ToShortDateString()
    $script:AuditState.Busy = $true
    $BtnSignInOut.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Assert-IntuneTest ((Get-IntuneLogText $TxtAuditLog) -like '*Wait for the audit search*') 'Audit search blocks sign-in changes while pages are being retrieved'
    $script:AuditState.Busy = $false
    $ui.Window.FindName('NavProfileManagement').IsChecked = $true
    Assert-IntuneTest ([bool]$ChkAdministrativeTemplates.IsChecked) 'Administrative Templates checkbox starts checked'
    $loadHandler = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Expression.Extent.Text -eq '$BtnPreview' -and $node.Member.Value -eq 'Add_Click'
    }, $true)
    $loadMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $loadMocks.Add('New-IntuneToolboxFeatureWorker', {
        param($RelativePath, $Parameters, $Scopes, $OutputAction)
        $global:IntuneMockState.LoadParameters = $Parameters
        return {}
    })
    $loadMocks.Add('Invoke-InBackground', {})
    [void]$loadHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($loadMocks, $null, @())
    Assert-IntuneTest (($global:IntuneMockState.LoadParameters.ProfileType -join ',') -eq 'SettingsCatalog,DeviceConfiguration,AdministrativeTemplates') 'GUI inventory includes all checked profile types'
    $ChkSettingsCatalog.IsChecked = $false
    $ChkDeviceConfig.IsChecked = $false
    [void]$loadHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($loadMocks, $null, @())
    Assert-IntuneTest (($global:IntuneMockState.LoadParameters.ProfileType -join ',') -eq 'AdministrativeTemplates') 'GUI inventory accepts Administrative Templates as the only selected type'
    $ChkAdministrativeTemplates.IsChecked = $false
    $global:IntuneMockState.LoadParameters = $null
    [void]$loadHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($loadMocks, $null, @())
    Assert-IntuneTest ($null -eq $global:IntuneMockState.LoadParameters) 'GUI rejects inventory when no profile types are checked'
    $ChkSettingsCatalog.IsChecked = $true
    $ChkDeviceConfig.IsChecked = $true
    $ChkAdministrativeTemplates.IsChecked = $true

    $ComboAction.SelectedIndex = 0
    $ComboTargetType.SelectedIndex = 2
    [void]$ListProfiles.Items.Add($templates[0])
    $ListProfiles.SelectAll()
    foreach ($group in $multiGroups[0..1]) { [void]$ListGroups.Items.Add($group) }
    $ListGroups.SelectAll()
    Assert-IntuneTest ($BtnQueueGroups.IsEnabled -and -not $BtnAssignExecute.IsEnabled) 'Highlighted search results alone do not enable Apply before groups are queued'
    $buttonClick = [System.Windows.Controls.Button]::ClickEvent
    $BtnQueueGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    $ListGroups.SelectedItems.Clear()
    $ListQueuedGroups.SelectedItems.Clear()
    Assert-IntuneTest ($ListQueuedGroups.Items.Count -eq 2 -and $BtnAssignExecute.IsEnabled -and
        $ListQueuedGroups.SelectedItems.Count -eq 0 -and $ListGroups.SelectedItems.Count -eq 0) 'Apply is enabled for every queued group without highlighting any group rows'
    $ListQueuedGroups.SelectedItems.Add($ListQueuedGroups.Items[0]) | Out-Null
    $snapshot = Get-AssignmentParameters
    Assert-IntuneTest ($snapshot.TargetGroup.Count -eq 2 -and $snapshot.Profiles.Count -eq 1 -and
        $snapshot.Profiles[0].ApiType -eq 'groupPolicyConfigurations') 'Assignment snapshot includes all queued groups, not just highlighted rows, and selected Administrative Templates'
    $ListQueuedGroups.SelectedItems.Clear()
    $script:BusyButtonCounts[$BtnAssignExecute.Name] = 1
    Update-ProfileCounters
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'Queue updates respect the busy Apply button guard'
    $script:BusyButtonCounts.Remove($BtnAssignExecute.Name)
    $ListProfiles.SelectedItems.Clear()
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'Queued groups never bypass required profile selection'
    $ListProfiles.SelectAll()

    foreach ($searchButtonName in @('$BtnSearchGroup', '$BtnSearchRemoveGroup')) {
        $searchHandler = $guiAst.Find({
            param($node)
            $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
                $node.Expression.Extent.Text -eq $searchButtonName -and $node.Member.Value -eq 'Add_Click'
        }, $true)
        $searchMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
        $searchMocks.Add('New-IntuneToolboxFeatureWorker', {
            param($RelativePath, $Parameters, $Scopes, $OutputAction)
            & $OutputAction ([PSCustomObject]@{ Id = 'group-3'; DisplayName = 'Third group' })
            & $OutputAction ([PSCustomObject]@{ Id = 'GROUP-1'; DisplayName = 'Duplicate ID' })
            return {}
        })
        $searchMocks.Add('Invoke-InBackground', {
            param($Worker, $Buttons, $BusyLabel, $LogBox, $LogScroll, $DarkMode, $OnComplete)
            $global:IntuneMockState.SearchCompletion = $OnComplete
        })
        $TxtGroupSearch.Text = 'group'
        $TxtRemoveGroupSearch.Text = 'group'
        [void]$searchHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($searchMocks, $null, @())
        $_groupList = if ($searchButtonName -eq '$BtnSearchGroup') { $ListGroups } else { $ListRemoveGroups }
        & $global:IntuneMockState.SearchCompletion
        Assert-IntuneTest ($_groupList.Items.Count -eq 2 -and $ListQueuedGroups.Items.Count -eq 2) 'Actual search completion replaces results without clearing queued assignments'
    }
    $ListGroups.SelectAll()
    $BtnQueueGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest ($ListQueuedGroups.Items.Count -eq 3) 'Groups accumulate across searches and duplicate IDs are ignored case-insensitively'
    Assert-IntuneTest ($snapshot.TargetGroup.Count -eq 2) 'Previously captured assignment snapshot is independent of later queue edits'
    $ListQueuedGroups.SelectedItem = $ListQueuedGroups.Items[2]
    $BtnUnqueueGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest ($ListQueuedGroups.Items.Count -eq 2 -and $BtnAssignExecute.IsEnabled) 'Remove selected edits the assignment queue without requiring other rows to be highlighted'
    $ComboAction.SelectedIndex = 1
    Assert-IntuneTest ((Get-AssignmentParameters).TargetGroup.Count -eq 2 -and $BtnAssignExecute.IsEnabled) 'Replace uses the entire persistent assignment queue'
    $impact = Get-AssignmentReplaceImpact 'include'
    Assert-IntuneTest ($impact -like '*direct include assignments will be replaced*' -and
        $impact -like '*other type will be preserved*' -and $impact -like '*existing filter*') 'Replace confirmation describes direction-wide replacement and preservation'
    $ComboIncludeExclude.SelectedIndex = 1
    foreach ($index in @(0, 1)) {
        $ComboTargetType.SelectedIndex = $index
        Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'Exclude Replace with All Users or All Devices is disabled'
    }
    $ComboTargetType.SelectedIndex = 2
    Assert-IntuneTest ($BtnAssignExecute.IsEnabled) 'Exclude Replace with a queued group remains enabled'
    $ComboIncludeExclude.SelectedIndex = 0
    $ComboAction.SelectedIndex = 2
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'Group Remove requires its own independent queue'
    $ListRemoveGroups.SelectAll()
    $BtnQueueRemoveGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    $ListRemoveGroups.SelectedItems.Clear()
    $ListQueuedRemoveGroups.SelectedItems.Clear()
    $removalSnapshot = Get-AssignmentParameters
    Assert-IntuneTest ($BtnAssignExecute.IsEnabled -and $removalSnapshot.RemoveGroup.Count -eq 2 -and
        -not $removalSnapshot.ContainsKey('TargetType') -and $ListQueuedGroups.Items.Count -eq 2) 'Remove snapshot uses every removal-queue group without unrelated Add parameters or highlighting'
    $ListQueuedRemoveGroups.SelectAll()
    $BtnUnqueueRemoveGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest ($ListQueuedRemoveGroups.Items.Count -eq 0 -and -not $BtnAssignExecute.IsEnabled) 'Removing all queued removal groups disables Apply'
    $ComboRemoveScope.SelectedIndex = 1
    foreach ($typeIndex in @(0, 1, 2)) {
        $ComboRemoveType.SelectedIndex = $typeIndex
        $allSnapshot = Get-AssignmentParameters
        $expectedType = @('include', 'exclude', 'both')[$typeIndex]
        $detail = Get-AssignmentRemoveTargetDetail $allSnapshot
        Assert-IntuneTest ($BtnAssignExecute.IsEnabled -and $allSnapshot.RemoveType -eq $expectedType -and
            -not $allSnapshot.ContainsKey('RemoveGroup') -and [System.Windows.Controls.Grid]::GetRow($ComboRemoveType.Parent) -eq 1 -and
            [System.Windows.Controls.Grid]::GetRow($PanelRemoveGroup) -eq 2 -and $PanelRemoveGroup.Parent.RowDefinitions.Count -eq 3 -and
            (($expectedType -eq 'both' -and $detail -eq 'ALL direct assignments') -or
             ($expectedType -ne 'both' -and $detail -eq "ALL direct $expectedType assignments"))) "All-target Remove exposes $expectedType and confirms its exact scope"
    }
    $ComboRemoveType.SelectedIndex = -1
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'All-target Remove requires an assignment type'
    $ComboRemoveType.SelectedIndex = 1
    $ComboRemoveScope.SelectedIndex = 0
    $ListRemoveGroups.SelectAll()
    $BtnQueueRemoveGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    $BtnClearQueuedRemoveGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest ($ListQueuedRemoveGroups.Items.Count -eq 0 -and $ListQueuedGroups.Items.Count -eq 2) 'Clear removal queue leaves assignment queue unchanged'
    $ComboAction.SelectedIndex = 0
    $BtnClearQueuedGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled -and $ListQueuedGroups.Items.Count -eq 0) 'Clear assignment queue disables group Apply'
    $ListGroups.SelectAll()
    $BtnQueueGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    $script:AllFilters = @([PSCustomObject]@{ Id = 'filter-ui'; DisplayName = 'UI test filter' })
    $ComboFilterMode.SelectedIndex = 1
    Assert-IntuneTest (-not $BtnAssignExecute.IsEnabled) 'Enabled assignment filter still requires a selected filter'
    [void]$ListFilters.Items.Add($script:AllFilters[0])
    $ListFilters.SelectedIndex = 0
    Assert-IntuneTest ($BtnAssignExecute.IsEnabled -and (Get-AssignmentParameters).AssignmentFilter.Id -eq 'filter-ui') 'Selected optional filter is captured for all queued groups'
    $ComboFilterMode.SelectedIndex = 0
    $ListRemoveGroups.SelectAll()
    $BtnQueueRemoveGroups.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    $BtnRenameReset.RaiseEvent([System.Windows.RoutedEventArgs]::new($buttonClick))
    Assert-IntuneTest ($ListQueuedGroups.Items.Count -eq 0 -and $ListQueuedRemoveGroups.Items.Count -eq 0 -and
        $ListGroups.Items.Count -eq 0 -and $ListRemoveGroups.Items.Count -eq 0 -and -not $BtnAssignExecute.IsEnabled) 'Form reset clears both queues and search results safely'

    $exportHandler = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Expression.Extent.Text -eq '$BtnExportCsv' -and $node.Member.Value -eq 'Add_Click'
    }, $true)
    $exportPipeline = $exportHandler.Arguments[0].ScriptBlock.Find({
        param($node)
        $node -is [Management.Automation.Language.PipelineAst] -and $node.Extent.Text -like '*Select-Object CurrentName*Export-Csv*'
    }, $true)
    $script:AllProfiles.Add($templates[0])
    $global:IntuneMockState.ExportedProfiles = [System.Collections.Generic.List[object]]::new()
    $exportMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $exportMocks.Add('Export-Csv', {
        param([Parameter(ValueFromPipeline)]$InputObject, $Path, [switch]$NoTypeInformation, $Encoding)
        process { $global:IntuneMockState.ExportedProfiles.Add($InputObject) }
    })
    $dlg = [PSCustomObject]@{ FileName = 'unused-offline-test.csv' }
    [void]([scriptblock]::Create($exportPipeline.Extent.Text)).InvokeWithContext($exportMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.ExportedProfiles.Count -eq 1 -and
        $global:IntuneMockState.ExportedProfiles[0].ProfileType -eq 'Administrative Templates' -and
        ($global:IntuneMockState.ExportedProfiles[0].PSObject.Properties.Name -join ',') -eq 'CurrentName,NewName,ProfileType,Assignments,Succeeded,Compliant,Id') 'Existing CSV export pipeline includes Administrative Templates with the unchanged column schema'
    $script:AllProfiles.Clear()

    $ui.Window.FindName('NavDuplicateDevices').IsChecked = $true
    Assert-IntuneTest ($MainTabs.SelectedIndex -eq 3 -and $TxtPageTitle.Text -eq 'Duplicate Devices') 'Duplicate Devices sidebar opens the correct page'
    Assert-IntuneTest (-not $BtnDuplicateDelete.IsEnabled -and -not $BtnDuplicateExport.IsEnabled) 'Duplicate actions start safely disabled'
    $testTenant = '11111111-1111-1111-1111-111111111111'
    $script:GraphState.ExpectedTenant = $testTenant
    $eligibleRow = [PSCustomObject]@{ GroupId = 'Hardware-1'; MatchType = 'Hardware'; Id = 'device-1'; DeviceName = 'Old device'; CanDelete = $true; ProtectionReason = ''; SerialNumber = 'SERIAL'; UserPrincipalName = '' }
    $protectedRow = [PSCustomObject]@{ GroupId = 'Hardware-1'; MatchType = 'Hardware'; Id = 'device-2'; DeviceName = 'Keeper'; CanDelete = $false; ProtectionReason = 'Suggested keeper'; SerialNumber = 'SERIAL'; UserPrincipalName = '' }
    $script:DuplicateState.Report = [PSCustomObject]@{ TenantId = $testTenant; Rows = @($eligibleRow, $protectedRow) }
    $script:DuplicateState.Valid = $true
    Update-DuplicateDeviceFilter
    Assert-IntuneTest ($ListDuplicateDevices.SelectedItems.Count -eq 0 -and -not $BtnDuplicateDelete.IsEnabled -and $BtnDuplicateExport.IsEnabled) 'Loaded duplicate report never auto-selects records'
    [void]$ListDuplicateDevices.SelectedItems.Add($eligibleRow)
    Assert-IntuneTest $BtnDuplicateDelete.IsEnabled 'Eligible duplicate selection enables deletion'
    [void]$ListDuplicateDevices.SelectedItems.Add($protectedRow)
    Assert-IntuneTest (-not $BtnDuplicateDelete.IsEnabled) 'Mixed keeper/candidate selection disables deletion'
    $TxtDuplicateFilter.Text = 'keeper'
    Assert-IntuneTest ($ListDuplicateDevices.Items.Count -eq 1 -and $script:DuplicateState.Report.Rows.Count -eq 2) 'Duplicate text filter does not truncate the export report'
    $TxtDuplicateFilter.Text = ''
    $ComboDuplicateMatch.SelectedIndex = 3
    Assert-IntuneTest ($ListDuplicateDevices.Items.Count -eq 0) 'Duplicate match-type filter isolates name-only candidates'
    $ComboDuplicateMatch.SelectedIndex = 0
    $columns = @($script:DuplicateState.Report.Rows | Select-Object -Property $script:DuplicateExportColumns | ConvertTo-Csv -NoTypeInformation)
    Assert-IntuneTest ($columns.Count -eq 3 -and $columns[0] -like '*"ProtectionReason"*' -and $columns[0] -like '*"TenantId"*' -and $columns[0] -notlike '*Fingerprint*') 'Duplicate CSV schema includes context and protection without internal fingerprints'
    $script:GraphState.ExpectedTenant = '22222222-2222-2222-2222-222222222222'
    Update-DuplicateDeviceState
    Assert-IntuneTest (-not $script:DuplicateState.Valid -and $ListDuplicateDevices.Items.Count -eq 0 -and -not $BtnDuplicateDelete.IsEnabled) 'Tenant change invalidates duplicate report and selection'
    $script:GraphState.ExpectedTenant = ''
    $scanFunction = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Start-IntuneDuplicateScan'
    }, $true)
    $scanCompletionAssignment = $scanFunction.Body.Find({
        param($node)
        $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$onComplete'
    }, $true)
    $scanCompletion = $scanCompletionAssignment.Right.Find({
        param($node)
        $node -is [Management.Automation.Language.ScriptBlockExpressionAst]
    }, $true).ScriptBlock.GetScriptBlock()
    $state = $script:DuplicateState
    $graphState = $script:GraphState
    $graphState.ExpectedTenant = $testTenant
    $bag = [System.Collections.Concurrent.ConcurrentBag[object]]::new()
    $bag.Add([PSCustomObject]@{ TenantId = $testTenant; Rows = @() })
    $state.Busy = $true
    & $scanCompletion
    Assert-IntuneTest ($state.Valid -and -not $state.Busy -and $state.Report.Rows.Count -eq 0 -and
        $state.Message -like '*no duplicate*' -and -not $BtnDuplicateDelete.IsEnabled) 'Successful zero-result duplicate scan is distinguishable from failure'
    $bag = [System.Collections.Concurrent.ConcurrentBag[object]]::new()
    & $scanCompletion
    Assert-IntuneTest (-not $state.Valid -and $null -eq $state.Report -and -not $BtnDuplicateExport.IsEnabled -and
        $state.Message -like '*failed*') 'Failed duplicate scan leaves no old report actionable'
    $deleteHandler = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Expression.Extent.Text -eq '$BtnDuplicateDelete' -and $node.Member.Value -eq 'Add_Click'
    }, $true)
    $deleteCompletionAssignment = $deleteHandler.Arguments[0].ScriptBlock.Find({
        param($node)
        $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$onComplete'
    }, $true)
    $deleteCompletion = $deleteCompletionAssignment.Right.Find({
        param($node)
        $node -is [Management.Automation.Language.ScriptBlockExpressionAst]
    }, $true).ScriptBlock.GetScriptBlock()
    $global:IntuneMockState.Refreshes = 0
    $refreshMock = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $refreshMock.Add('Start-IntuneDuplicateScan', { $global:IntuneMockState.Refreshes++ })
    $bag.Add([PSCustomObject]@{ Id = 'device-1'; Status = 'Failed'; Message = 'Mock failure' })
    $state.Busy = $true
    [void]$deleteCompletion.InvokeWithContext($refreshMock, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.Refreshes -eq 1 -and $state.Outcomes.Count -eq 1 -and
        -not $state.Valid -and -not $BtnDuplicateDelete.IsEnabled) 'Delete completion retains outcomes and requests a fresh scan without enabling stale deletion'
    $global:IntuneMockState.DuplicateReport = [PSCustomObject]@{ TenantId = $testTenant; Rows = @($eligibleRow, $protectedRow) }
    $scanMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $scanMocks.Add('New-IntuneToolboxFeatureWorker', {
        param($RelativePath, $Parameters, $Scopes, $OutputAction)
        & $OutputAction $global:IntuneMockState.DuplicateReport
        return {}
    })
    $scanMocks.Add('Invoke-InBackground', {
        param($Worker, $Buttons, $BusyLabel, $LogBox, $LogScroll, $DarkMode, $OverlayMessage, $OnComplete)
        & $OnComplete
    })
    [void]$scanFunction.Body.GetScriptBlock().InvokeWithContext($scanMocks, $null, @())
    Assert-IntuneTest ($state.Valid -and -not $state.Busy -and $ListDuplicateDevices.Items.Count -eq 2 -and
        $ListDuplicateDevices.SelectedItems.Count -eq 0) 'Actual scan completion closures publish report rows without auto-selection'
    Clear-DuplicateReport 'Test complete'
    $script:GraphState.ExpectedTenant = ''
    $ui.Window.FindName('NavProfileManagement').IsChecked = $true
    $sortList = $ui.Window.FindName('ListProfiles')
    foreach ($sortProfile in $sortProfiles) { [void]$sortList.Items.Add($sortProfile) }
    $succeededColumn = $sortList.View.Columns[4]
    $succeededHeader = Find-IntuneColumnHeader -Visual $sortList -Column $succeededColumn
    $nameHeader = Find-IntuneColumnHeader -Visual $sortList -Column $sortList.View.Columns[0]
    Assert-IntuneTest ($null -ne $succeededHeader -and $null -ne $nameHeader) 'WPF generates sortable profile column headers'
    $clickEvent = [System.Windows.Controls.GridViewColumnHeader]::ClickEvent
    $succeededHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest (($sortList.Items.SucceededSortValue -join ',') -eq '-1,-1,-1,-1,0,1,2,10' -and
        $succeededColumn.Header -eq "Succeeded $([char]0x25B2)") 'Succeeded header sorts mixed counts numerically ascending'
    $succeededHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest (($sortList.Items.SucceededSortValue -join ',') -eq '10,2,1,0,-1,-1,-1,-1' -and
        $succeededColumn.Header -eq "Succeeded $([char]0x25BC)") 'Succeeded header toggles descending with unavailable counts last'
    $nameHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest (($sortList.Items.CurrentName -join ',') -eq (($sortProfiles.CurrentName | Sort-Object) -join ',')) 'Other profile columns retain their existing sorting'
    $succeededHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest (($sortList.Items.SucceededSortValue -join ',') -eq '-1,-1,-1,-1,0,1,2,10') 'Switching back to Succeeded resets to ascending'
    $sortList.Items.Clear()
    foreach ($sortProfile in $sortProfiles | Where-Object SucceededSortValue -eq -1) { [void]$sortList.Items.Add($sortProfile) }
    $succeededHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest ($sortList.Items.Count -eq 4 -and @($sortList.Items | Where-Object SucceededSortValue -ne -1).Count -eq 0) 'Succeeded sorting handles all-unavailable counts'
    $sortList.Items.Clear()
    $succeededHeader.RaiseEvent([System.Windows.RoutedEventArgs]::new($clickEvent))
    Assert-IntuneTest ($sortList.Items.Count -eq 0) 'Succeeded sorting handles an empty profile list'

    $completion = New-IntuneTestCompletion
    & $completion
    Assert-IntuneTest (-not $script:IsConnected -and $TxtGraphConnectionStatus.Text -eq 'Not connected' -and
        $BtnSignInOut.Content -eq 'Sign in') 'Disconnected background completion does not report a connection'
    $script:GraphState.Connected = $true
    $script:GraphState.Account = 'background@example.test'
    $script:GraphState.Tenant = '11111111-1111-1111-1111-111111111111'
    & $completion
    Assert-IntuneTest ($script:IsConnected -and $script:GraphUser -eq $script:GraphState.Account -and
        $script:GraphTenantId -eq $script:GraphState.Tenant -and $TxtGraphConnectionStatus.Text -eq 'Connected' -and
        $BtnSignInOut.Content -eq 'Sign out' -and $TxtTenantName.Text -eq $script:GraphState.Account -and
        $TxtTenantName.ToolTip -eq "User: $($script:GraphState.Account)`nTenant ID: $($script:GraphState.Tenant)" -and
        $EllipseStatus.Fill.Color.ToString() -eq '#FF16A34A') 'Background completion synchronizes original connection state and sidebar'
    $script:GraphState.Account = ''
    & $completion
    Assert-IntuneTest ($TxtTenantName.Text -eq $script:GraphState.Tenant -and $script:GraphUser -eq '') 'Connection sidebar falls back to tenant when account is empty'
    $failedCompletion = New-IntuneTestCompletion -WorkerFailed
    & $failedCompletion
    Assert-IntuneTest ($script:IsConnected -and $TxtGraphConnectionStatus.Text -eq 'Connected') 'Worker failure does not hide an authenticated Graph connection'
    $signInOutHandler = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.InvokeMemberExpressionAst] -and
            $node.Expression.Extent.Text -eq '$BtnSignInOut' -and $node.Member.Value -eq 'Add_Click'
    }, $true)
    $global:IntuneMockState.Disconnects = 0
    $graphMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $graphMocks.Add('Import-Module', {})
    $graphMocks.Add('Disconnect-MgGraph', { $global:IntuneMockState.Disconnects++ })
    $script:DeviceLookupState.Busy = $true
    [void]$signInOutHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($graphMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.Disconnects -eq 0 -and $script:IsConnected) 'Sign-out is blocked during a device lookup'
    $script:DeviceLookupState.Busy = $false
    $script:DeviceLookupState.Rows = @([PSCustomObject]@{ DeviceName = 'old-tenant-device' })
    [void]$ListDLDevices.Items.Add($script:DeviceLookupState.Rows[0])
    [void]$signInOutHandler.Arguments[0].ScriptBlock.GetScriptBlock().InvokeWithContext($graphMocks, $null, @())
    Assert-IntuneTest ($script:DeviceLookupState.Rows.Count -eq 0 -and $ListDLDevices.Items.Count -eq 0 -and -not $BtnDLExport.IsEnabled) 'Sign-out clears tenant-bound device lookup results'
    Assert-IntuneTest ($global:IntuneMockState.Disconnects -eq 1 -and -not $script:IsConnected -and
        -not $script:GraphState.Connected -and $script:GraphState.ExpectedTenant -eq '' -and
        $script:GraphUser -eq '' -and $script:GraphTenantId -eq '' -and $TxtTenantName.Text -eq '' -and
        $TxtGraphConnectionStatus.Text -eq 'Not connected' -and $BtnSignInOut.Content -eq 'Sign in') 'Sign out uses synchronized connection flag and clears state without live Graph calls'
    & $completion
    Assert-IntuneTest (-not $script:IsConnected -and $TxtGraphConnectionStatus.Text -eq 'Not connected') 'Completion reads current shared state after sign out'

    $testTenant = '11111111-1111-1111-1111-111111111111'
    $script:GraphState.ExpectedTenant = $testTenant
    $global:IntuneMockState.GrantedScopes = @('User.Read')
    $global:IntuneMockState.Connects = [System.Collections.Generic.List[object]]::new()
    $global:IntuneMockState.ConnectBehavior = 'Grant'
    $consentMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $consentMocks.Add('Import-Module', {})
    $consentMocks.Add('Update-TenantInfo', {})
    $consentMocks.Add('Get-MgContext', {
        [PSCustomObject]@{ Account = 'tester@example.test'; TenantId = '11111111-1111-1111-1111-111111111111'; Scopes = $global:IntuneMockState.GrantedScopes }
    })
    $consentMocks.Add('Connect-MgGraph', {
        param($Scopes, $NoWelcome, $ContextScope, $TenantId, $ErrorAction)
        $global:IntuneMockState.Connects.Add([PSCustomObject]@{ Scopes = $Scopes; TenantId = $TenantId })
        switch ($global:IntuneMockState.ConnectBehavior) {
            'Cancel' { throw 'User canceled authentication.' }
            'NoConsent' { }
            default { $global:IntuneMockState.GrantedScopes = $Scopes }
        }
    })
    $requestScan = { Request-IntuneToolboxScopes -Scopes @('DeviceManagementManagedDevices.Read.All') }
    $TxtGraphConnectionStatus.Text = 'Connected'
    $note = $requestScan.InvokeWithContext($consentMocks, $null, @())
    $connect = $global:IntuneMockState.Connects[0]
    Assert-IntuneTest ($global:IntuneMockState.Connects.Count -eq 1 -and $connect.TenantId -eq $testTenant -and
        'User.Read' -in $connect.Scopes -and 'DeviceManagementManagedDevices.Read.All' -in $connect.Scopes -and
        "$note" -like '*Granted*DeviceManagementManagedDevices.Read.All*') 'Missing permissions are requested on the UI thread for the current tenant'
    $note = $requestScan.InvokeWithContext($consentMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.Connects.Count -eq 1 -and "$note" -eq '') 'Granted permissions do not prompt again'
    $global:IntuneMockState.GrantedScopes = @('User.Read', 'DeviceManagementManagedDevices.ReadWrite.All')
    [void]$requestScan.InvokeWithContext($consentMocks, $null, @())
    Assert-IntuneTest ($global:IntuneMockState.Connects.Count -eq 1) 'Existing write permission satisfies the read-only scan'
    $global:IntuneMockState.GrantedScopes = @('User.Read')
    $global:IntuneMockState.ConnectBehavior = 'Cancel'
    $TxtGraphConnectionStatus.Text = 'Connected'
    $failure = ''
    try { [void]$requestScan.InvokeWithContext($consentMocks, $null, @()) } catch { $failure = $_.Exception.Message }
    Assert-IntuneTest ($failure -like '*canceled*' -and $TxtGraphConnectionStatus.Text -eq 'Connected') 'Cancelled sign-in fails clearly and restores the status text'
    $global:IntuneMockState.ConnectBehavior = 'NoConsent'
    $failure = ''
    try { [void]$requestScan.InvokeWithContext($consentMocks, $null, @()) } catch { $failure = $_.Exception.Message }
    Assert-IntuneTest ($failure -like '*did not grant*administrator*') 'Sign-in without the required consent fails clearly'
    $global:IntuneMockState.ConnectBehavior = 'Cancel'
    $global:IntuneMockState.WorkerOutputs = 0
    $workerFactory = {
        New-IntuneToolboxFeatureWorker -RelativePath 'Get-IntuneDuplicateDevices.ps1' -Parameters @{ AsReport = $true } `
            -Scopes @('DeviceManagementManagedDevices.Read.All') -OutputAction { $global:IntuneMockState.WorkerOutputs++ }
    }
    $deniedWorker = @($workerFactory.InvokeWithContext($consentMocks, $null, @()))[0]
    Assert-IntuneTest ($deniedWorker -isnot [scriptblock] -and $deniedWorker.PermissionError -like '*canceled*' -and
        $deniedWorker.FeaturePath -like '*Features*Get-IntuneDuplicateDevices.ps1') 'Feature workers are plain data that carry the permission failure'
    Invoke-InBackground -Worker $deniedWorker -Buttons @($BtnDuplicateScan) -BusyLabel 'Testing...' -LogBox $TxtDuplicateLog `
        -LogScroll $DuplicateLogScroll
    Wait-IntuneBackground { $BtnDuplicateScan.Content -ne 'Testing...' }
    Assert-IntuneTest ((Get-IntuneLogText $TxtDuplicateLog) -like '*Microsoft Graph permission request failed:*' -and
        $global:IntuneMockState.WorkerOutputs -eq 0) 'Failed permission request stops the worker before it runs'
    $workerAst = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'New-IntuneToolboxFeatureWorker'
    }, $true)
    $backgroundAst = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-InBackground'
    }, $true)
    Assert-IntuneTest ($backgroundAst.Extent.Text -match '\$job\.RunnerPath -Path \$job\.FeaturePath -Parameters \$featureParameters -NonInteractive') 'GUI workers never sign in from a background thread'
    $workerScriptText = [regex]::Match($backgroundAst.Extent.Text, "(?s)\`$workerScript = @'(.*?)'@").Groups[1].Value
    Assert-IntuneTest ($workerScriptText.Length -gt 0 -and $workerAst.Extent.Text -notmatch 'GetNewClosure' -and
        $workerScriptText -notmatch 'Dispatcher|\$OutputAction') 'Background workers never run UI-runspace script blocks or block on the UI dispatcher'
    $script:GraphState.ExpectedTenant = ''
    $script:GraphState.Connected = $false
    $TxtGraphConnectionStatus.Text = 'Not connected'

    $ui.Window.FindName('NavDuplicateDevices').IsChecked = $true
    $state = $script:DuplicateState
    $script:GraphState.ExpectedTenant = $testTenant
    $global:IntuneMockState.Stops = 0
    $global:IntuneMockState.ScanComplete = $null
    $global:IntuneMockState.ScanOverlay = ''
    $cancelMocks = [System.Collections.Generic.Dictionary[string,scriptblock]]::new()
    $cancelMocks.Add('New-IntuneToolboxFeatureWorker', {
        param($RelativePath, $Parameters, $Scopes, $OutputAction)
        & $OutputAction ([PSCustomObject]@{ TenantId = '11111111-1111-1111-1111-111111111111'; Rows = @($eligibleRow) })
        return {}
    })
    $cancelMocks.Add('Invoke-InBackground', {
        param($Worker, $Buttons, $BusyLabel, $LogBox, $LogScroll, $DarkMode, $OverlayMessage, $OnComplete, $CancelHandle)
        $CancelHandle.Stop = { $global:IntuneMockState.Stops++ }
        $global:IntuneMockState.ScanComplete = $OnComplete
        $global:IntuneMockState.ScanOverlay = $OverlayMessage
    })
    [void]$scanFunction.Body.GetScriptBlock().InvokeWithContext($cancelMocks, $null, @())
    Assert-IntuneTest ($state.Busy -and $BtnDuplicateCancel.IsEnabled -and -not $BtnDuplicateDelete.IsEnabled -and
        -not $global:IntuneMockState.ScanOverlay) 'Scan leaves progress and cancellation accessible without a blocking overlay'
    $BtnDuplicateCancel.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    Assert-IntuneTest ($global:IntuneMockState.Stops -eq 1 -and -not $BtnDuplicateCancel.IsEnabled) 'Cancel stops the scan worker once'
    & $global:IntuneMockState.ScanComplete
    Update-DuplicateDeviceState
    Assert-IntuneTest (-not $state.Valid -and $null -eq $state.Report -and -not $state.Busy -and $state.Message -like '*cancelled*' -and
        -not $BtnDuplicateDelete.IsEnabled -and -not $BtnDuplicateExport.IsEnabled -and -not $BtnDuplicateCancel.IsEnabled) 'Cancelled scan publishes no report even if results arrived'
    $state.Busy = $true
    Update-DuplicateDeviceState
    Assert-IntuneTest (-not $BtnDuplicateCancel.IsEnabled) 'Deletion runs cannot be cancelled'
    $state.Busy = $false
    $completionHandle = @{ Stop = { 'pending' } }
    $completion = New-IntuneTestCompletion -CancelHandle $completionHandle
    & $completion
    Assert-IntuneTest ($null -eq $completionHandle.Stop) 'Background completion clears the cancel hook'

    $global:IntuneMockState.BackgroundDone = $false
    $liveHandle = @{ Stop = $null }
    $state.Busy = $true
    $state.Cancel = $liveHandle
    $state.ScanTimer = [Diagnostics.Stopwatch]::StartNew()
    $sleepWorker = [scriptblock]::Create('param($WriteLog) & $WriteLog "Requesting inventory page 1 (waiting for Graph)..." "INFO"; Start-Sleep -Seconds 60')
    Invoke-InBackground -Worker $sleepWorker -Buttons @($BtnDuplicateScan) -BusyLabel 'Testing...' -LogBox $TxtDuplicateLog `
        -LogScroll $DuplicateLogScroll -OnComplete {
            $script:DuplicateState.Busy = $false
            $script:DuplicateState.Cancel = $null
            $script:DuplicateState.ScanTimer.Stop()
            $global:IntuneMockState.BackgroundDone = $true
        } -CancelHandle $liveHandle
    Wait-IntuneBackground { $TxtDuplicateCount.Text -like '*waiting for Graph*Elapsed:*' }
    Assert-IntuneTest ($state.Busy -and $TxtDuplicateCount.Text -like '*waiting for Graph*Elapsed:*') 'UI timer shows last scan phase and elapsed time while a background request waits'
    $stopTimer = [Diagnostics.Stopwatch]::StartNew()
    & $liveHandle.Stop
    while (-not $global:IntuneMockState.BackgroundDone -and $stopTimer.Elapsed.TotalSeconds -lt 15) {
        $frame = [System.Windows.Threading.DispatcherFrame]::new()
        [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
            [System.Windows.Threading.DispatcherPriority]::Background, [Action]{ $frame.Continue = $false })
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
        Start-Sleep -Milliseconds 50
    }
    Assert-IntuneTest ($global:IntuneMockState.BackgroundDone -and $stopTimer.Elapsed.TotalSeconds -lt 15 -and
        $BtnDuplicateScan.IsEnabled -and $null -eq $liveHandle.Stop) 'Cancel hook stops a running background worker and restores the buttons'
    $state.Busy = $false
    $state.Cancel = $null
    $state.ScanTimer.Stop()

    $global:IntuneMockState.BackgroundDone = $false
    $errorWorker = [scriptblock]::Create('Write-Error "Synthetic background error"')
    Invoke-InBackground -Worker $errorWorker -Buttons @($BtnDLLookup) -BusyLabel 'Testing...' `
        -LogBox $TxtDeviceLookupLog -LogScroll $DeviceLookupLogScroll `
        -OnComplete { $global:IntuneMockState.BackgroundDone = $true }
    Wait-IntuneBackground { $global:IntuneMockState.BackgroundDone }
    Assert-IntuneTest ((Get-IntuneLogText $TxtDeviceLookupLog) -like '*Background task error: Synthetic background error*') 'Non-terminating worker errors are surfaced in Activity'

    # End-to-end: real runner + worker script + queues, with a fake Graph module supplying a signed-in context.
    $e2eRoot = Join-Path ([IO.Path]::GetTempPath()) ("IntuneToolboxE2E-" + [guid]::NewGuid().ToString('N'))
    $fakeModuleDir = Join-Path $e2eRoot 'Modules\Microsoft.Graph.Authentication'
    [void](New-Item -ItemType Directory -Path $fakeModuleDir -Force)
    Set-Content -LiteralPath (Join-Path $fakeModuleDir 'Microsoft.Graph.Authentication.psm1') -Value @'
function Get-MgContext {
    [PSCustomObject]@{ TenantId = 'e2e-tenant'; Account = 'e2e@contoso.test'; Scopes = @('DeviceManagementConfiguration.ReadWrite.All', 'DeviceManagementApps.Read.All', 'DeviceManagementManagedDevices.Read.All') }
}
function Connect-MgGraph { throw 'Connect-MgGraph must not be called from a GUI worker.' }
function Invoke-MgGraphRequest {
    [CmdletBinding()]
    param($Uri, $Method, $OutputType)
    if ($Uri -like '*skiptoken*') { return @{ value = @(); '@odata.nextLink' = $null } }
    if ($Uri -like '*deviceManagement/managedDevices*') {
        if ([uri]::UnescapeDataString([string]$Uri) -like '*FAIL-PC*') { throw 'Synthetic 403 Forbidden' }
        if ($Uri -match '/managedDevices/e2e-device\?') {
            return @{ id = 'e2e-device'; enrollmentProfileName = 'E2E profile' }
        }
        return @{ value = @(@{ id = 'e2e-device'; deviceName = 'E2E-PC'; serialNumber = 'E2E-SERIAL'
            manufacturer = 'E2E Manufacturer'; model = 'E2E Model'; operatingSystem = 'Windows';
            osVersion = '10.0.26100.1234'; isEncrypted = $true; complianceState = 'compliant'
            enrolledDateTime = '2026-03-04T11:00:00Z' }) }
    }
    return @{ value = @(@{
        id = 'e2e-audit'; activityDateTime = [DateTimeOffset]::Now.ToString('o'); activity = 'Update policy'
        actor = @{ userPrincipalName = 'e2e@contoso.test' }; resources = @(@{ displayName = 'E2E policy' })
    }); '@odata.nextLink' = 'https://graph.microsoft.com/beta/deviceManagement/auditEvents?$skiptoken=e2e' }
}
Export-ModuleMember -Function Get-MgContext, Connect-MgGraph, Invoke-MgGraphRequest
'@
    $stubFeature = Join-Path $e2eRoot 'Stub-Feature.ps1'
    Set-Content -LiteralPath $stubFeature -Value @'
param([string]$Name, [switch]$SkipGraphConnect, [switch]$PassThru, [scriptblock]$LogAction)
& $LogAction "Stub feature ran for $Name" 'OK'
foreach ($index in 1..3) { [PSCustomObject]@{ Name = "$Name-$index"; SkipGraphConnect = [bool]$SkipGraphConnect } }
'@
    $savedModulePath = $env:PSModulePath
    $env:PSModulePath = (Join-Path $e2eRoot 'Modules') + [IO.Path]::PathSeparator + $savedModulePath
    try {
        $e2eItems = [System.Collections.Generic.List[object]]::new()
        $e2eState = @{ ExpectedTenant = 'e2e-tenant' }
        $global:IntuneMockState.BackgroundDone = $false
        $e2eWorker = [PSCustomObject]@{
            FeaturePath = $stubFeature
            RunnerPath = Join-Path $toolboxRoot 'Shared\Invoke-IntuneToolboxOperation.ps1'
            Parameters = @{ Name = 'Profile' }
            Scopes = @('DeviceManagementConfiguration.Read.All')
            State = $e2eState
            PermissionNote = $null
            PermissionError = $null
            OutputAction = { param($Item) $e2eItems.Add($Item) }.GetNewClosure()
        }
        Invoke-InBackground -Worker $e2eWorker -Buttons @($BtnDuplicateScan) -BusyLabel 'Testing...' -LogBox $TxtDuplicateLog `
            -LogScroll $DuplicateLogScroll -OnComplete { $global:IntuneMockState.BackgroundDone = $true }
        Wait-IntuneBackground { $global:IntuneMockState.BackgroundDone }
        $e2eLog = Get-IntuneLogText $TxtDuplicateLog
        Assert-IntuneTest ($global:IntuneMockState.BackgroundDone -and $BtnDuplicateScan.IsEnabled -and $BtnDuplicateScan.Content -ne 'Testing...') 'Signed-in background worker completes and restores the buttons'
        Assert-IntuneTest ($e2eLog -like '*Stub feature ran for Profile*' -and $e2eLog -notlike '*Feature failed*') 'Signed-in background worker streams feature logs to the UI'
        Assert-IntuneTest ($e2eItems.Count -eq 3 -and $e2eItems[2].Name -eq 'Profile-3' -and $e2eItems[0].SkipGraphConnect) 'Signed-in background worker delivers every result to the UI-thread output action'
        Assert-IntuneTest ($e2eState.Connected -and $e2eState.Account -eq 'e2e@contoso.test') 'Read scope is satisfied by the matching ReadWrite consent'
        $e2eItems.Clear()
        $global:IntuneMockState.BackgroundDone = $false
        $e2eWorker.FeaturePath = Join-Path $toolboxRoot 'Features\Get-IntuneDeviceLookup.ps1'
        $e2eWorker.Parameters = @{ DeviceName = 'e2e-pc' }
        $e2eWorker.Scopes = @('DeviceManagementManagedDevices.Read.All')
        Invoke-InBackground -Worker $e2eWorker -Buttons @($BtnDLLookup) -BusyLabel 'Testing...' -LogBox $TxtDeviceLookupLog `
            -LogScroll $DeviceLookupLogScroll -OnComplete { $global:IntuneMockState.BackgroundDone = $true }
        Wait-IntuneBackground { $global:IntuneMockState.BackgroundDone }
        Assert-IntuneTest ($e2eItems.Count -eq 1 -and $e2eItems[0].LookupStatus -eq 'Found' -and
            $e2eItems[0].SerialNumber -eq 'E2E-SERIAL' -and $e2eItems[0].Manufacturer -eq 'E2E Manufacturer' -and
            $e2eItems[0].Model -eq 'E2E Model' -and $e2eItems[0].OSBuild -eq '10.0.26100.1234' -and $e2eItems[0].EnrollmentProfile -eq 'E2E profile' -and
            $e2eItems[0].EnrolledDate -eq ([DateTimeOffset]::Parse('2026-03-04T11:00:00Z').ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz', [Globalization.CultureInfo]::InvariantCulture)) -and
            (Get-IntuneLogText $TxtDeviceLookupLog) -like '*Found 1 record*') 'Real device lookup feature and runner deliver properties and activity through background queues'
        $e2eItems.Clear()
        $global:IntuneMockState.BackgroundDone = $false
        $e2eWorker.FeaturePath = Join-Path $toolboxRoot 'Features\Search-IntuneAuditEvents.ps1'
        $e2eWorker.Parameters = @{ Target = 'E2E'; AsReport = $true }
        $e2eWorker.Scopes = @('DeviceManagementApps.Read.All')
        Invoke-InBackground -Worker $e2eWorker -Buttons @($BtnAuditSearch) -BusyLabel 'Testing...' -LogBox $TxtAuditLog `
            -LogScroll $AuditLogScroll -OnComplete { $global:IntuneMockState.BackgroundDone = $true }
        Wait-IntuneBackground { $global:IntuneMockState.BackgroundDone }
        Assert-IntuneTest ($global:IntuneMockState.BackgroundDone -and $e2eItems.Count -eq 1 -and
            $e2eItems[0].Completed -and $e2eItems[0].Rows.Count -eq 1 -and $e2eItems[0].PageCount -eq 2 -and
            $e2eItems[0].Rows[0].Id -eq 'e2e-audit' -and (Get-IntuneLogText $TxtAuditLog) -like '*Search complete: 1 matching*') 'Real audit feature runs through signed-in background runner, pages, logs, and complete-report queue'

        $launchFixture = Join-Path $e2eRoot 'Test-DeviceLookupLaunch.ps1'
        Set-Content -LiteralPath $launchFixture -Value @'
param([string]$ToolboxRoot)
$ErrorActionPreference = 'Stop'
Import-Module Microsoft.Graph.Authentication -Force
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
$test = @{ Stage = 0; Success = $false; Rows = -1; Log = ''; Status = ''; Details = ''; ExportEnabled = $false; Tick = 0 }
$timer = [System.Windows.Threading.DispatcherTimer]::new()
$timer.Interval = [timespan]::FromMilliseconds(200)
$timer.Add_Tick({
    $test.Tick++
    $window = @([Windows.PresentationSource]::CurrentSources | ForEach-Object { $_.RootVisual } |
        Where-Object { $_ -is [Windows.Window] -and $_.Title -eq 'Intune Toolbox' }) | Select-Object -First 1
    if (-not $window) { return }
    $button = $window.FindName('BtnDLLookup')
    if ($test.Stage -eq 0) {
        $test.Stage = 1
        $window.FindName('TxtDLName').Text = 'E2E-PC'
        $button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    } elseif ($test.Stage -eq 1 -and $button.Content -ne 'Looking up...') {
        $list = $window.FindName('ListDLDevices')
        $test.Success = $list.Items.Count -eq 1 -and $list.Items[0].LookupStatus -eq 'Found' -and
            $list.Items[0].OSBuild -eq '10.0.26100.1234' -and $window.FindName('BtnDLExport').IsEnabled
        $test.Stage = 2
        $window.FindName('TxtDLName').Text = 'FAIL-PC'
        $button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
    } elseif (($test.Stage -eq 2 -and $button.Content -ne 'Looking up...') -or $test.Tick -gt 75) {
        $list = $window.FindName('ListDLDevices')
        $test.Rows = $list.Items.Count
        if ($test.Rows -gt 0) { $test.Status = $list.Items[0].LookupStatus; $test.Details = $list.Items[0].Details }
        $test.ExportEnabled = $window.FindName('BtnDLExport').IsEnabled
        $log = $window.FindName('TxtDeviceLookupLog')
        $test.Log = [System.Windows.Documents.TextRange]::new($log.Document.ContentStart, $log.Document.ContentEnd).Text
        $timer.Stop()
        $window.Close()
    }
}.GetNewClosure())
$timer.Start()
& (Join-Path $ToolboxRoot 'Invoke-IntuneToolbox-GUI.ps1')
if (-not $test.Success -or $test.Rows -ne 1 -or $test.Status -ne 'Failed' -or
    $test.Details -notlike '*Synthetic 403*' -or -not $test.ExportEnabled -or
    $test.Log -notlike '*Found 1 record*' -or $test.Log -notlike '*Synthetic 403*' -or $test.Log -like '*No lookup results*') {
    throw "Separate-scope GUI lookup failed: success=$($test.Success); rows=$($test.Rows); status=$($test.Status); export=$($test.ExportEnabled); activity=$($test.Log)"
}
'@
        $hostExecutable = (Get-Process -Id $PID).Path
        $launchOutput = @(& $hostExecutable -NoProfile -STA -File $launchFixture -ToolboxRoot $toolboxRoot 2>&1)
        Assert-IntuneTest ($LASTEXITCODE -eq 0) "Separate-scope GUI launch publishes successful and failed lookups with activity: $($launchOutput -join ' ')"
    } finally {
        $env:PSModulePath = $savedModulePath
        Remove-Item -LiteralPath $e2eRoot -Recurse -Force -ErrorAction SilentlyContinue
    }

    $signInScopesAst = $guiAst.Find({
        param($node)
        $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$script:ToolboxGraphScopes'
    }, $true)
    $signInScopes = @([regex]::Matches($signInScopesAst.Right.Extent.Text, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value })
    $requestedScopes = @([regex]::Matches($guiAst.Extent.Text, "-Scopes @\(([^)]*)\)") | ForEach-Object {
        [regex]::Matches($_.Groups[1].Value, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }
    } | Sort-Object -Unique)
    $uncoveredScopes = @($requestedScopes | Where-Object {
        $_ -notin $signInScopes -and -not ($_ -like '*.Read.All' -and ($_ -replace '\.Read\.All$', '.ReadWrite.All') -in $signInScopes)
    })
    Assert-IntuneTest ($requestedScopes.Count -ge 5 -and $uncoveredScopes.Count -eq 0) 'Sign-in requests every Graph permission the toolbox uses'
    $script:GraphState.ExpectedTenant = $testTenant
    $state = $script:DuplicateState
    $largeUiRows = @(foreach ($number in 1..7000) {
        $pair = [int][math]::Ceiling($number / 2)
        foreach ($type in @('Hardware', 'Entra')) {
            [PSCustomObject]@{
                GroupId = "$type-$pair"; MatchType = $type
                Id = ('00000000-0000-0000-0001-{0:D12}' -f $number); DeviceName = "PC-$number"
                SerialNumber = "SERIAL-$pair"; UserPrincipalName = 'user@example.test'
                ProtectionReason = $(if ($number % 2) { '' } else { 'Suggested keeper' }); CanDelete = ($number % 2 -eq 1)
            }
        }
    })
    $largeUiReport = [PSCustomObject]@{ TenantId = $testTenant; Rows = $largeUiRows }
    $global:IntuneMockState.DuplicateReport = $largeUiReport
    [void]$scanFunction.Body.GetScriptBlock().InvokeWithContext($scanMocks, $null, @())
    Assert-IntuneTest ($state.Valid -and $ListDuplicateDevices.Items.Count -eq 14000 -and
        $state.UniqueDeviceCount -eq 7000 -and $state.GroupCount -eq 7000 -and
        [object]::ReferenceEquals($state.CountsFor, $largeUiReport) -and $ListDuplicateDevices.SelectedItems.Count -eq 0) 'Actual scan completion publishes 14000 rows with cached exact device/group counts and no selection'
    [void]$ListDuplicateDevices.SelectedItems.Add($largeUiRows[0])
    [void]$ListDuplicateDevices.SelectedItems.Add($largeUiRows[1])
    Assert-IntuneTest ($BtnDuplicateDelete.IsEnabled -and $TxtDuplicateCount.Text -like '*1 selected.*' -and
        [object]::ReferenceEquals($state.CountsFor, $largeUiReport)) 'Selecting two memberships counts one eligible device without replacing cached report counts'
    [void]$ListDuplicateDevices.Items.SortDescriptions.Add([ComponentModel.SortDescription]::new('DeviceName', [ComponentModel.ListSortDirection]::Descending))
    $TxtDuplicateFilter.Text = ' pc-7000 '
    Assert-IntuneTest ($ListDuplicateDevices.Items.Count -eq 2 -and $ListDuplicateDevices.SelectedItems.Count -eq 0 -and
        -not $BtnDuplicateDelete.IsEnabled -and $state.Report.Rows.Count -eq 14000 -and
        $ListDuplicateDevices.Items.SortDescriptions.Count -eq 1 -and -not $state.Refreshing) 'Large text filter clears selection, preserves sorting/full export data, and restores refresh state'
    $ComboDuplicateMatch.SelectedIndex = 2
    Assert-IntuneTest ($ListDuplicateDevices.Items.Count -eq 1 -and $ListDuplicateDevices.Items[0].MatchType -eq 'Entra' -and
        $TxtDuplicateCount.Text -like '7000 unique devices / 7000 groups / 14000 membership rows (1 visible)*') 'Large match-type filter uses full-report cached totals and exact visible membership count'
    $ListDuplicateDevices.Items.SortDescriptions.Clear()
    $ComboDuplicateMatch.SelectedIndex = 0
    $TxtDuplicateFilter.Text = ''
    $state.Report = [PSCustomObject]@{ TenantId = $testTenant; Rows = @($eligibleRow, $protectedRow) }
    Update-DuplicateDeviceFilter
    Assert-IntuneTest ($state.UniqueDeviceCount -eq 2 -and $state.GroupCount -eq 1 -and
        [object]::ReferenceEquals($state.CountsFor, $state.Report)) 'Replacing a report recomputes cached counts rather than keeping stale large-report totals'
    $state.Report = $largeUiReport
    Update-DuplicateDeviceFilter
    $script:GraphState.ExpectedTenant = '22222222-2222-2222-2222-222222222222'
    Update-DuplicateDeviceState
    Assert-IntuneTest (-not $state.Valid -and $null -eq $state.CountsFor -and $state.UniqueDeviceCount -eq 0 -and
        $ListDuplicateDevices.Items.Count -eq 0 -and -not $BtnDuplicateExport.IsEnabled -and -not $BtnDuplicateDelete.IsEnabled) 'Tenant invalidation clears large report, count cache, selection, and actionable buttons'
    $script:GraphState.ExpectedTenant = $testTenant

    if ($RunScaleBenchmark) {
        foreach ($count in @(1000, 7000, 14000)) {
            $state.Report = [PSCustomObject]@{
                TenantId = $testTenant
                Rows = @(foreach ($number in 1..$count) {
                    [PSCustomObject]@{ Id = "device-$number"; GroupId = "Hardware-$([math]::Ceiling($number / 2))"; MatchType = 'Hardware'; DeviceName = "PC-$number"; SerialNumber = "SERIAL-$number"; UserPrincipalName = ''; ProtectionReason = ''; CanDelete = ($number % 2 -eq 1) }
                })
            }
            $state.Valid = $true
            Update-DuplicateDeviceFilter
            foreach ($run in 1..3) {
                $timer = [Diagnostics.Stopwatch]::StartNew()
                Update-DuplicateDeviceFilter
                $populateSeconds = $timer.Elapsed.TotalSeconds
                $timer.Restart()
                $ListDuplicateDevices.SelectedIndex = 0
                $selectionSeconds = $timer.Elapsed.TotalSeconds
                $timer.Restart()
                $TxtDuplicateFilter.Text = "PC-$count"
                $filterSeconds = $timer.Elapsed.TotalSeconds
                Assert-IntuneTest ($ListDuplicateDevices.Items.Count -eq 1 -and $state.Report.Rows.Count -eq $count -and
                    $ListDuplicateDevices.SelectedItems.Count -eq 0) "WPF benchmark $count rows run $run preserves selection/filter behavior"
                Write-Host ("WPF BENCHMARK rows={0} run={1} populateSeconds={2:N3} selectSeconds={3:N3} filterSeconds={4:N3}" -f $count, $run, $populateSeconds, $selectionSeconds, $filterSeconds)
                $TxtDuplicateFilter.Text = ''
            }
        }
    }
    Clear-DuplicateReport 'Test complete'
    $script:GraphState.ExpectedTenant = ''
} finally { $ui.Window.Close() }

$originalGraphRequest = (Get-Command Invoke-MgGraphRequest -CommandType Function).ScriptBlock
$global:DeviceActionMock = @{ Requests = [System.Collections.Generic.List[object]]::new() }
function global:Invoke-MgGraphRequest {
    [CmdletBinding()]
    param($Method, $Uri, $Body, $ContentType, $Headers)
    $global:DeviceActionMock.Requests.Add([PSCustomObject]@{ Method = $Method; Uri = [string]$Uri; Body = $Body })
    if ($Method -eq 'POST') { return @{} }
    $decoded = [uri]::UnescapeDataString([string]$Uri)
    $device = { param($id, $name, $os) @{ id = $id; deviceName = $name; operatingSystem = $os; serialNumber = "SN-$name"; azureADDeviceId = "aad-$id" } }
    if ($decoded -match "serialNumber eq 'DUP'") { return @{ value = @((& $device 'id-1' 'A' 'Windows'), (& $device 'id-2' 'B' 'Windows')) } }
    if ($decoded -match "deviceName eq 'PC-001'") { return @{ value = @(& $device '11111111-1111-1111-1111-111111111111' 'PC-001' 'Windows') } }
    if ($decoded -match "azureADDeviceId eq 'aad-member'") { return @{ value = @(& $device '22222222-2222-2222-2222-222222222222' 'MEMBER' 'Windows') } }
    if ($decoded -match 'filter=') { return @{ value = @() } }
    if ($decoded -match 'transitiveMembers/microsoft.graph.device') { return @{ value = @(@{ id = 'obj-1'; deviceId = 'aad-member'; displayName = 'MEMBER' }) } }
    if ($decoded -match 'managedDevices/33333333-3333-3333-3333-333333333333') { return (& $device '33333333-3333-3333-3333-333333333333' 'MAC-1' 'macOS') }
    if ($decoded -match 'managedDevices/11111111-1111-1111-1111-111111111111') { return (& $device '11111111-1111-1111-1111-111111111111' 'PC-001' 'Windows') }
    return @{ value = @() }
}
try {
    $deviceActionPath = Join-Path $toolboxRoot 'Features\Invoke-IntuneDeviceAction.ps1'
    $resolved = @(& $deviceActionPath -Action Resolve -Identifier 'PC-001', 'pc-001', 'DUP', 'missing' -SkipGraphConnect)
    Assert-IntuneTest ($resolved.Count -eq 3) 'Device action resolve de-duplicates repeated identifiers'
    Assert-IntuneTest (($resolved | Where-Object Input -eq 'PC-001').MatchStatus -eq 'Found') 'Device action resolves a device name'
    Assert-IntuneTest (($resolved | Where-Object Input -eq 'DUP').MatchStatus -eq 'Ambiguous') 'Device action flags ambiguous matches as not actionable'
    Assert-IntuneTest (($resolved | Where-Object Input -eq 'missing').MatchStatus -eq 'NotFound') 'Device action reports unmatched identifiers'
    $guidResolved = @(& $deviceActionPath -Action Resolve -Identifier '22222222-2222-2222-2222-222222222222' -SkipGraphConnect)
    Assert-IntuneTest ($guidResolved.Count -eq 1 -and $guidResolved[0].MatchStatus -eq 'NotFound') 'Device action treats GUID input as an ID lookup rather than a name'
    $groupRows = @(& $deviceActionPath -Action Resolve -GroupId '44444444-4444-4444-4444-444444444444' -SkipGraphConnect)
    Assert-IntuneTest ($groupRows.Count -eq 1 -and $groupRows[0].MatchStatus -eq 'Found' -and $groupRows[0].DeviceName -eq 'MEMBER') 'Device action maps Entra group device members to managed devices'

    $global:DeviceActionMock.Requests.Clear()
    $targets = @([PSCustomObject]@{ Id = '11111111-1111-1111-1111-111111111111'; DeviceName = 'PC-001' },
        [PSCustomObject]@{ Id = '11111111-1111-1111-1111-111111111111'; DeviceName = 'PC-001' },
        [PSCustomObject]@{ Id = '33333333-3333-3333-3333-333333333333'; DeviceName = 'MAC-1' })
    $syncResults = @(& $deviceActionPath -Action Run -DeviceAction Sync -Device $targets -SkipGraphConnect -Confirm:$false)
    $posts = @($global:DeviceActionMock.Requests | Where-Object Method -eq 'POST')
    Assert-IntuneTest ($posts.Count -eq 2 -and $posts[0].Uri -like '*/syncDevice') 'Device action sync posts syncDevice once per unique device'
    Assert-IntuneTest (($syncResults | Where-Object Status -eq 'Skipped').Details -eq 'Duplicate selection.') 'Device action skips duplicate selections'
    $global:DeviceActionMock.Requests.Clear()
    $freshResults = @(& $deviceActionPath -Action Run -DeviceAction FreshStart -Device $targets[2] -SkipGraphConnect -Confirm:$false)
    Assert-IntuneTest ($freshResults[0].Status -eq 'Skipped' -and @($global:DeviceActionMock.Requests | Where-Object Method -eq 'POST').Count -eq 0) 'Device action Fresh Start never sends a request to non-Windows devices'
    $global:DeviceActionMock.Requests.Clear()
    & $deviceActionPath -Action Run -DeviceAction Restart -Device $targets[0] -SkipGraphConnect -WhatIf | Out-Null
    Assert-IntuneTest (@($global:DeviceActionMock.Requests | Where-Object Method -eq 'POST').Count -eq 0) 'Device action WhatIf sends no write requests'
} finally {
    Set-Item -Path Function:\global:Invoke-MgGraphRequest -Value $originalGraphRequest
    Remove-Variable DeviceActionMock -Scope Global
}

& {
    $feature = Join-Path $toolboxRoot 'Features\Invoke-AutopilotGroupTagOperation.ps1'
    $mock = @{ Calls = [System.Collections.Generic.List[object]]::new(); Logs = [System.Collections.Generic.List[string]]::new()
        Autopilot = @{}; Managed = @(); EmptyInventory = $false; FailInventory = $false }
    foreach ($number in 1..14) {
        if ($number -eq 5) { continue }
        $serial = "S$number"
        $id = if ($number -in @(1, 6, 7, 8, 9, 13)) { "m$number" } elseif ($number -eq 12) { 'stale-id' } else { '' }
        $mock.Autopilot[$serial] = @{ id = "ap-$serial"; serialNumber = $serial; managedDeviceId = $id
            groupTag = 'Pilot'; deploymentProfileAssignmentStatus = 'assignedInSync' }
    }
    $mock.Managed = @(
        @{ id = 'm1'; serialNumber = 'S1'; deviceName = 'PC-1' },
        @{ id = 'm1b'; serialNumber = 'S1'; deviceName = 'PC-1-duplicate' },
        @{ id = 'm2'; serialNumber = 'S2'; deviceName = 'PC-2' },
        @{ id = 'm4a'; serialNumber = 'S4'; deviceName = 'PC-4A' },
        @{ id = 'm4b'; serialNumber = 'S4'; deviceName = 'PC-4B' },
        @{ id = 'm5'; serialNumber = 'S5'; deviceName = 'PC-5' },
        @{ id = 'm6'; serialNumber = 'S6'; deviceName = 'PC-6' },
        @{ id = 'm7'; serialNumber = 'S7'; deviceName = 'PC-7' },
        @{ id = 'm8'; serialNumber = 'S8'; deviceName = 'PC-8' },
        @{ id = 'm9'; serialNumber = 'S9'; deviceName = 'PC-9' },
        @{ id = 'm12'; serialNumber = 'S12'; deviceName = 'PC-12' }
    )
    function Invoke-MgGraphRequest {
        [CmdletBinding()]
        param($Method, $Uri)
        $mock.Calls.Add([PSCustomObject]@{ Method = $Method; Uri = $Uri })
        $decoded = [uri]::UnescapeDataString([string]$Uri)
        if ($decoded -like '*skiptoken=failed-managed*') { throw '403 Forbidden on later managed-device page' }
        if ($decoded -match '/beta/deviceManagement/windowsAutopilotDeviceIdentities\?\$filter=contains\(serialNumber,''(.*)''\)') {
            $serial = $Matches[1]
            if ($serial -eq 'S14') {
                return @{ value = @($mock.Autopilot[$serial], @{ id = 'ap-S14-duplicate'; serialNumber = 'S14'; groupTag = 'Other' }) }
            }
            return @{ value = @($mock.Autopilot[$serial] | Where-Object { $_ }) }
        }
        if ($decoded -match '/beta/deviceManagement/windowsAutopilotDeviceIdentities/[^?]+\?\$expand=deploymentProfile') {
            return @{ deploymentProfile = @{ id = 'assigned-1'; displayName = 'Current assignment' } }
        }
        if ($decoded -match '/beta/deviceManagement/windowsAutopilotDeviceIdentities$') {
            return @{ value = @($mock.Autopilot.Values) }
        }
        if ($decoded -match '/beta/deviceManagement/windowsAutopilotDeploymentProfiles/assigned-1/assignedDevices') {
            return @{ value = @($mock.Autopilot.Values | ForEach-Object { @{ id = $_.id } }) }
        }
        if ($decoded -match '/beta/deviceManagement/windowsAutopilotDeploymentProfiles$') {
            return @{ value = @(@{ id = 'assigned-1'; displayName = 'Current assignment' }) }
        }
        if ($decoded -match '/beta/deviceManagement/managedDevices/([^?]+)\?') {
            $id = $Matches[1]
            switch ($id) {
                'm6' { throw '403 Forbidden reading enrollment profile' }
                'm7' { return @{ id = $id; enrollmentProfileName = '' } }
                'm8' { return @{ id = $id } }
                'm9' { return @{ id = 'wrong-id'; enrollmentProfileName = 'Wrong profile' } }
                default { return @{ id = $id; enrollmentProfileName = "Enrollment-$id" } }
            }
        }
        if ($decoded -match '/v1.0/deviceManagement/managedDevices/([^?]+)\?') {
            $id = $Matches[1]
            if ($id -eq 'm13') { return @{ id = 'unexpected-id'; serialNumber = 'S13' } }
            $device = @($mock.Managed | Where-Object { $_.id -eq $id })
            if (-not $device.Count) { throw '404 Not Found' }
            return $device[0]
        }
        if ($decoded -match '/v1.0/deviceManagement/managedDevices\?\$filter=serialNumber eq ''(.*)''&') {
            $serial = $Matches[1]
            if ($serial -eq 'S10') { return @{} }
            if ($serial -eq 'S11') { return @{ value = @(); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?$skiptoken=failed-managed' } }
            return @{ value = @($mock.Managed | Where-Object { $_.serialNumber -eq $serial }) }
        }
        if ($decoded -match '/v1.0/deviceManagement/managedDevices\?\$select=') {
            if ($mock.EmptyInventory) { return @{ value = @() } }
            if ($mock.FailInventory) { return @{ value = @(); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?$skiptoken=failed-managed' } }
            return @{ value = @($mock.Managed) }
        }
        throw "Unexpected Graph request: $Method $decoded"
    }
    $log = { param($Message, $Level) $mock.Logs.Add("$Level $Message") }
    $serials = @('S1','S2','S3','S4','S5','S6','S7','S8','S9','S10','S11','S12','S13','S14')
    $rows = @(& $feature -Action Lookup -SerialNumber $serials -BulkLookupThreshold 50 -SkipGraphConnect -PassThru -LogAction $log)
    $bySerial = @{}
    foreach ($row in $rows) { $bySerial[$row.RequestedSerial] = $row }
    Assert-IntuneTest ($bySerial.S1.EnrollmentProfile -eq 'Enrollment-m1' -and $bySerial.S1.ProfileName -eq 'Current assignment' -and
        $bySerial.S1.ManagedDeviceId -eq 'm1' -and $bySerial.S2.EnrollmentProfile -eq 'Enrollment-m2' -and
        $bySerial.S5.LookupStatus -eq 'Intune only' -and $bySerial.S5.EnrollmentProfile -eq 'Enrollment-m5') 'Group Tags resolves enrollment profiles from linked, serial-matched and Intune-only devices independently of assigned profile'
    Assert-IntuneTest ($bySerial.S3.EnrollmentProfile -eq 'Not enrolled' -and
        $bySerial.S4.EnrollmentProfile -eq 'Unknown' -and $bySerial.S4.Details -like '*multiple Intune devices*') 'Group Tags distinguishes Autopilot-only devices from ambiguous Intune matches'
    Assert-IntuneTest ($bySerial.S6.EnrollmentProfile -eq 'Unknown' -and $bySerial.S6.LookupStatus -eq 'Found' -and $bySerial.S6.Details -like '*403*' -and
        $bySerial.S7.EnrollmentProfile -eq 'Not assigned' -and $bySerial.S8.EnrollmentProfile -eq 'Unknown' -and
        $bySerial.S8.Details -like '*not returned*' -and $bySerial.S9.EnrollmentProfile -eq 'Unknown' -and
        $bySerial.S9.Details -like '*did not identify*' -and @($mock.Logs | Where-Object { $_ -like 'WARN*enrollment profile*' }).Count -ge 4) 'Group Tags reports profile read errors, missing values and mismatched IDs without losing device rows'
    Assert-IntuneTest ($bySerial.S10.EnrollmentProfile -eq 'Unknown' -and $bySerial.S10.Details -like '*incomplete*' -and
        $bySerial.S11.EnrollmentProfile -eq 'Unknown' -and $bySerial.S11.Details -like '*403*' -and
        $bySerial.S13.EnrollmentProfile -eq 'Unknown' -and $bySerial.S13.Details -like '*did not identify*') 'Incomplete, failed and mismatched managed-device searches never imply not enrolled'
    Assert-IntuneTest ($bySerial.S12.EnrollmentProfile -eq 'Enrollment-m12' -and $bySerial.S12.ManagedDeviceId -eq 'm12' -and
        $bySerial.S14.LookupStatus -eq 'Ambiguous' -and $bySerial.S14.EnrollmentProfile -eq 'Unknown' -and
        $bySerial.S14.Details -like '*multiple Autopilot records*' -and
        @($mock.Logs | Where-Object { $_ -like 'WARN*multiple Autopilot records*' }).Count -eq 1) 'Stale linked IDs fall back to serial matching, while duplicate Autopilot records remain ambiguous'
    Assert-IntuneTest (@($mock.Calls | Where-Object Method -ne 'GET').Count -eq 0) 'Group Tags enrollment profile lookup makes only read requests'
    $mock.Calls.Clear()
    $bulk = @(& $feature -Action Lookup -SerialNumber @('S1','S2','S3','S4','S5','S6','S7','S8','S9') -BulkLookupThreshold 0 -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($bulk.Count -eq 9 -and @($bulk | Where-Object { $_.EnrollmentProfile -ne $bySerial[$_.RequestedSerial].EnrollmentProfile }).Count -eq 0 -and
        @($mock.Calls | Where-Object { $_.Uri -like '*/v1.0/deviceManagement/managedDevices?*filter*' }).Count -eq 0) 'Bulk Group Tags lookup uses the inventory and returns the same enrollment profile outcomes'
    $mock.FailInventory = $true
    $fallbackBulk = @(& $feature -Action Lookup -SerialNumber S2 -BulkLookupThreshold 0 -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($fallbackBulk[0].EnrollmentProfile -eq 'Enrollment-m2' -and
        @($mock.Logs | Where-Object { $_ -like 'WARN*inventory failed*Falling back*' }).Count -gt 0) 'A failed managed-device inventory falls back to complete per-device searches'
    $mock.FailInventory = $false
    $mock.EmptyInventory = $true
    $mock.Calls.Clear()
    $emptyBulk = @(& $feature -Action Lookup -SerialNumber S3 -BulkLookupThreshold 0 -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($emptyBulk[0].EnrollmentProfile -eq 'Not enrolled' -and
        @($mock.Calls | Where-Object { $_.Uri -like '*/v1.0/deviceManagement/managedDevices?*filter*' }).Count -eq 0) 'An empty successful bulk inventory remains a valid complete search'
    $tagResult = @(& $feature -Action ApplyTag -Device $bySerial.S6 -NewTag 'Updated' -WhatIf -SkipGraphConnect -PassThru -LogAction $log)
    $freshResult = @(& $feature -Action FreshStart -Device $bySerial.S6 -WhatIf -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($tagResult[0].EnrollmentProfile -eq 'Unknown' -and $tagResult[0].Details -like '*403*' -and
        $freshResult[0].EnrollmentProfile -eq 'Unknown' -and $freshResult[0].Details -like '*403*') 'Group Tags and Fresh Start result rows preserve the profile and its diagnostic'
}

& {
    $lookupPath = Join-Path $toolboxRoot 'Features\Get-IntuneDeviceLookup.ps1'
    $lookupMock = @{ Scopes = @('DeviceManagementManagedDevices.ReadWrite.All'); Tenant = 'lookup-tenant'
        Requests = [System.Collections.Generic.List[object]]::new(); Logs = [System.Collections.Generic.List[string]]::new() }
    function Get-MgContext { [PSCustomObject]@{ TenantId = $lookupMock.Tenant; Scopes = $lookupMock.Scopes } }
    function Invoke-MgGraphRequest {
        [CmdletBinding()]
        param($Method, $Uri)
        $lookupMock.Requests.Add([PSCustomObject]@{ Method = $Method; Uri = $Uri })
        $decoded = [uri]::UnescapeDataString($Uri)
        if ($decoded -match '/managedDevices/([^?]+)\?') {
            switch ($Matches[1]) {
                'lookup-2' { return @{ id = 'lookup-2'; enrollmentProfileName = 'Detail profile' } }
                'empty-profile' { return @{ id = 'empty-profile'; enrollmentProfileName = '' } }
                'failed-profile' { throw '403 Forbidden reading device detail' }
                'wrong-id' { return @{ id = 'another-device'; enrollmentProfileName = 'Wrong profile' } }
                'literal' { return @{ id = 'literal' } }
                default { throw "Unexpected detail request: $decoded" }
            }
        }
        if ($decoded -like '*skiptoken=failed*') { throw '403 Forbidden reading second page' }
        if ($decoded -like '*skiptoken=duplicate*') {
            return @{ value = @(@{ id = 'lookup-2'; deviceName = 'pc-001'; serialNumber = 'SERIAL-2'
                manufacturer = 'Fabrikam'; model = 'Model B'; operatingSystem = 'Windows'
                osVersion = '10.0.26100.2000'; isEncrypted = $false; complianceState = 'noncompliant'; enrollmentProfileName = ''
                enrolledDateTime = [DateTimeOffset]::Parse('2026-03-04T11:00:00Z') }) }
        }
        if ($decoded -notmatch "filter=deviceName eq '(.*)'&\`$select=") { throw "Unexpected lookup request: $decoded" }
        $name = $Matches[1].Replace("''", "'")
        if ($name -eq 'missing') { return @{ value = @() } }
        if ($name -eq 'malformed') { return @{} }
        if ($name -eq 'failed') {
            return @{ value = @(@{ id = 'partial'; deviceName = $name }); '@odata.nextLink' = 'https://graph.microsoft.com/beta/deviceManagement/managedDevices?$skiptoken=failed' }
        }
        if ($name -eq 'PC-001') {
            return @{ value = @(@{ id = 'lookup-1'; deviceName = 'PC-001'; serialNumber = 'SERIAL-1'
                manufacturer = 'Contoso'; model = 'Model A'; operatingSystem = 'Windows'
                osVersion = '10.0.26100.1234'; isEncrypted = $true; complianceState = 'compliant'; enrollmentProfileName = 'Pilot'
                enrolledDateTime = '2026-03-04T11:00:00Z' },
                @{ id = 'unrelated'; deviceName = 'PC-001-extra' })
                '@odata.nextLink' = 'https://graph.microsoft.com/beta/deviceManagement/managedDevices?$skiptoken=duplicate' }
        }
        if ($name -in @('empty-profile', 'failed-profile', 'wrong-id')) {
            $serial = switch ($name) { 'empty-profile' { '' } 'failed-profile' { '   ' } 'wrong-id' { $null } }
            return @{ value = @(@{ id = $name; deviceName = $name; serialNumber = $serial; manufacturer = $serial; model = $serial
                operatingSystem = 'Windows'; enrolledDateTime = 'invalid date' }) }
        }
        return @{ value = @(@{ id = 'literal'; deviceName = $name; isEncrypted = 'false'; enrollmentProfileName = $null }) }
    }
    $log = { param($Message, $Level) $lookupMock.Logs.Add("$Level $Message") }
    $rows = @(& $lookupPath -DeviceName ' pc-001 ' -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($rows.Count -eq 2 -and ($rows.Id -join ',') -eq 'lookup-1,lookup-2' -and
        @($rows | Where-Object LookupStatus -ne 'Found').Count -eq 0 -and $rows[0].Details -like '*2 records*') 'Device lookup preserves duplicate-name records across pages and excludes partial matches'
    Assert-IntuneTest ($rows[0].SerialNumber -eq 'SERIAL-1' -and $rows[1].SerialNumber -eq 'SERIAL-2' -and
        (@($rows[0].PSObject.Properties.Name)[1..5] -join ',') -eq 'DeviceName,SerialNumber,Manufacturer,Model,OperatingSystem' -and
        $lookupMock.Requests[0].Uri -match '\$select=[^&]*\bserialNumber\b') 'Device lookup requests and maps each managed device serial immediately after the device name'
    Assert-IntuneTest ($rows[0].Manufacturer -eq 'Contoso' -and $rows[0].Model -eq 'Model A' -and
        $rows[1].Manufacturer -eq 'Fabrikam' -and $rows[1].Model -eq 'Model B' -and
        $lookupMock.Requests[0].Uri -match '\$select=[^&]*\bmanufacturer\b' -and
        $lookupMock.Requests[0].Uri -match '\$select=[^&]*\bmodel\b') 'Device lookup requests manufacturer and model for each matching device'
    Assert-IntuneTest ($rows[0].OSBuild -eq '10.0.26100.1234' -and $rows[0].EncryptionState -eq 'Encrypted' -and
        $rows[1].EncryptionState -eq 'Not encrypted' -and $rows[1].EnrollmentProfile -eq 'Detail profile' -and
        $rows[0].Compliance -eq 'compliant' -and $rows[0].EnrollmentProfile -eq 'Pilot') 'Device lookup maps OS version, encryption Boolean, compliance and enrollment profile'
    $expectedDate = [DateTimeOffset]::Parse('2026-03-04T11:00:00Z').ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz', [Globalization.CultureInfo]::InvariantCulture)
    Assert-IntuneTest ($rows[0].EnrolledDate -eq $expectedDate -and $rows[1].EnrolledDate -eq $expectedDate -and
        @($lookupMock.Requests | Where-Object { $_.Uri -like '*/managedDevices/lookup-1?*' }).Count -eq 0 -and
        @($lookupMock.Requests | Where-Object { $_.Uri -like '*/managedDevices/lookup-2?*' }).Count -eq 1 -and
        $lookupMock.Requests[0].Uri -like '*enrolledDateTime*') 'Enrollment date is local with offset and missing profile is read per matching device'
    $emptyProfile = @(& $lookupPath -DeviceName empty-profile -SkipGraphConnect -PassThru -LogAction $log)
    $failedProfile = @(& $lookupPath -DeviceName failed-profile -SkipGraphConnect -PassThru -LogAction $log)
    $wrongId = @(& $lookupPath -DeviceName wrong-id -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($emptyProfile[0].SerialNumber -eq 'Unknown' -and $failedProfile[0].SerialNumber -eq 'Unknown' -and
        $wrongId[0].SerialNumber -eq 'Unknown') 'Empty, whitespace and null device serial numbers are Unknown'
    Assert-IntuneTest (@($emptyProfile[0], $failedProfile[0], $wrongId[0] | Where-Object {
        $_.Manufacturer -ne 'Unknown' -or $_.Model -ne 'Unknown'
    }).Count -eq 0) 'Empty, whitespace and null manufacturer and model values are Unknown'
    Assert-IntuneTest ($emptyProfile[0].EnrollmentProfile -eq 'Not assigned' -and $emptyProfile[0].EnrolledDate -eq 'Unknown' -and
        $emptyProfile[0].Details -like '*invalid enrollment date*') 'Explicit empty detail profile and invalid enrollment date remain distinct'
    Assert-IntuneTest ($failedProfile[0].LookupStatus -eq 'Found' -and $failedProfile[0].OperatingSystem -eq 'Windows' -and
        $failedProfile[0].EnrollmentProfile -eq 'Unknown' -and $failedProfile[0].Details -like '*403*' -and
        $wrongId[0].EnrollmentProfile -eq 'Unknown' -and $wrongId[0].Details -like '*did not identify*' -and
        @($lookupMock.Logs | Where-Object { $_ -like 'WARN*Enrollment profile lookup failed*' }).Count -eq 2) 'Failed or mismatched detail reads retain device rows and report unknown profiles'
    foreach ($name in @("O'Brien & PC+%#?", 'PC-*', '22222222-2222-2222-2222-222222222222')) {
        $literal = @(& $lookupPath -DeviceName $name -SkipGraphConnect -PassThru -LogAction $log)
        Assert-IntuneTest ($literal.Count -eq 1 -and $literal[0].DeviceName -ceq $name -and $literal[0].LookupStatus -eq 'Found') 'Device lookup treats punctuation, wildcards and GUID-shaped names as literal names'
    }
    Assert-IntuneTest ($literal[0].EncryptionState -eq 'Unknown' -and $literal[0].EnrollmentProfile -eq 'Unknown' -and
        $literal[0].OSBuild -eq 'Unknown' -and $literal[0].OperatingSystem -eq 'Unknown' -and $literal[0].Compliance -eq 'Unknown' -and
        $literal[0].SerialNumber -eq 'Unknown' -and $literal[0].Manufacturer -eq 'Unknown' -and $literal[0].Model -eq 'Unknown' -and
        $literal[0].EnrolledDate -eq 'Unknown' -and
        $literal[0].Details -like '*not returned*') 'Missing or non-Boolean properties do not imply encryption, assignment or compliance'
    $missing = @(& $lookupPath -DeviceName missing -SkipGraphConnect -PassThru -LogAction $log)
    $failed = @(& $lookupPath -DeviceName failed -SkipGraphConnect -PassThru -LogAction $log)
    $malformed = @(& $lookupPath -DeviceName malformed -SkipGraphConnect -PassThru -LogAction $log)
    Assert-IntuneTest ($missing.Count -eq 1 -and $missing[0].LookupStatus -eq 'NotFound' -and $missing[0].InputName -eq 'missing' -and
        $missing[0].SerialNumber -eq 'Unknown' -and $failed[0].SerialNumber -eq 'Unknown' -and
        $missing[0].Manufacturer -eq 'Unknown' -and $missing[0].Model -eq 'Unknown' -and
        $failed[0].Manufacturer -eq 'Unknown' -and $failed[0].Model -eq 'Unknown') 'Not-found and failed lookups have unknown hardware details'
    Assert-IntuneTest ($failed.Count -eq 1 -and $failed[0].LookupStatus -eq 'Failed' -and -not $failed[0].Id -and
        $failed[0].Details -like '*403*' -and $malformed[0].LookupStatus -eq 'Failed' -and
        @($lookupMock.Logs | Where-Object { $_ -like 'ERR*' }).Count -eq 2) 'Late-page and malformed responses produce logged Failed rows without partial successes'
    Assert-IntuneTest (@($lookupMock.Requests | Where-Object { $_.Method -ne 'GET' -or $_.Uri -notlike 'https://graph.microsoft.com/beta/deviceManagement/managedDevices*' }).Count -eq 0) 'Device lookup uses only read-only managed-device requests'
    $formatted = (& $lookupPath -DeviceName PC-001 -SkipGraphConnect -LogAction $log | Out-String -Width 400)
    Assert-IntuneTest ($formatted -match '(?s)DeviceName\s+SerialNumber\s+Manufacturer\s+Model\s+OperatingSystem' -and
        $formatted -like '*SERIAL-1*' -and $formatted -like '*SERIAL-2*' -and
        $formatted -like '*Contoso*' -and $formatted -like '*Model B*') 'Standalone formatted lookup displays hardware details after device names'
    $fixtureRoot = Join-Path ([IO.Path]::GetTempPath()) ('IntuneLookupTests-' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $fixtureRoot)
    try {
        foreach ($delimiter in @(',', ';')) {
            $csvPath = Join-Path $fixtureRoot 'devices.csv'
            Set-Content -LiteralPath $csvPath -Encoding UTF8 -Value @(
                "DeviceName${delimiter}Note", "`" PC-001 `"${delimiter}one", "pc-001${delimiter}duplicate",
                "${delimiter}blank", "missing${delimiter}none", "failed${delimiter}error", "literal${delimiter}ok")
            $lookupMock.Requests.Clear()
            $csvRows = @(& $lookupPath -CsvPath $csvPath -SkipGraphConnect -PassThru -LogAction $log)
            Assert-IntuneTest ($csvRows.Count -eq 5 -and ($csvRows.LookupStatus -join ',') -eq 'Found,Found,NotFound,Failed,Found' -and
                $lookupMock.Requests.Count -eq 8) "DeviceName CSV $delimiter preserves input order, skips blanks/duplicates and continues after failure"
        }
        foreach ($contents in @('WrongHeader', 'DeviceName', "DeviceName`n`" `"", '')) {
            Set-Content -LiteralPath $csvPath -Encoding UTF8 -Value $contents
            $lookupMock.Requests.Clear()
            $errorText = ''
            try { & $lookupPath -CsvPath $csvPath -SkipGraphConnect -PassThru -LogAction $log | Out-Null }
            catch { $errorText = $_.Exception.Message }
            Assert-IntuneTest ($errorText -and $lookupMock.Requests.Count -eq 0) 'Invalid or empty DeviceName CSV is rejected before Graph requests'
        }
        $errorText = ''
        try { & $lookupPath -DeviceName ' ' -SkipGraphConnect -PassThru | Out-Null } catch { $errorText = $_.Exception.Message }
        Assert-IntuneTest ($errorText -like '*device name*') 'Blank single device name is rejected explicitly'
        $lookupMock.Scopes = @()
        $errorText = ''
        try { & $lookupPath -DeviceName PC-001 -SkipGraphConnect -PassThru | Out-Null } catch { $errorText = $_.Exception.Message }
        Assert-IntuneTest ($errorText -like '*permission*') 'Device lookup requires read consent in an existing session'
        $lookupMock.Scopes = @('DeviceManagementManagedDevices.Read.All')
        $errorText = ''
        try { & $lookupPath -DeviceName PC-001 -TenantId another-tenant -SkipGraphConnect -PassThru | Out-Null } catch { $errorText = $_.Exception.Message }
        Assert-IntuneTest ($errorText -like '*different tenant*') 'Standalone device lookup rejects tenant mismatch'
    } finally { Remove-Item -LiteralPath $fixtureRoot -Recurse -Force }
}

$temporaryRoot = Join-Path ([IO.Path]::GetTempPath()) ('Intune Toolbox Tests ' + [guid]::NewGuid().ToString('N'))
$portableRoot = Join-Path $temporaryRoot 'Copied Toolbox'
$portableUi = $null
try {
    Copy-Item -LiteralPath $toolboxRoot -Destination $portableRoot -Recurse
    Push-Location $temporaryRoot
    try {
        $portableUi = & (Join-Path $portableRoot 'Invoke-IntuneToolbox-GUI.ps1') -ValidateOnly
        Assert-IntuneTest ($portableUi.MissingFeatures.Count -eq 0) 'Copied toolbox resolves features from another working directory and a path with spaces'
        $portableHandle = [Windows.Interop.WindowInteropHelper]::new($portableUi.Window).Handle
        Assert-IntuneTest ($portableUi.Window.Icon -and [ToolboxTaskbar.WindowProperties]::Read($portableHandle, 2).Contains('"' + (Join-Path $portableRoot 'Invoke-IntuneToolbox-GUI.ps1') + '"') -and [ToolboxTaskbar.WindowProperties]::Read($portableHandle, 3) -eq ((Join-Path $portableRoot 'IntuneToolbox.ico') + ',0')) 'Copied toolbox loads its icon and taskbar relaunch properties from its own path'
    } finally { Pop-Location }
} finally {
    if ($portableUi) { $portableUi.Window.Close() }
    if (Test-Path -LiteralPath $temporaryRoot) { Remove-Item -LiteralPath $temporaryRoot -Recurse -Force }
}

& (Join-Path $PSScriptRoot 'Test-IntuneApps.ps1')
Write-Host "Completed $script:CheckCount Intune Toolbox checks."
