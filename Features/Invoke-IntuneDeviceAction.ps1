<#
.SYNOPSIS
    Resolves Intune managed devices from identifiers or an Entra group and runs bulk remote actions on them.

.DESCRIPTION
    Actions:
      Resolve - Looks up managed devices. Identifiers can be device name, serial number, Intune device ID
                or Entra device ID (auto-detected). -GroupId resolves transitive device members of an Entra
                group and, with -IncludeUserDevices, the managed devices of its user members.
                Emits one RecordType 'Device' row per match/non-match with MatchStatus Found, NotFound or Ambiguous.
      Run     - Runs -DeviceAction (Sync, Restart, FreshStart) on the supplied Found rows (-Device).
                Emits one RecordType 'Result' row per device with Status Requested, Skipped or Failed.
                FreshStart is Windows only and removes apps (user data is removed unless -KeepUserData).

    Requests are queued by Intune and run when the device checks in; 'Requested' does not mean completed.

.EXAMPLE
    $rows = & .\Features\Invoke-IntuneDeviceAction.ps1 -Action Resolve -Identifier 'PC-001','PF12345'
    & .\Features\Invoke-IntuneDeviceAction.ps1 -Action Run -DeviceAction Sync -Device ($rows | ? MatchStatus -eq Found) -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory)][ValidateSet('Resolve', 'Run')][string]$Action,
    [string[]]$Identifier = @(),
    [string]$GroupId,
    [switch]$IncludeUserDevices,
    [ValidateSet('Sync', 'Restart', 'FreshStart')][string]$DeviceAction,
    [object[]]$Device = @(),
    [switch]$KeepUserData,
    [string]$TenantId,
    [switch]$SkipGraphConnect,
    # Accepted for the GUI worker, which always passes it; output is always returned.
    [switch]$PassThru,
    [scriptblock]$LogAction
)

$ErrorActionPreference = 'Stop'
$script:GraphV1 = 'https://graph.microsoft.com/v1.0'
$script:DeviceSelect = 'id,deviceName,serialNumber,azureADDeviceId,operatingSystem,userPrincipalName,lastSyncDateTime,complianceState'

if ($Action -eq 'Run' -and -not $DeviceAction) { throw '-DeviceAction is required when -Action is Run.' }
if ($Action -eq 'Resolve' -and -not $GroupId -and $Identifier.Count -eq 0) { throw 'Supply -Identifier and/or -GroupId.' }

$requiredScopes = if ($Action -eq 'Run') {
    @('DeviceManagementManagedDevices.PrivilegedOperations.All', 'DeviceManagementManagedDevices.Read.All')
} else {
    @('DeviceManagementManagedDevices.Read.All') + $(if ($GroupId) { 'Group.Read.All' })
}
if (-not $SkipGraphConnect -and -not ($WhatIfPreference -and $Action -eq 'Run')) {
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $context = Get-MgContext
    $missingScopes = @($requiredScopes | Where-Object { -not $context -or $_ -notin $context.Scopes })
    if (-not $context -or $missingScopes.Count) {
        $connectParameters = @{ Scopes = $requiredScopes; NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop' }
        if ($TenantId) { $connectParameters.TenantId = $TenantId }
        Connect-MgGraph @connectParameters | Out-Null
    }
}
. (Join-Path $PSScriptRoot '..\Shared\Invoke-IntuneGraphWithRetry.ps1')

#region Helpers
function Write-FeatureLog {
    param([string]$Message, [string]$Level = 'INFO')
    if ($LogAction) { & $LogAction $Message $Level }
    else { Write-Information "[$Level] $Message" -InformationAction Continue }
}

function Get-GraphErrorMessage {
    param($ErrorRecord)
    $message = $ErrorRecord.Exception.Message
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        try { $message = ($ErrorRecord.ErrorDetails.Message | ConvertFrom-Json).error.message }
        catch { $message = $ErrorRecord.ErrorDetails.Message }
    }
    $text = (($message -replace '\s+', ' ').Trim())
    if ("$($ErrorRecord.Exception.Message) $text" -match '\b403\b|Forbidden') { return "Permission denied: $text" }
    return $text
}

function Test-GraphNotFound {
    param($ErrorRecord)
    return ("$($ErrorRecord.Exception.Message) $($ErrorRecord.ErrorDetails.Message)" -match '\b404\b|NotFound|ResourceNotFound')
}

function Invoke-GraphCall {
    param([Parameter(Mandatory)][string]$Uri, [string]$Method = 'GET', [string]$Body, [hashtable]$Headers = @{})
    $call = @{ Method = $Method; Uri = $Uri; ErrorAction = 'Stop' }
    if ($Headers.Count) { $call.Headers = $Headers }
    if ($Body) { $call.Body = $Body; $call.ContentType = 'application/json' }
    Invoke-IntuneGraphWithRetry -ScriptBlock { Invoke-MgGraphRequest @call } -OnRetry {
        param($attempt, $delaySeconds, $retryMessage)
        Write-FeatureLog "Graph request throttled or unavailable; retry $attempt after ${delaySeconds}s." 'WARN'
    }
}

function Get-GraphPages {
    param([Parameter(Mandatory)][string]$Uri, [hashtable]$Headers = @{})
    $items = [System.Collections.Generic.List[object]]::new()
    $nextUri = $Uri
    while ($nextUri) {
        $response = Invoke-GraphCall -Uri $nextUri -Headers $Headers
        foreach ($item in @($response.value)) { if ($null -ne $item) { $items.Add($item) } }
        $nextUri = [string]$response.'@odata.nextLink'
    }
    return $items.ToArray()
}

function ConvertTo-ODataString {
    param([string]$Value)
    [uri]::EscapeDataString($Value.Replace("'", "''"))
}

function Test-IsGuid {
    param([string]$Value)
    $parsed = [guid]::Empty
    [guid]::TryParse($Value, [ref]$parsed)
}

function New-DeviceRow {
    param([string]$Input_, [string]$Source, [object]$Managed, [string]$MatchStatus, [string]$Details = '')
    $lastSync = ''
    if ($Managed -and $Managed.lastSyncDateTime) {
        try { $lastSync = ([datetime]$Managed.lastSyncDateTime).ToLocalTime().ToString('yyyy-MM-dd HH:mm') } catch { $lastSync = [string]$Managed.lastSyncDateTime }
    }
    [PSCustomObject]@{
        RecordType       = 'Device'
        Input            = $Input_
        Source           = $Source
        Id               = if ($Managed) { [string]$Managed.id } else { '' }
        DeviceName       = if ($Managed) { [string]$Managed.deviceName } else { '' }
        SerialNumber     = if ($Managed) { [string]$Managed.serialNumber } else { '' }
        AzureAdDeviceId  = if ($Managed) { [string]$Managed.azureADDeviceId } else { '' }
        OperatingSystem  = if ($Managed) { [string]$Managed.operatingSystem } else { '' }
        UserPrincipalName = if ($Managed) { [string]$Managed.userPrincipalName } else { '' }
        LastSync         = $lastSync
        Compliance       = if ($Managed) { [string]$Managed.complianceState } else { '' }
        MatchStatus      = $MatchStatus
        Details          = $Details
    }
}

function Find-ManagedDevices {
    param([string]$Value)
    $select = "`$select=$script:DeviceSelect"
    $filters = if (Test-IsGuid $Value) { @("id eq '$Value'", "azureADDeviceId eq '$Value'") }
               else { @("serialNumber eq '$(ConvertTo-ODataString $Value)'", "deviceName eq '$(ConvertTo-ODataString $Value)'") }
    foreach ($filter in $filters) {
        $uri = "$script:GraphV1/deviceManagement/managedDevices?`$filter=$($filter -replace ' ', '%20')&$select"
        $found = @(Get-GraphPages -Uri $uri)
        if ($found.Count) { return $found }
    }
    return @()
}
#endregion Helpers

function Invoke-Resolve {
    $seen = @{}
    foreach ($value in @($Identifier | ForEach-Object { ([string]$_).Trim().Trim('"').Trim() } | Where-Object { $_ })) {
        if ($seen.ContainsKey($value.ToUpperInvariant())) { continue }
        $seen[$value.ToUpperInvariant()] = $true
        try {
            $found = @(Find-ManagedDevices -Value $value)
            if ($found.Count -eq 0) { New-DeviceRow $value 'List' $null 'NotFound' 'No managed device matches this name, serial number or ID.' }
            elseif ($found.Count -gt 1) { New-DeviceRow $value 'List' $null 'Ambiguous' "$($found.Count) managed devices match; use the Intune device ID." }
            else { New-DeviceRow $value 'List' $found[0] 'Found' }
        } catch {
            New-DeviceRow $value 'List' $null 'NotFound' "Lookup failed: $(Get-GraphErrorMessage $_)"
        }
    }

    if ($GroupId) {
        if (-not (Test-IsGuid $GroupId)) { throw "Invalid group ID: '$GroupId'." }
        $label = "Group $GroupId"
        Write-FeatureLog "Reading members of group $GroupId..." 'INFO'
        $deviceMembers = @(Get-GraphPages -Uri "$script:GraphV1/groups/$GroupId/transitiveMembers/microsoft.graph.device?`$select=id,deviceId,displayName&`$top=999" -Headers @{ ConsistencyLevel = 'eventual' })
        Write-FeatureLog "Group has $($deviceMembers.Count) device member(s)." 'INFO'
        foreach ($member in $deviceMembers) {
            $name = [string]$member.displayName
            try {
                $found = @(Get-GraphPages -Uri "$script:GraphV1/deviceManagement/managedDevices?`$filter=azureADDeviceId%20eq%20'$($member.deviceId)'&`$select=$script:DeviceSelect")
                if ($found.Count -eq 0) { New-DeviceRow $name $label $null 'NotFound' 'Entra device has no Intune managed device record.' }
                else { foreach ($managed in $found) { New-DeviceRow $name $label $managed 'Found' } }
            } catch {
                New-DeviceRow $name $label $null 'NotFound' "Lookup failed: $(Get-GraphErrorMessage $_)"
            }
        }
        if ($IncludeUserDevices) {
            $users = @(Get-GraphPages -Uri "$script:GraphV1/groups/$GroupId/transitiveMembers/microsoft.graph.user?`$select=id,userPrincipalName&`$top=999" -Headers @{ ConsistencyLevel = 'eventual' })
            Write-FeatureLog "Group has $($users.Count) user member(s); reading their managed devices." 'INFO'
            foreach ($user in $users) {
                try {
                    $found = @(Get-GraphPages -Uri "$script:GraphV1/users/$($user.id)/managedDevices?`$select=$script:DeviceSelect")
                    if ($found.Count -eq 0) { New-DeviceRow ([string]$user.userPrincipalName) $label $null 'NotFound' 'User has no managed devices.' }
                    else { foreach ($managed in $found) { New-DeviceRow ([string]$user.userPrincipalName) $label $managed 'Found' } }
                } catch {
                    New-DeviceRow ([string]$user.userPrincipalName) $label $null 'NotFound' "Lookup failed: $(Get-GraphErrorMessage $_)"
                }
            }
        }
    }
}

function Invoke-Run {
    $verb = @{ Sync = 'syncDevice'; Restart = 'rebootNow'; FreshStart = 'cleanWindowsDevice' }[$DeviceAction]
    $seenIds = @{}
    foreach ($row in $Device) {
        $id = [string]$row.Id
        $status = 'Requested'; $details = ''
        try {
            if (-not (Test-IsGuid $id)) { $status = 'Skipped'; $details = 'No valid Intune device ID.' }
            elseif ($seenIds.ContainsKey($id)) { $status = 'Skipped'; $details = 'Duplicate selection.' }
            else {
                $seenIds[$id] = $true
                $uri = "$script:GraphV1/deviceManagement/managedDevices/$id"
                # Revalidate against the live record so renamed or reassigned devices are not acted on blindly.
                $current = Invoke-GraphCall -Uri "$uri`?`$select=id,deviceName,operatingSystem"
                if ($DeviceAction -eq 'FreshStart' -and $current.operatingSystem -ne 'Windows') {
                    $status = 'Skipped'; $details = "Fresh Start requires Windows (found '$($current.operatingSystem)')."
                } elseif ($PSCmdlet.ShouldProcess("$($current.deviceName) ($id)", $DeviceAction)) {
                    $body = $null
                    if ($DeviceAction -eq 'FreshStart') { $body = @{ keepUserData = [bool]$KeepUserData } | ConvertTo-Json -Compress }
                    Invoke-GraphCall -Uri "$uri/$verb" -Method POST -Body $body | Out-Null
                } else {
                    $status = if ($WhatIfPreference) { 'WhatIf' } else { 'Skipped'; $details = 'Not confirmed.' }
                }
            }
        } catch {
            if (Test-GraphNotFound $_) { $status = 'Failed'; $details = 'Device no longer exists in Intune.' }
            else {
                $status = 'Failed'
                $details = "$(Get-GraphErrorMessage $_) Check the device action status in Intune before retrying; the request may have reached the service."
            }
        }
        Write-FeatureLog "[$($row.DeviceName)] ${DeviceAction}: $status$(if ($details) { " - $details" })" $(if ($status -eq 'Requested') { 'OK' } else { 'WARN' })
        [PSCustomObject]@{
            RecordType = 'Result'; Id = $id; DeviceName = [string]$row.DeviceName
            DeviceAction = $DeviceAction; Status = $status; Details = $details
        }
    }
}

if ($Action -eq 'Resolve') { Invoke-Resolve } else { Invoke-Run }
