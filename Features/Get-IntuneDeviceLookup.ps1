<#
.SYNOPSIS
    Looks up Intune managed devices by exact device name or a DeviceName CSV.
.DESCRIPTION
    Returns every matching record, or an explicit NotFound/Failed row for each unique input.
    OSBuild is the full Intune osVersion. EncryptionState is Intune's isEncrypted flag,
    not verified BitLocker status. EnrollmentProfile and EnrolledDate come from the managed device.
    Uses the beta managed-device API and requires DeviceManagementManagedDevices.Read.All.
.EXAMPLE
    & .\Features\Get-IntuneDeviceLookup.ps1 -DeviceName 'PC-001' -PassThru
.EXAMPLE
    & .\Features\Get-IntuneDeviceLookup.ps1 -CsvPath '.\devices.csv' -PassThru
#>
[CmdletBinding(DefaultParameterSetName = 'Name')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Name')][AllowEmptyString()][string]$DeviceName,
    [Parameter(Mandatory, ParameterSetName = 'Csv')][string]$CsvPath,
    [string]$TenantId,
    [switch]$SkipGraphConnect,
    [switch]$PassThru,
    [scriptblock]$LogAction
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\Shared\Invoke-IntuneGraphWithRetry.ps1')

function Write-DeviceLookupLog {
    param([string]$Message, [string]$Level = 'INFO')
    if ($LogAction) { & $LogAction $Message $Level }
    else { Write-Information "[$Level] $Message" -InformationAction Continue }
}

$names = [System.Collections.Generic.List[string]]::new()
$seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
if ($PSCmdlet.ParameterSetName -eq 'Csv') {
    $header = Get-Content -LiteralPath $CsvPath -Encoding UTF8 -TotalCount 1
    if ([string]::IsNullOrWhiteSpace($header)) { throw 'The CSV is empty or has no DeviceName header.' }
    $delimiter = $null
    foreach ($candidate in @(',', ';')) {
        $headerRow = @($header, '"header-probe"') | ConvertFrom-Csv -Delimiter $candidate
        if ('DeviceName' -in $headerRow.PSObject.Properties.Name) { $delimiter = $candidate; break }
    }
    if (-not $delimiter) { throw 'The CSV must have a DeviceName column (comma or semicolon delimited).' }
    $inputNames = @(Import-Csv -LiteralPath $CsvPath -Delimiter $delimiter -Encoding UTF8 | ForEach-Object { $_.DeviceName })
} else { $inputNames = @($DeviceName) }
foreach ($value in $inputNames) {
    $name = ([string]$value).Trim()
    if ($name -and $seen.Add($name)) { $names.Add($name) }
}
if ($names.Count -eq 0) { throw 'Enter a device name or supply a CSV containing at least one nonblank DeviceName.' }

$scope = 'DeviceManagementManagedDevices.Read.All'
if (-not $SkipGraphConnect) { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
$context = Get-MgContext
if ($TenantId -and $context -and $context.TenantId -ne $TenantId) {
    throw 'The Graph session belongs to a different tenant. Sign out and reconnect before looking up devices.'
}
$hasScope = $context -and ($scope -in $context.Scopes -or 'DeviceManagementManagedDevices.ReadWrite.All' -in $context.Scopes)
if (-not $hasScope -and -not $SkipGraphConnect) {
    $connect = @{ Scopes = @($scope); NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop' }
    if ($TenantId) { $connect.TenantId = $TenantId }
    elseif ($context -and $context.TenantId) { $connect.TenantId = $context.TenantId }
    Connect-MgGraph @connect | Out-Null
    $context = Get-MgContext
}
if (-not $context -or ($scope -notin $context.Scopes -and 'DeviceManagementManagedDevices.ReadWrite.All' -notin $context.Scopes)) {
    throw "Missing Microsoft Graph permission: $scope. Sign in with the required permission before looking up devices."
}
if ($TenantId -and $context.TenantId -ne $TenantId) { throw 'Tenant verification failed; the lookup was not started.' }
$tenant = [string]$context.TenantId

function New-DeviceLookupRow {
    param([string]$InputName, $ManagedDevice, [string]$Status, [string]$Details = '', [string]$EnrollmentProfile = 'Unknown')
    $encryption = 'Unknown'
    if ($ManagedDevice.isEncrypted -is [bool]) {
        $encryption = if ($ManagedDevice.isEncrypted) { 'Encrypted' } else { 'Not encrypted' }
    }
    $enrolledDate = 'Unknown'
    if ($null -ne $ManagedDevice.enrolledDateTime -and [string]$ManagedDevice.enrolledDateTime) {
        $date = [DateTimeOffset]::MinValue
        $parsed = if ($ManagedDevice.enrolledDateTime -is [DateTimeOffset]) {
            $date = $ManagedDevice.enrolledDateTime
            $true
        } elseif ($ManagedDevice.enrolledDateTime -is [DateTime]) {
            $value = $ManagedDevice.enrolledDateTime
            if ($value.Kind -eq [DateTimeKind]::Unspecified) { $value = [DateTime]::SpecifyKind($value, [DateTimeKind]::Utc) }
            $date = [DateTimeOffset]$value
            $true
        } else {
            [DateTimeOffset]::TryParse([string]$ManagedDevice.enrolledDateTime, [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$date)
        }
        if ($parsed -and $date.Year -gt 1) {
            $enrolledDate = $date.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz', [Globalization.CultureInfo]::InvariantCulture)
        } else {
            $dateIssue = 'Intune returned an invalid enrollment date.'
            $Details = (@($Details, $dateIssue) | Where-Object { $_ }) -join ' '
            Write-DeviceLookupLog "$InputName`: $dateIssue" 'WARN'
        }
    }
    [PSCustomObject]@{
        InputName = $InputName
        DeviceName = if ($ManagedDevice) { [string]$ManagedDevice.deviceName } else { $InputName }
        SerialNumber = if (-not [string]::IsNullOrWhiteSpace([string]$ManagedDevice.serialNumber)) { [string]$ManagedDevice.serialNumber } else { 'Unknown' }
        Manufacturer = if (-not [string]::IsNullOrWhiteSpace([string]$ManagedDevice.manufacturer)) { [string]$ManagedDevice.manufacturer } else { 'Unknown' }
        Model = if (-not [string]::IsNullOrWhiteSpace([string]$ManagedDevice.model)) { [string]$ManagedDevice.model } else { 'Unknown' }
        OperatingSystem = if ($ManagedDevice.operatingSystem) { [string]$ManagedDevice.operatingSystem } else { 'Unknown' }
        OSBuild = if ($ManagedDevice.osVersion) { [string]$ManagedDevice.osVersion } else { 'Unknown' }
        EncryptionState = $encryption
        Compliance = if ($ManagedDevice.complianceState) { [string]$ManagedDevice.complianceState } else { 'Unknown' }
        EnrollmentProfile = $EnrollmentProfile
        EnrolledDate = $enrolledDate
        LookupStatus = $Status
        Id = if ($ManagedDevice) { [string]$ManagedDevice.id } else { '' }
        Details = $Details
        TenantId = $tenant
    }
}

function Get-DeviceLookupEnrollmentProfile {
    param([Parameter(Mandatory)]$ManagedDevice)
    if ($ManagedDevice.enrollmentProfileName -is [string] -and
        -not [string]::IsNullOrWhiteSpace($ManagedDevice.enrollmentProfileName)) {
        return [PSCustomObject]@{ Name = $ManagedDevice.enrollmentProfileName; Error = '' }
    }
    try {
        $id = [uri]::EscapeDataString([string]$ManagedDevice.id)
        $uri = "https://graph.microsoft.com/beta/deviceManagement/managedDevices/$id`?`$select=id,enrollmentProfileName"
        $detail = Invoke-IntuneGraphWithRetry -ScriptBlock {
            Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
        } -OnRetry {
            param($attempt, $delaySeconds, $message)
            Write-DeviceLookupLog "Enrollment profile request unavailable; retry $attempt after ${delaySeconds}s." 'WARN'
        }
        if (-not $detail.id -or [string]$detail.id -ne [string]$ManagedDevice.id) {
            throw 'The detail response did not identify the requested managed device.'
        }
        if ($detail.enrollmentProfileName -is [string]) {
            $profile = if ([string]::IsNullOrWhiteSpace($detail.enrollmentProfileName)) { 'Not assigned' }
                else { $detail.enrollmentProfileName }
            return [PSCustomObject]@{ Name = $profile; Error = '' }
        }
        $message = 'Enrollment profile was not returned by the managed-device detail request.'
    } catch {
        $message = "Enrollment profile lookup failed: $($_.Exception.Message)"
        if ($_.ErrorDetails.Message) { $message += " $($_.ErrorDetails.Message)" }
    }
    Write-DeviceLookupLog "$($ManagedDevice.deviceName): $message" 'WARN'
    return [PSCustomObject]@{ Name = 'Unknown'; Error = $message }
}

$rows = [System.Collections.Generic.List[object]]::new()
$select = 'id,deviceName,serialNumber,manufacturer,model,operatingSystem,osVersion,isEncrypted,complianceState,enrollmentProfileName,enrolledDateTime'
$index = 0
foreach ($name in $names) {
    $index++
    Write-DeviceLookupLog "Looking up $index/$($names.Count): $name"
    $matches = [System.Collections.Generic.List[object]]::new()
    try {
        $filter = [uri]::EscapeDataString("deviceName eq '$($name.Replace("'", "''"))'")
        $uri = "https://graph.microsoft.com/beta/deviceManagement/managedDevices?`$filter=$filter&`$select=$select"
        while ($uri) {
            $response = Invoke-IntuneGraphWithRetry -ScriptBlock {
                Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
            } -OnRetry {
                param($attempt, $delaySeconds, $message)
                Write-DeviceLookupLog "Graph request unavailable; retry $attempt after ${delaySeconds}s." 'WARN'
            }
            if ($null -eq $response.value) { throw 'Graph returned an incomplete device collection.' }
            foreach ($device in $response.value) {
                if ([string]::Equals([string]$device.deviceName, $name, [StringComparison]::OrdinalIgnoreCase)) {
                    if (-not $device.id) { throw 'Graph returned a matching device without an Intune device ID.' }
                    $matches.Add($device)
                }
            }
            $uri = [string]$response.'@odata.nextLink'
        }
        if ($matches.Count -eq 0) {
            $rows.Add((New-DeviceLookupRow $name $null 'NotFound' 'No visible Intune managed device has this exact name.'))
            Write-DeviceLookupLog "No device found for '$name'." 'WARN'
        } else {
            $details = if ($matches.Count -gt 1) { "$($matches.Count) records share this name; review the Intune device IDs." } else { '' }
            foreach ($device in $matches) {
                $profile = Get-DeviceLookupEnrollmentProfile -ManagedDevice $device
                $rowDetails = (@($details, $profile.Error) | Where-Object { $_ }) -join ' '
                $rows.Add((New-DeviceLookupRow -InputName $name -ManagedDevice $device -Status 'Found' `
                    -Details $rowDetails -EnrollmentProfile $profile.Name))
            }
            Write-DeviceLookupLog "Found $($matches.Count) record(s) for '$name'." 'OK'
        }
    } catch {
        $details = $_.Exception.Message
        if ($_.ErrorDetails.Message) { $details += " $($_.ErrorDetails.Message)" }
        $rows.Add((New-DeviceLookupRow $name $null 'Failed' $details))
        Write-DeviceLookupLog "Lookup failed for '$name': $details" 'ERR'
    }
}
Write-DeviceLookupLog "Lookup finished: $($rows.Count) row(s), $(@($rows | Where-Object LookupStatus -eq 'Failed').Count) failed name(s)."
if ($PassThru) { $rows.ToArray() }
else { $rows | Format-Table DeviceName, SerialNumber, Manufacturer, Model, OperatingSystem, OSBuild, EncryptionState, Compliance, EnrollmentProfile, EnrolledDate, LookupStatus, Details -AutoSize }
