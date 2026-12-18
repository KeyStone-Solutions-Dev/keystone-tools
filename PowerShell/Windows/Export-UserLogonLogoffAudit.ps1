<#
.SYNOPSIS
Exports a user's logon and logoff events from the Windows Security event log to CSV.

.DESCRIPTION
Queries the Security log on one or more computers for logon (4624), logoff (4634), and
user-initiated logoff (4647) events within a date range, filters them to the specified
user, and exports the results to CSV.

Event ID and time filtering is done by the event log service, so only matching events are
returned. Fields are read by their position in each event's schema, which differs between
4624 and 4634/4647.

Read-only against the event log. The only write operation is the CSV export.

.PARAMETER UserName
The sAMAccountName to search for (e.g. jsmith). Do not include the domain.

.PARAMETER StartDate
Start of the search window. Defaults to 7 days ago.

.PARAMETER EndDate
End of the search window. Defaults to now.

.PARAMETER ComputerName
One or more computers whose Security log should be queried. Defaults to the local computer.
Interactive and RDP logons are recorded on the machine the user signed in to, not on the
domain controller.

.PARAMETER OutputPath
Path of the CSV file to create. Defaults to a timestamped file in the current directory.

.PARAMETER IncludeMessage
Include the full rendered event message in the output. Slower, and makes the CSV much larger.

.PARAMETER PassThru
Return the result objects to the pipeline in addition to writing the CSV.

.EXAMPLE
.\Export-UserLogonLogoffAudit.ps1 -UserName jsmith

.EXAMPLE
.\Export-UserLogonLogoffAudit.ps1 -UserName jsmith -StartDate 2026-12-01 -EndDate 2026-12-15

.EXAMPLE
.\Export-UserLogonLogoffAudit.ps1 -UserName jsmith -ComputerName WS-014, RDS-01 -OutputPath .\jsmith-logons.csv

.NOTES
Requirements : Windows PowerShell 5.1 or PowerShell 7+. Elevated session when querying the
               local computer; administrator rights on each remote computer otherwise.
               "Audit Logon" and "Audit Logoff" must be enabled for events to exist.
Writes       : CSV file at -OutputPath.
#>
[CmdletBinding()]
[OutputType([pscustomobject])]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$UserName,

    [datetime]$StartDate = (Get-Date).AddDays(-7),

    [datetime]$EndDate = (Get-Date),

    [ValidateNotNullOrEmpty()]
    [string[]]$ComputerName = @($env:COMPUTERNAME),

    [string]$OutputPath,

    [switch]$IncludeMessage,

    [switch]$PassThru
)

$ErrorActionPreference = 'Stop'

# Accept DOMAIN\user or user@domain input; events store the bare account name.
if ($UserName -match '\\') { $UserName = $UserName.Split('\')[-1] }
elseif ($UserName -match '@') { $UserName = $UserName.Split('@')[0] }

if ($EndDate -le $StartDate) {
    throw 'EndDate must be later than StartDate.'
}

$isLocalOnly = -not ($ComputerName | Where-Object { $_ -notin @($env:COMPUTERNAME, 'localhost', '.') })
if ($isLocalOnly) {
    $principal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw 'Reading the local Security log requires an elevated PowerShell session.'
    }
}

if (-not $OutputPath) {
    $OutputPath = Join-Path -Path (Get-Location) -ChildPath (
        'UserActivity_{0}_{1}_to_{2}.csv' -f $UserName, $StartDate.ToString('yyyyMMdd'), $EndDate.ToString('yyyyMMdd')
    )
}

# Property positions per event schema.
# 4624: 5 TargetUserName, 6 TargetDomainName, 7 TargetLogonId, 8 LogonType,
#       10 AuthenticationPackageName, 11 WorkstationName, 18 IpAddress
# 4634: 1 TargetUserName, 2 TargetDomainName, 3 TargetLogonId, 4 LogonType
# 4647: 1 TargetUserName, 2 TargetDomainName, 3 TargetLogonId
$fieldMap = @{
    4624 = @{ EventType = 'Logon';               User = 5; Domain = 6; LogonId = 7; LogonType = 8;  AuthPackage = 10;   Workstation = 11;   SourceIP = 18 }
    4634 = @{ EventType = 'Logoff';              User = 1; Domain = 2; LogonId = 3; LogonType = 4;  AuthPackage = $null; Workstation = $null; SourceIP = $null }
    4647 = @{ EventType = 'Logoff (user-initiated)'; User = 1; Domain = 2; LogonId = 3; LogonType = $null; AuthPackage = $null; Workstation = $null; SourceIP = $null }
}

$logonTypeNames = @{
    2  = 'Interactive'
    3  = 'Network'
    4  = 'Batch'
    5  = 'Service'
    7  = 'Unlock'
    8  = 'NetworkCleartext'
    9  = 'NewCredentials'
    10 = 'RemoteInteractive'
    11 = 'CachedInteractive'
    12 = 'CachedRemoteInteractive'
    13 = 'CachedUnlock'
}

function Get-EventProperty {
    param(
        [System.Diagnostics.Eventing.Reader.EventRecord]$Record,
        [AllowNull()]
        [object]$Index
    )

    if ($null -eq $Index -or $Index -ge $Record.Properties.Count) {
        return $null
    }

    $value = $Record.Properties[$Index].Value
    if ($null -eq $value -or [string]$value -in @('', '-')) {
        return $null
    }

    return $value
}

$filter = @{
    LogName   = 'Security'
    Id        = @(4624, 4634, 4647)
    StartTime = $StartDate
    EndTime   = $EndDate
}

$results = [System.Collections.Generic.List[object]]::new()

foreach ($computer in $ComputerName) {
    Write-Host "Querying Security log on $computer ($($StartDate.ToString('yyyy-MM-dd HH:mm')) to $($EndDate.ToString('yyyy-MM-dd HH:mm')))..." -ForegroundColor Yellow

    $getParams = @{ FilterHashtable = $filter }
    if ($computer -notin @($env:COMPUTERNAME, 'localhost', '.')) {
        $getParams.ComputerName = $computer
    }

    try {
        $events = Get-WinEvent @getParams
    }
    catch {
        if ($_.FullyQualifiedErrorId -like 'NoMatchingEventsFound*') {
            Write-Host "  No logon/logoff events in range on $computer." -ForegroundColor DarkGray
            continue
        }

        Write-Warning "Failed to query $computer`: $($_.Exception.Message)"
        continue
    }

    $matched = 0
    foreach ($record in $events) {
        $map = $fieldMap[$record.Id]
        $eventUser = Get-EventProperty -Record $record -Index $map.User
        if ($eventUser -ne $UserName) {
            continue
        }

        $logonType = Get-EventProperty -Record $record -Index $map.LogonType
        $logonTypeName = if ($null -ne $logonType -and $logonTypeNames.ContainsKey([int]$logonType)) { $logonTypeNames[[int]$logonType] } else { $null }
        $logonId = Get-EventProperty -Record $record -Index $map.LogonId

        $row = [ordered]@{
            Date          = $record.TimeCreated.ToString('yyyy-MM-dd')
            Time          = $record.TimeCreated.ToString('HH:mm:ss')
            Computer      = $record.MachineName
            EventId       = $record.Id
            EventType     = $map.EventType
            UserName      = $eventUser
            Domain        = Get-EventProperty -Record $record -Index $map.Domain
            LogonType     = $logonType
            LogonTypeName = $logonTypeName
            LogonId       = if ($null -ne $logonId) { '0x{0:X}' -f [uint64]$logonId } else { $null }
            SourceIP      = Get-EventProperty -Record $record -Index $map.SourceIP
            Workstation   = Get-EventProperty -Record $record -Index $map.Workstation
            AuthPackage   = Get-EventProperty -Record $record -Index $map.AuthPackage
        }

        if ($IncludeMessage) {
            $row.EventMessage = $record.Message -replace "`r?`n", ' '
        }

        $results.Add([pscustomobject]$row)
        $matched++
    }

    Write-Host "  $matched matching event(s) for $UserName on $computer." -ForegroundColor Gray
}

if ($results.Count -eq 0) {
    Write-Host "No logon/logoff events found for user: $UserName." -ForegroundColor Red
    return
}

$sorted = $results | Sort-Object Date, Time
$sorted | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host "Exported $($results.Count) event(s) to $OutputPath" -ForegroundColor Green

if ($PassThru) {
    $sorted
}
