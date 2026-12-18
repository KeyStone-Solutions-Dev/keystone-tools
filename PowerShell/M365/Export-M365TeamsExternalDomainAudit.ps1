<#
.SYNOPSIS
Lists external domains and addresses that appear in Microsoft Teams audit activity.

.DESCRIPTION
Searches the unified audit log for Microsoft Teams records (RecordType MicrosoftTeams) over
the lookback window, extracts every email address referenced in the audit data, discards the
tenant's own accepted domains, and exports one row per external domain with the addresses
seen. Use it to review external collaboration before tightening Teams external access or
guest settings.

.PARAMETER Days
Number of days of audit data to search (1-365). Defaults to 30. Audit retention depends on
the tenant's licensing.

.PARAMETER OutputPath
Path of the CSV file to create. Defaults to a timestamped file in the current directory.

.EXAMPLE
.\Export-M365TeamsExternalDomainAudit.ps1

.EXAMPLE
.\Export-M365TeamsExternalDomainAudit.ps1 -Days 90 -OutputPath .\contoso-teams-external.csv

.NOTES
Requirements : ExchangeOnlineManagement module. Unified audit logging enabled. An account
               with the View-Only Audit Logs or Audit Logs role.
Writes       : CSV file at -OutputPath. Read-only against Microsoft 365.
#>
[CmdletBinding()]
param(
    [Parameter()]
    [ValidateRange(1, 365)]
    [int]$Days = 30,

    [string]$OutputPath = (Join-Path -Path (Get-Location) -ChildPath ('TeamsExternalDomains_{0}.csv' -f (Get-Date -Format 'yyyyMMdd_HHmm')))
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    throw 'The ExchangeOnlineManagement module is required. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
}

Connect-ExchangeOnline -ShowBanner:$false

try {
    # --- Time window (UTC) ---
    $start = (Get-Date).AddDays(-$Days).ToUniversalTime()
    $end   = (Get-Date).ToUniversalTime()

    # --- Tenant domains (lowercase strings) ---
    $tenantDomains =
        (Get-AcceptedDomain | Select-Object -ExpandProperty DomainName) +
        @(
            # Optional extras you may want to treat as internal
            (Get-OrganizationConfig).OrganizationId.ToString().Split('/')[-1] + '.onmicrosoft.com'
        )
    $tenantDomains = $tenantDomains | ForEach-Object { $_.ToLower() } | Sort-Object -Unique

    # --- Streaming audit search ---
    $sessionId = [guid]::NewGuid().ToString()
    $emailRegex = '\b([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b'

    # mapping: domain => HashSet[email]
    $mapping = @{}

    do {
        $batch = Search-UnifiedAuditLog `
            -StartDate $start `
            -EndDate   $end `
            -RecordType MicrosoftTeams `
            -ResultSize 5000 `
            -SessionId $sessionId `
            -SessionCommand ReturnLargeSet

        if ($batch) {
            foreach ($log in $batch) {
                # AuditData is normally a JSON string already
                $text = if ($log.AuditData -is [string]) { $log.AuditData } else { ($log.AuditData | ConvertTo-Json -Depth 5) }

                [regex]::Matches($text, $emailRegex) | ForEach-Object {
                    $local  = $_.Groups[1].Value
                    $domain = $_.Groups[2].Value.ToLower()
                    if (-not $domain) { return }

                    # Skip tenant/internal domains
                    if ($tenantDomains -contains $domain) { return }

                    $emailFull = ("$local@$domain").ToLower()

                    if (-not $mapping.ContainsKey($domain)) {
                        $mapping[$domain] = New-Object 'System.Collections.Generic.HashSet[string]'
                    }
                    # HashSet prevents duplicates
                    $null = $mapping[$domain].Add($emailFull)
                }
            }
        }

        Start-Sleep -Milliseconds 250   # be nice to throttling
    }
    while ($batch -and $batch.Count -gt 0)

    # --- Aggregate & export ---
    $rows = foreach ($kv in $mapping.GetEnumerator() | Sort-Object Key) {
        [PSCustomObject]@{
            Domain = $kv.Key
            Users  = ($kv.Value | Sort-Object) -join ';'
        }
    }

    $rows | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

    Write-Host ("Processed {0} domains; wrote {1}" -f @($rows).Count, $OutputPath)
}
finally {
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
}
