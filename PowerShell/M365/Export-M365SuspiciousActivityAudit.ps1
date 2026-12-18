<#
.SYNOPSIS
Exports mailbox and sign-in audit data for a set of users to a multi-tab Excel workbook.

.DESCRIPTION
Collects evidence for suspected account compromise (BEC) investigations:
  - Entra ID sign-ins (all, outside the US, failures) via Microsoft Graph
  - Mailbox forwarding, inbox rules, and delegated permissions via Exchange Online
  - Unified audit log entries for the users
  - Outbound message trace for the last 10 days

Results are written to a single .xlsx workbook with one worksheet per data set. The workbook
is built with a small built-in writer (System.IO.Compression), so no third-party Excel module
is required.

Read-only against Microsoft 365. The only write operation is the local workbook.

.PARAMETER UsersCsv
One or more user principal names. Accepts a comma-delimited string or an array.

.PARAMETER DaysBack
Number of days of sign-in and unified audit log data to collect (1-365). Defaults to 30.
Message trace is always limited to the last 10 days.

.PARAMETER ClientName
Prefix for the output file name. Defaults to "Audit".

.PARAMETER OutputPath
Path of the .xlsx file to create. Defaults to <ClientName>_Audit_<yyyyMMdd_HHmm>.xlsx in the
current directory.

.EXAMPLE
.\Export-M365SuspiciousActivityAudit.ps1 -UsersCsv "user1@contoso.com,user2@contoso.com"

.EXAMPLE
.\Export-M365SuspiciousActivityAudit.ps1 -UsersCsv user1@contoso.com -DaysBack 14 -ClientName Contoso

.NOTES
Requirements : ExchangeOnlineManagement and Microsoft.Graph.Authentication modules.
               Graph scopes AuditLog.Read.All and Directory.Read.All (admin consent).
               Exchange role with View-Only Audit Logs / Message Tracking.
Writes       : .xlsx workbook at -OutputPath.
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)]
  [string[]]$UsersCsv,

  [ValidateRange(1, 365)]
  [int]$DaysBack = 30,

  [ValidateNotNullOrEmpty()]
  [string]$ClientName = "Audit",

  [string]$OutputPath
)

$ErrorActionPreference = 'Stop'

# -----------------------------
# CONFIG
# -----------------------------
$Users = @($UsersCsv | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

if ($Users.Count -eq 0) {
  throw "No users were provided. Pass one or more UPNs with -UsersCsv."
}

$StartUtc = (Get-Date).AddDays(-$DaysBack).ToUniversalTime()
$EndUtc   = (Get-Date).ToUniversalTime()

$Timestamp = (Get-Date).ToString("yyyyMMdd_HHmm")
$OutXlsx   = if ($OutputPath) { $OutputPath } else { Join-Path $PWD "${ClientName}_Audit_$Timestamp.xlsx" }

# For location filtering - Graph returns countryOrRegion often as "US"
$USCountryCodes = @("US", "USA", "United States", "UnitedStates")

# -----------------------------
# MODULES
# -----------------------------
function Import-RequiredModule {
  param([Parameter(Mandatory)][string]$Name)
  if (-not (Get-Module -ListAvailable -Name $Name)) {
    throw "The $Name module is required. Install it with: Install-Module $Name -Scope CurrentUser"
  }
  Import-Module $Name -ErrorAction Stop
}

Import-RequiredModule ExchangeOnlineManagement
Import-RequiredModule Microsoft.Graph.Authentication

# -----------------------------
# XLSX WRITER (no third-party module)
# -----------------------------
function ConvertTo-XlsxCellText {
  param([AllowNull()][object]$Value)

  if ($null -eq $Value) { return '' }
  $text = if ($Value -is [datetime]) { $Value.ToString('yyyy-MM-dd HH:mm:ss') } else { [string]$Value }

  # Strip characters that are invalid in XML 1.0, then cap at Excel's 32,767-character cell limit.
  $text = [regex]::Replace($text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
  if ($text.Length -gt 32767) { $text = $text.Substring(0, 32750) + '...[truncated]' }

  return [System.Security.SecurityElement]::Escape($text)
}

function Get-XlsxColumnName {
  param([int]$Index)  # 1-based
  $name = ''
  while ($Index -gt 0) {
    $mod = ($Index - 1) % 26
    $name = [char](65 + $mod) + $name
    $Index = [int][math]::Floor(($Index - $mod) / 26)
  }
  return $name
}

function Export-XlsxWorkbook {
  <#
    Writes an ordered dictionary of WorksheetName => rows to a .xlsx file.
    All values are written as text. The header row is bold and frozen; column widths are
    sized to content (capped at 80 characters).
  #>
  param(
    [Parameter(Mandatory)][string]$Path,
    [Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Worksheets
  )

  Add-Type -AssemblyName System.IO.Compression
  Add-Type -AssemblyName System.IO.Compression.FileSystem

  $fullPath = [System.IO.Path]::GetFullPath($Path)
  if (Test-Path -LiteralPath $fullPath) { Remove-Item -LiteralPath $fullPath -Force }

  $utf8 = New-Object System.Text.UTF8Encoding($false)
  $zip = [System.IO.Compression.ZipFile]::Open($fullPath, [System.IO.Compression.ZipArchiveMode]::Create)

  try {
    $writeEntry = {
      param([string]$EntryName, [string]$Content)
      $entry = $zip.CreateEntry($EntryName)
      $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
      try { $writer.Write($Content) } finally { $writer.Dispose() }
    }

    $sheetNames = @()
    $sheetIndex = 0

    foreach ($sheetKey in $Worksheets.Keys) {
      $sheetIndex++
      $sheetName = ([string]$sheetKey -replace '[\[\]\*\?/\\:]', '_')
      if ($sheetName.Length -gt 31) { $sheetName = $sheetName.Substring(0, 31) }
      $sheetNames += $sheetName

      $rows = @($Worksheets[$sheetKey] | Where-Object { $null -ne $_ })
      if ($rows.Count -eq 0) {
        $rows = @([pscustomobject]@{ Status = 'No records found' })
      }

      $columns = @($rows[0].PSObject.Properties.Name)
      $widths = @($columns | ForEach-Object { $_.Length })

      $sb = New-Object System.Text.StringBuilder

      # Header row
      [void]$sb.Append('<row r="1">')
      for ($c = 0; $c -lt $columns.Count; $c++) {
        $ref = (Get-XlsxColumnName ($c + 1)) + '1'
        [void]$sb.Append('<c r="' + $ref + '" t="inlineStr" s="1"><is><t xml:space="preserve">' + (ConvertTo-XlsxCellText $columns[$c]) + '</t></is></c>')
      }
      [void]$sb.Append('</row>')

      # Data rows
      $r = 1
      foreach ($row in $rows) {
        $r++
        [void]$sb.Append('<row r="' + $r + '">')
        for ($c = 0; $c -lt $columns.Count; $c++) {
          $raw = $row.($columns[$c])
          $plain = if ($null -eq $raw) { '' } elseif ($raw -is [datetime]) { $raw.ToString('yyyy-MM-dd HH:mm:ss') } else { [string]$raw }
          if ($plain.Length -gt $widths[$c]) { $widths[$c] = $plain.Length }
          if ($plain.Length -eq 0) { continue }
          $ref = (Get-XlsxColumnName ($c + 1)) + $r
          [void]$sb.Append('<c r="' + $ref + '" t="inlineStr"><is><t xml:space="preserve">' + (ConvertTo-XlsxCellText $raw) + '</t></is></c>')
        }
        [void]$sb.Append('</row>')
      }

      $cols = New-Object System.Text.StringBuilder
      for ($c = 0; $c -lt $columns.Count; $c++) {
        $w = [math]::Min([math]::Max($widths[$c] + 2, 8), 80)
        [void]$cols.Append('<col min="' + ($c + 1) + '" max="' + ($c + 1) + '" width="' + $w + '" customWidth="1"/>')
      }

      $sheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
        '<cols>' + $cols.ToString() + '</cols>' +
        '<sheetData>' + $sb.ToString() + '</sheetData>' +
        '</worksheet>'

      & $writeEntry "xl/worksheets/sheet$sheetIndex.xml" $sheetXml
    }

    $sheetEntries = ''
    $sheetRels = ''
    $sheetOverrides = ''
    for ($i = 1; $i -le $sheetNames.Count; $i++) {
      $sheetEntries   += '<sheet name="' + [System.Security.SecurityElement]::Escape($sheetNames[$i - 1]) + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>'
      $sheetRels      += '<Relationship Id="rId' + $i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + $i + '.xml"/>'
      $sheetOverrides += '<Override PartName="/xl/worksheets/sheet' + $i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    }
    $stylesRelId = $sheetNames.Count + 1

    & $writeEntry '[Content_Types].xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      $sheetOverrides + '</Types>')

    & $writeEntry '_rels/.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>')

    & $writeEntry 'xl/workbook.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' + $sheetEntries + '</sheets></workbook>')

    & $writeEntry 'xl/_rels/workbook.xml.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $sheetRels +
      '<Relationship Id="rId' + $stylesRelId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>')

    & $writeEntry 'xl/styles.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>')
  }
  finally {
    $zip.Dispose()
  }
}

# -----------------------------
# CONNECT
# -----------------------------
try {
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
Connect-ExchangeOnline -ShowProgress:$true | Out-Null

Write-Host "Connecting to Microsoft Graph (Sign-in logs)..." -ForegroundColor Cyan
# Requires admin-consented Graph permissions for sign-in logs in most orgs:
# AuditLog.Read.All (+ Directory.Read.All recommended)
Connect-MgGraph -Scopes @("AuditLog.Read.All","Directory.Read.All") | Out-Null

# -----------------------------
# GRAPH SIGN-IN LOGS (30 days)
# -----------------------------
function Get-SignInsForUsers {
  param(
    [string[]]$UserPrincipalNames,
    [datetime]$StartDateUtc,
    [datetime]$EndDateUtc
  )

  $all = New-Object System.Collections.Generic.List[object]

  foreach ($upn in $UserPrincipalNames) {
    Write-Host "Fetching sign-ins for $upn ..." -ForegroundColor Gray

    # Graph OData datetime format
    $start = $StartDateUtc.ToString("o")
    $end   = $EndDateUtc.ToString("o")

    # NOTE: Use v1.0 auditLogs/signIns endpoint. We page through @odata.nextLink
    # Filter by UPN and date range
    $uri = "https://graph.microsoft.com/v1.0/auditLogs/signIns?`$filter=userPrincipalName eq '$upn' and createdDateTime ge $start and createdDateTime le $end&`$top=999"

    while ($uri) {
      $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
      if ($resp.value) {
        foreach ($row in $resp.value) { $all.Add($row) }
      }
      $uri = $resp.'@odata.nextLink'
    }
  }

  return $all
}

$SignInsRaw = Get-SignInsForUsers -UserPrincipalNames $Users -StartDateUtc $StartUtc -EndDateUtc $EndUtc

# Flatten to Excel-friendly objects
$SignIns = $SignInsRaw | ForEach-Object {
  $country = $_.location.countryOrRegion
  $state   = $_.location.state
  $city    = $_.location.city
  $ip      = $_.ipAddress
  $status  = if ($_.status) { "$($_.status.errorCode) - $($_.status.failureReason)" } else { "" }

  [pscustomobject]@{
    CreatedDateTime      = $_.createdDateTime
    UserPrincipalName    = $_.userPrincipalName
    AppDisplayName       = $_.appDisplayName
    ResourceDisplayName  = $_.resourceDisplayName
    ClientAppUsed        = $_.clientAppUsed
    IPAddress            = $ip
    CountryOrRegion      = $country
    State                = $state
    City                 = $city
    ConditionalAccess    = ($_.appliedConditionalAccessPolicies | ForEach-Object { $_.displayName + ":" + $_.result }) -join "; "
    AuthenticationDetail = ($_.authenticationDetails | ForEach-Object { $_.authenticationMethod + ":" + $_.succeeded }) -join "; "
    DeviceOS             = $_.deviceDetail.operatingSystem
    Browser              = $_.deviceDetail.browser
    DeviceId             = $_.deviceDetail.deviceId
    IsCompliant          = $_.deviceDetail.isCompliant
    IsManaged            = $_.deviceDetail.isManaged
    Status               = $status
    ErrorCode            = $_.status.errorCode
    FailureReason        = $_.status.failureReason
    CorrelationId        = $_.correlationId
    SignInEventTypes     = ($_.signInEventTypes -join ",")
  }
}

$SignInsOutsideUS = $SignIns | Where-Object {
  $c = $_.CountryOrRegion
  $c -and ($USCountryCodes -notcontains $c)
}

$SignInsFailures = $SignIns | Where-Object { $_.ErrorCode -ne 0 }

# -----------------------------
# EXCHANGE: FORWARDING / INBOX RULES / PERMISSIONS
# -----------------------------
Write-Host "Collecting Exchange mailbox settings..." -ForegroundColor Cyan

$MailboxForwarding = foreach ($m in $Users) {
  $mbx = Get-Mailbox -Identity $m -ErrorAction SilentlyContinue
  if ($mbx) {
    [pscustomobject]@{
      Mailbox                    = $m
      ForwardingAddress          = $mbx.ForwardingAddress
      ForwardingSmtpAddress      = $mbx.ForwardingSmtpAddress
      DeliverToMailboxAndForward = $mbx.DeliverToMailboxAndForward
      RecipientTypeDetails       = $mbx.RecipientTypeDetails
    }
  }
}

$MailboxInboxRules = foreach ($m in $Users) {
  Get-InboxRule -Mailbox $m -ErrorAction SilentlyContinue | ForEach-Object {
    [pscustomobject]@{
      MailboxOwnerId         = $m
      RuleName               = $_.Name
      Enabled                = $_.Enabled
      Priority               = $_.Priority
      Description            = $_.Description
      ForwardTo              = ($_.ForwardTo -join "; ")
      RedirectTo             = ($_.RedirectTo -join "; ")
      ForwardAsAttachmentTo  = ($_.ForwardAsAttachmentTo -join "; ")
      DeleteMessage          = $_.DeleteMessage
      MoveToFolder           = $_.MoveToFolder
      MarkAsRead             = $_.MarkAsRead
      StopProcessingRules    = $_.StopProcessingRules
      From                   = ($_.From -join "; ")
      SubjectContainsWords   = ($_.SubjectContainsWords -join "; ")
      BodyContainsWords      = ($_.BodyContainsWords -join "; ")
      SentTo                 = ($_.SentTo -join "; ")
    }
  }
}

$MailboxPermissions = foreach ($m in $Users) {
  # FullAccess delegates
  $full = Get-MailboxPermission -Identity $m -ErrorAction SilentlyContinue |
    Where-Object { $_.User -notlike "NT AUTHORITY\SELF" -and $_.IsInherited -eq $false }

  foreach ($p in $full) {
    [pscustomobject]@{
      Mailbox        = $m
      PermissionType = "MailboxPermission"
      Trustee        = $p.User.ToString()
      AccessRights   = ($p.AccessRights -join ",")
      Deny           = $p.Deny
      Inherited      = $p.IsInherited
    }
  }

  # SendAs / SendOnBehalf (SendAs is recipient permission; SendOnBehalf is on mailbox)
  $sendAs = Get-RecipientPermission -Identity $m -ErrorAction SilentlyContinue
  foreach ($rp in $sendAs) {
    [pscustomobject]@{
      Mailbox        = $m
      PermissionType = "RecipientPermission"
      Trustee        = $rp.Trustee.ToString()
      AccessRights   = ($rp.AccessRights -join ",")
      Deny           = $null
      Inherited      = $null
    }
  }

  $mbx = Get-Mailbox -Identity $m -ErrorAction SilentlyContinue
  if ($mbx -and $mbx.GrantSendOnBehalfTo) {
    foreach ($g in $mbx.GrantSendOnBehalfTo) {
      [pscustomobject]@{
        Mailbox        = $m
        PermissionType = "SendOnBehalf"
        Trustee        = $g.ToString()
        AccessRights   = "SendOnBehalf"
        Deny           = $null
        Inherited      = $null
      }
    }
  }
}

# -----------------------------
# PURVIEW: UNIFIED AUDIT LOG (30 days)
# -----------------------------
Write-Host "Searching Unified Audit Log ($DaysBack days)..." -ForegroundColor Cyan
# Depending on tenant size, you may need to page via SessionId/SessionCommand
$AuditRows = New-Object System.Collections.Generic.List[object]
$SessionId = "${ClientName}_$Timestamp"
$ResultSize = 5000

$batchCount = $ResultSize
while ($batchCount -ge $ResultSize) {
  $batch = Search-UnifiedAuditLog -StartDate $StartUtc -EndDate $EndUtc `
    -UserIds $Users -ResultSize $ResultSize `
    -SessionId $SessionId -SessionCommand "ReturnLargeSet" -ErrorAction Stop

  $batchCount = @($batch).Count

  if ($batchCount -gt 0) {
    foreach ($b in $batch) { $AuditRows.Add($b) }
  }
}

if ($AuditRows.Count -eq 0) {
  Write-Host "Unified Audit Log returned no rows for the provided users/date range." -ForegroundColor Yellow
  Write-Host "Check that auditing is enabled and your account has permission to search audit logs." -ForegroundColor Yellow
}

$UnifiedAuditLog = if ($AuditRows.Count -eq 0) {
  @([pscustomobject]@{
    CreationDate = $null
    UserIds      = $null
    Operation    = $null
    Workload     = $null
    ClientIP     = $null
    ObjectId     = $null
    RecordType   = $null
    ResultStatus = $null
    AuditData    = "No unified audit log records returned for selected users/date range."
  })
} else {
  $AuditRows | ForEach-Object {
    [pscustomobject]@{
      CreationDate = $_.CreationDate
      UserIds      = if ($_.UserIds -is [array]) { $_.UserIds -join "; " } else { [string]$_.UserIds }
      Operation    = $_.Operation
      Workload     = $_.Workload
      ClientIP     = $_.ClientIP
      ObjectId     = $_.ObjectId
      RecordType   = $_.RecordType
      ResultStatus = $_.ResultStatus
      AuditData    = $_.AuditData
    }
  }
}

# -----------------------------
# MESSAGE TRACE (last ~10 days via PS)
# -----------------------------
Write-Host "Collecting Message Trace (last 10 days only via Get-MessageTrace)..." -ForegroundColor Cyan
$TraceStart = (Get-Date).AddDays(-10)
$TraceEnd   = Get-Date

$MessageTrace10 = foreach ($m in $Users) {
  # Search outbound messages sent by the mailbox
  Get-MessageTrace -SenderAddress $m -StartDate $TraceStart -EndDate $TraceEnd -PageSize 5000 -ErrorAction SilentlyContinue |
    Select-Object @{n="SenderAddress";e={$_.SenderAddress}},
                  @{n="RecipientAddress";e={$_.RecipientAddress}},
                  @{n="Subject";e={$_.Subject}},
                  @{n="Status";e={$_.Status}},
                  @{n="FromIP";e={$_.FromIP}},
                  @{n="ToIP";e={$_.ToIP}},
                  @{n="Size";e={$_.Size}},
                  @{n="MessageId";e={$_.MessageId}},
                  @{n="Received";e={$_.Received}}
}

# -----------------------------
# EXPORT TO EXCEL (multi-tab)
# -----------------------------
Write-Host "Writing Excel workbook: $OutXlsx" -ForegroundColor Green

$worksheets = [ordered]@{
  SignIns_All         = $SignIns
  SignIns_OutsideUS   = $SignInsOutsideUS
  SignIns_Failures    = $SignInsFailures
  Mailbox_Forwarding  = $MailboxForwarding
  Mailbox_InboxRules  = $MailboxInboxRules
  Mailbox_Permissions = $MailboxPermissions
  UnifiedAuditLog     = $UnifiedAuditLog
  MessageTrace_10Days = $MessageTrace10
}

Export-XlsxWorkbook -Path $OutXlsx -Worksheets $worksheets

Write-Host "Done. Workbook created: $OutXlsx" -ForegroundColor Green
}
finally {
  # -----------------------------
  # CLEANUP
  # -----------------------------
  Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
  Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}
