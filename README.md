# KeyStone Tools

This repository contains KeyStone Solutions internal tooling. The PowerShell utilities live under [PowerShell/](PowerShell/), grouped by topic. The summaries below list each script, a short description, and basic usage notes; paths are relative to the repository root.

## PowerShell

Every script has comment-based help. Run `Get-Help .\<script>.ps1 -Full` for parameters, examples, required modules and permissions, and what the script writes. Exports default to a timestamped file in the current directory; run scripts from a working folder outside this repo.

Required modules are Microsoft-published (RSAT ActiveDirectory/GroupPolicy, ExchangeOnlineManagement, Microsoft.Graph). Scripts don't install modules; if one is missing, the script stops and tells you what to install.

Contributing: script standards, approved dependencies, security rules, and the commit workflow are in [AGENTS.md](AGENTS.md).

**Active Directory** — [PowerShell/Active Directory/](PowerShell/Active%20Directory/)
- Get-ADInventory.ps1: Collect AD domain inventory for `AD Full Name`, `AD Short Name`, `AD Servers`, `DNS Servers`, `DHCP Servers`, `AD Level`, `Primary Domain Controller`, `Global Catalog Server(s)`, `Domain Admins`, `Schema Master`, and `Read Only Domain Controllers`. Console output and JSON export are both minimal: hostnames only for server lists and `Display Name [username]` for domain admins. The script is read-only unless `-OutputPath` is used to export JSON. Use `-PassThru` to return the same minimal object and `-Interactive` to confirm DNS/DHCP server selections with `Out-GridView`. (Formerly `Collect-ADInventory.ps1`.)
- Get-DefaultDomainAdministratorUsageAudit.ps1: Audit RID 500 built-in domain administrator usage on the local DC by default, or across all DCs with `-AllDomainControllers`. Includes Security log activity plus DC scheduled task and service dependencies, exports a folder of CSV files (`-OutputPath`), and prints a disablement checklist.
- Protect-UnprotectedOrganizationalUnits.ps1: List OUs that are not protected from accidental deletion, show their ADUC-style path, and optionally enable protection interactively or with `-AutoProtect`.
- Reset-ComputerTrustRelationship.ps1: Reset the machine account password against a specified Domain Controller. Requires elevated PowerShell and domain admin credentials. Optional `-Restart` switch; logs to `-LogPath` (default `%ProgramData%\TrustRepair.log`). Supports `-WhatIf`.

**DNS** — [PowerShell/DNS/](PowerShell/DNS/)
- Get-DomainEmailAuthenticationRecords.ps1: Check MX, DMARC, SPF, DKIM, BIMI, MTA-STS, and TLS-RPT records for one or more domains. `-Domains` is required (comma-delimited or array); PowerShell prompts for it if omitted. Use `-DkimSelectors` to override the default selectors (`selector1`, `selector2`, `google`). Outputs a summary table and detailed per-domain results to the console. Use `-CsvPath` to export full results to CSV.

**Group Policy** — [PowerShell/Group Policy/](PowerShell/Group%20Policy/)
- Get-GpoNetworkLocations.ps1: Parse GPO reports (XML) and extract drive mappings, folder redirections, and roaming profile settings, with each GPO's link count and enabled state. Use `-PassThru` to return objects (e.g. to pipe to `Export-Csv`).

Logon Scripts — [PowerShell/Group Policy/Logon Scripts/](PowerShell/Group%20Policy/Logon%20Scripts/)
- New-PseudoHomeFolder.ps1: Logon script (deployed via GPO, not run by a technician) that creates per-user folders on a file share and grants the user Full Control without breaking inheritance. **Set the share with `-RootPath` in the GPO "Script Parameters" field** (default placeholder: `\\Server-01\Home`).

**M365** — [PowerShell/M365/](PowerShell/M365/)
- Export-M365SuspiciousActivityAudit.ps1: Collect evidence for a suspected compromise (BEC) for a list of users: sign-ins (all / outside US / failures), mailbox forwarding, inbox rules, delegated permissions, unified audit log, and 10-day outbound message trace. Writes a multi-tab `.xlsx` workbook using a built-in writer (no ImportExcel). Requires ExchangeOnlineManagement and Microsoft.Graph.Authentication. Use `-UsersCsv` (required), `-DaysBack`, `-ClientName` (filename prefix, default `Audit`), and `-OutputPath`.
- Export-M365TeamsExternalDomainAudit.ps1: Search the unified audit log for Microsoft Teams records and export the external domains and addresses seen, one row per domain. Use `-Days` (default 30) and `-OutputPath`. (Formerly `Export-M365ExternalDomainAudit.ps1`.)
- Get-M365AdminRoleAssignments.ps1: List every Entra ID admin (directory) role that has assignments and, in a single grouped console report, the users assigned to each role (requires Microsoft.Graph modules; scopes `RoleManagement.Read.Directory`, `User.Read.All`, `Directory.Read.All`). Roles with no assignments are omitted; group/service-principal assignments are labelled by principal type. Each user and service principal includes an `AccountStatus` (Enabled/Disabled, highlighted red when disabled; groups show N/A) in the console, CSV, and grid output. Use `-IncludeEligible` to also include PIM eligible assignments, `-CsvPath` to export, and `-SkipGridView` to suppress the grid window.
- Get-M365MfaReport.ps1: Report MFA coverage for every member user from recent MFA sign-ins and Conditional Access policy targeting (users, groups, roles), with mailbox forwarding and license context. Use `-SignInLookbackDays` (default 30), `-OutputPath`, and `-SkipGridView`.

**Windows** — [PowerShell/Windows/](PowerShell/Windows/)
- Export-UserLogonLogoffAudit.ps1: Export a user's logon (4624), logoff (4634), and user-initiated logoff (4647) events from the Security log of one or more computers to CSV, including logon type, logon ID, source IP, and workstation. Use `-UserName` (required), `-StartDate`/`-EndDate` (default last 7 days), `-ComputerName`, `-OutputPath`, `-IncludeMessage`, and `-PassThru`. Requires elevation for the local log.
- Get-NetworkConfiguration.ps1: Enhanced ipconfig-style output including DNS, gateways, and optional JSON/CSV export. Supports `-InterfaceAlias`, `-IncludeIPv6`, `-AsJson`, `-AsCsv`, `-OutputPath`.
- Get-WindowsTimeStatus.ps1: Quick check for Windows time service/NTP configuration, scheduled sync tasks, and last run status. Use `-StaleDays` (default 7) to set the staleness threshold.

Notes
- Before running M365 scripts, make sure the account has the Graph scopes and Exchange roles listed in the script's `.NOTES`. The scripts connect and disconnect on their own.
