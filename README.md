# KeyStone Tools

This repository contains KeyStone Solutions internal tooling. The PowerShell utilities live under [PowerShell/](PowerShell/), grouped by topic. The summaries below list each script, what it's for, and its key parameters.

## PowerShell

Every script has comment-based help. Run `Get-Help .\<script>.ps1 -Full` for all parameters, examples, required modules and permissions, and what the script writes. Exports default to a timestamped file in the current directory; run scripts from a working folder outside this repo.

Required modules are Microsoft-published (RSAT ActiveDirectory/GroupPolicy, ExchangeOnlineManagement, Microsoft.Graph). Scripts don't install modules; if one is missing, the script stops and tells you what to install.

Contributing: script standards, approved dependencies, security rules, and the commit workflow are in [AGENTS.md](AGENTS.md).

**Active Directory** — [PowerShell/Active Directory/](PowerShell/Active%20Directory/)
- Get-ADInventory.ps1: Summarize the domain for documentation: functional level, domain controllers, FSMO roles, global catalogs, RODCs, DNS/DHCP servers, and Domain Admins. Read-only; `-OutputPath` exports JSON, `-PassThru` returns the object. (Formerly `Collect-ADInventory.ps1`.)
- Get-DefaultDomainAdministratorUsageAudit.ps1: Check whether the built-in RID 500 Administrator account is still used (logons, services, scheduled tasks) before disabling it. Local DC by default; `-AllDomainControllers`, `-IncludeForestDomains`, `-DaysBack`. Exports a folder of CSVs.
- Protect-UnprotectedOrganizationalUnits.ps1: Find OUs not protected from accidental deletion and optionally protect them. `-SearchBase`, `-AutoProtect`.
- Reset-ComputerTrustRelationship.ps1: Repair a broken domain trust by resetting the machine account password against a chosen DC. `-DomainController`, `-Domain`, `-Restart`; supports `-WhatIf`.

**DNS** — [PowerShell/DNS/](PowerShell/DNS/)
- Get-DomainEmailAuthenticationRecords.ps1: Check MX, SPF, DKIM, DMARC, BIMI, MTA-STS, and TLS-RPT records for one or more domains. `-Domains` (required), `-DkimSelectors`, `-CsvPath`.

**Group Policy** — [PowerShell/Group Policy/](PowerShell/Group%20Policy/)
- Get-GpoNetworkLocations.ps1: List drive mappings, folder redirection, and roaming profile paths across all GPOs, with link count and enabled state. `-PassThru` returns objects for export.

Logon Scripts — [PowerShell/Group Policy/Logon Scripts/](PowerShell/Group%20Policy/Logon%20Scripts/)
- New-PseudoHomeFolder.ps1: GPO logon script (not technician-run) that creates a per-user folder on a share and grants that user Full Control. **Set `-RootPath` in the GPO "Script Parameters" field.**

**M365** — [PowerShell/M365/](PowerShell/M365/)
- Export-M365SuspiciousActivityAudit.ps1: Gather evidence for a suspected compromise (BEC) into a multi-tab Excel workbook: sign-ins, forwarding, inbox rules, mailbox permissions, unified audit log, and 10-day message trace. `-UsersCsv` (required), `-DaysBack`, `-ClientName`, `-OutputPath`.
- Export-M365TeamsExternalDomainAudit.ps1: List the external domains and addresses seen in Teams audit activity. `-Days`, `-OutputPath`. (Formerly `Export-M365ExternalDomainAudit.ps1`.)
- Get-M365AdminRoleAssignments.ps1: Show every Entra ID admin role that has assignments and who holds it, with account status. `-IncludeEligible` (PIM), `-CsvPath`, `-SkipGridView`.
- Get-M365MfaReport.ps1: Report MFA coverage per user from recent MFA sign-ins and Conditional Access targeting. `-SignInLookbackDays`, `-OutputPath`, `-SkipGridView`.

**Windows** — [PowerShell/Windows/](PowerShell/Windows/)
- Export-UserLogonLogoffAudit.ps1: Export a user's logon and logoff events from the Security log of one or more computers to CSV. `-UserName` (required), `-StartDate`, `-EndDate`, `-ComputerName`, `-OutputPath`.
- Get-NetworkConfiguration.ps1: ipconfig-style view with DNS suffixes, search list, and DHCP details. `-InterfaceAlias`, `-IncludeIPv6`, `-AsJson`/`-AsCsv`, `-OutputPath`.
- Get-WindowsTimeStatus.ps1: Quick check of NTP configuration, the W32Time service, and time sync task health. `-StaleDays`.

Notes
- Before running M365 scripts, make sure the account has the Graph scopes and Exchange roles listed in the script's `.NOTES`. The scripts connect and disconnect on their own.
