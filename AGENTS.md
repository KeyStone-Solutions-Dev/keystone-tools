# AGENTS.md

Instructions for AI coding agents working in this repository. Human-facing usage docs live in [README.md](README.md); this file covers how to work on the code.

## What this repo is

KeyStone Solutions' MSP technician toolkit: standalone PowerShell scripts that techs copy to, or run against, client environments for Active Directory, Group Policy, Microsoft 365 / Entra ID, Windows, and DNS work. Scripts are run by hand or from an RMM tool, one at a time. There is no build, no shared module, and no test suite.

Each script must stay **self-contained**. Techs copy single files to client machines, so a script must not dot-source or import anything else from this repo. Duplicate a small helper instead of sharing it.

### What belongs here

- Diagnostic, audit, inventory, hardening, and break-fix tools a technician runs.
- Deployables, such as GPO logon scripts, only under a clearly named subfolder (e.g. `Group Policy/Logon Scripts/`), parameterized rather than hard-coded.

### What does not belong here

- Bulk data-extraction or migration tools that need broad tenant permissions (e.g. `AllSites.FullControl`). `SharePoint-Download.ps1` was removed for this reason.
- Scripts tied to one client: hard-coded server names, tenant IDs, domains, or client names.
- Anything that needs an unapproved third-party module (see [Dependencies](#dependencies)).

## Layout

```
PowerShell/
  Active Directory/          AD domain/OU/account tools (ActiveDirectory module)
  DNS/                       Public DNS checks
  Group Policy/              GPO reporting (GroupPolicy module)
    Logon Scripts/           GPO-deployed scripts, not technician-run
  M365/                      Exchange Online, Entra ID, Graph, Teams
  Windows/                   Local or remote Windows host tools
```

Put a script in the folder for the **system it reads from or changes**, not the topic it relates to. For example, `Export-UserLogonLogoffAudit.ps1` reads a machine's own Security log, so it lives in `Windows/`, not `Active Directory/`.

## Script standards

Every script must meet all of these. Check them when adding or changing a script.

1. **Naming:** `Verb-Noun.ps1` with an approved verb (`Get-Verb`). Prefix the noun with `M365` for Microsoft 365 scripts (`Get-M365MfaReport`). The name must describe what the script actually does; for example, the Teams-only audit is `Export-M365TeamsExternalDomainAudit`.
2. **Comment-based help** at the top of the file, before `[CmdletBinding()]`, with:
   - `.SYNOPSIS`: one line.
   - `.DESCRIPTION`: what it does, how, and its limits.
   - `.PARAMETER`: one for **every** parameter.
   - `.EXAMPLE`: at least one; two or more when there are options worth showing.
   - `.NOTES`: exactly these two labelled lines:
     ```
     Requirements : modules, Graph scopes / Exchange roles / AD rights, elevation, OS
     Writes       : what it changes or creates, or "Nothing. Read-only."
     ```
3. **Parameters:** `[CmdletBinding()]` and a `param()` block. Use `ValidateRange`/`ValidateNotNullOrEmpty` where it makes sense. Use `[Parameter(Mandatory = $true)]` for required input.
4. **No interactive prompts.** No `Read-Host`, no "Press Enter to exit". Scripts must run unattended from an RMM. The only exception is a yes/no confirmation before a write, which must have a bypass switch (e.g. `-AutoProtect`) or use `SupportsShouldProcess`.
5. **Read-only by default.** Any write (AD changes, ACLs, files) must be stated in `.NOTES` and in the help text.
6. **Output files:** default to a timestamped file in the **current directory** (`Get-Location`), overridable with `-OutputPath`. Never write to `$PSScriptRoot`. When run from a clone, that is the repo, and client data could get committed.
7. **Error handling:** `$ErrorActionPreference = 'Stop'` in new scripts. Validate inputs early and `throw` with an actionable message.
8. **Connections:** M365 scripts connect inside the script and disconnect in a `finally` block (`Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue`, `Disconnect-MgGraph -ErrorAction SilentlyContinue`).
9. **Compatibility:** must parse and run on **Windows PowerShell 5.1 and PowerShell 7+**. Avoid 7-only syntax (`??`, `?.`, ternary, `-Parallel`) unless the script says it needs 7 in `.NOTES`.
10. **Avoid automatic variable names** such as `$Event`, `$Input`, `$Args`, `$Matches`, `$Error`, `$Host` and `$PSItem` for your own variables or parameters.

## Dependencies

**Approved modules** (Microsoft-published, already in use):

- `ActiveDirectory`, `GroupPolicy`, `DnsServer`, `DhcpServer` (RSAT)
- `ExchangeOnlineManagement`
- `Microsoft.Graph.*`

**Anything else needs written approval from Preston (CEO) before you use it.** That includes popular community modules such as `ImportExcel` and `PnP.PowerShell`, both of which were removed from this repo. If a task seems to need one, stop and flag it.

- Prefer built-in .NET. For example, `Export-M365SuspiciousActivityAudit.ps1` writes `.xlsx` with `System.IO.Compression` instead of ImportExcel. Copy that pattern, don't add a module.
- **Never call `Install-Module`** from a script. Check with `Get-Module -ListAvailable`, and if the module is missing, `throw` a message telling the tech what to install.

## Security and SOC 2

KeyStone maintains SOC 2 Type 2. Treat every script as something an auditor may read.

- **No secrets or client identifiers in code:** no passwords, tokens, client secrets, tenant IDs, real client domains, or client server names. Use `contoso.com`, `\\Server-01\Share` and similar placeholders in examples.
- **Least privilege:** request only the Graph scopes and roles the script needs, and list them in `.NOTES`.
- **Never commit output.** `PowerShell/.gitignore` ignores script exports (`*.csv`, `*.xlsx`, `*.xls`, `*.json`, `*.evtx`, `*.zip`). The root `.gitignore` covers secrets, certificates, `.env` files, and OS/editor noise repo-wide. If you need a sample file, name it `*.example.csv` / `*.sample.json`. Do not weaken these rules.
- **Credentials:** prompt with `Get-Credential` or use interactive module sign-in. Never accept passwords as plain-string parameters.
- **Write operations** must log what they changed (see `Reset-ComputerTrustRelationship.ps1`, which logs to `-LogPath`) or require explicit confirmation.

## Validating changes

There is no CI. Before committing, run these from the repo root.

**Parse check on both PowerShell versions:**

```powershell
$check = {
  Get-ChildItem .\PowerShell -Recurse -Filter *.ps1 | ForEach-Object {
    $e = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($_.FullName, [ref]$null, [ref]$e)
    if ($e) { $e | ForEach-Object { "FAIL $($_.Extent.File):$($_.Extent.StartLineNumber) $($_.Message)" } }
  }
}
pwsh -NoProfile -Command $check
powershell -NoProfile -Command $check
```

**Help check:** `Get-Help .\PowerShell\<Folder>\<Script>.ps1 -Full` must show a synopsis, a description for every parameter, examples, and notes.

**Smoke test:** run the script locally where it is safe (`Windows/`, `DNS/`), from a temp directory so output doesn't land in the repo. AD, GPO and M365 scripts can't be run here. Say so in your summary instead of implying they were tested.

## Documentation

When you add, remove, rename, or change the parameters of a script, update [README.md](README.md) **in the same series of commits**. The README lists every script by folder with a short description and its main parameters. Keep this file (`AGENTS.md`) up to date when conventions change.

## Git workflow

- **Commit as you go.** Commit after each logical unit of work (a removal, a reorganization, a fix, a docs update) rather than one large commit at the end. Each commit should leave the scripts parseable.
- **Branching:** for multi-commit work, branch off `main`, then fast-forward merge into `main` and delete the branch. Pull requests are **not** required. Only push or merge when the user asks.
- **Renames and moves:** use `git mv` so history follows the file.
- **Commit messages:** imperative subject line, 72 characters or fewer (e.g. `Fix Export-UserLogonLogoffAudit event parsing`). Then a blank line and a bulleted body explaining what changed and why.
- **Always add a co-author trailer.** Every commit made by or with an AI agent must end with a `Co-Authored-By` trailer that names the agent and model, after a blank line. For example:

  ```
  Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
  ```

  Use the trailer that matches the agent actually doing the work.
- **Line endings:** the repo stores LF and `core.autocrlf` is on for Windows clones. Ignore the "LF will be replaced by CRLF" warnings, and don't mass-convert line endings.
