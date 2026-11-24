# OnboardPilot

**Interactive new hire provisioning for hybrid AD + Microsoft 365 environments.**

OnboardPilot is a PowerShell 7 script that walks a technician through creating
a fully-attributed Active Directory account, assigning security groups, triggering
Entra ID sync, assigning an M365 license, and verifying mailbox provisioning —
all in a single guided session with a full audit log.

---

## Requirements

| Requirement | Notes |
|---|---|
| PowerShell 7.0+ | [Download](https://aka.ms/powershell) |
| RSAT (AD module) | `Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0` |
| ExchangeOnlineManagement | `Install-Module ExchangeOnlineManagement` |
| Microsoft.Graph | `Install-Module Microsoft.Graph` |
| AD credentials | Account with rights to create users and add group members |
| EXO connection | `Connect-ExchangeOnline` prior to run (or preflight will warn) |
| Graph connection | `Connect-MgGraph -Scopes "User.Read.All","Directory.ReadWrite.All"` prior to run |
| Network access to DC | WinRM not required; AD module uses explicit `-Server` and `-Credential` |

The machine running the script **does not need to be domain-joined**.

---

## Quick Start

```powershell
# 1. Connect to Exchange Online and Microsoft Graph (required for cloud steps)
Connect-ExchangeOnline
Connect-MgGraph -Scopes "User.Read.All","Directory.ReadWrite.All"

# 2. Run preflight only (read-only environment check)
.\Invoke-OnboardPilot.ps1 -PreflightOnly

# 3. Dry-run (collect all inputs, report what WOULD happen, write nothing)
.\Invoke-OnboardPilot.ps1 -WhatIf

# 4. Live run
.\Invoke-OnboardPilot.ps1
```

---

## Repository Layout

```
OnboardPilot/
  Invoke-OnboardPilot.ps1   # Main script
  README.md                 # This file
  config/
    ba-lab.ps1              # Beyond Automation lab reference config (offboardpilot.test)
  docs/
  tests/
```

---

## Configuration

All environment-specific values are in the `# CONFIGURATION` block at the top
of `Invoke-OnboardPilot.ps1`. To deploy to a new environment, update that block
only — the script body requires no edits.

| Variable | Required | Description |
|---|---|---|
| `$TargetDC` | Yes | Hostname or IP of domain controller |
| `$UPNSuffix` | Yes | UPN suffix, e.g. `contoso.com` |
| `$UseADConnect` | No | `$true` for AD Connect; `$false` for Entra Cloud Sync |
| `$ADConnectHost` | No | Host running ADSync module; defaults to `$TargetDC` |
| `$LogRoot` | Yes | Path for audit log files |
| `$Departments` | Yes | Array of valid department names |
| `$SiteOUMap` | Yes | Ordered hashtable: site name → Users OU DN |
| `$DefaultGroups` | No | Array of group DNs every new hire joins automatically |
| `$ADSyncedDLMap` | No | Hashtable: `"Org-Wide"` and per-site AD-synced DL entries |
| `$EXOSiteAttribute` | No | AD attribute used to tag EXO DLs by site (e.g. `CustomAttribute1`) |
| `$EXOHubSites` | No | Sites that see all tagged EXO DLs |
| `$CustomNotesLabel` | No | Label for the AD `info` field prompt; leave `""` to skip |

---

## Provisioning Workflow

1. **Preflight** — validates modules, DC reachability, OUs, Graph/EXO sessions
2. **New hire intake** — first name, last name, title, department, manager, site
3. **Username generation** — detects existing naming convention via pattern scoring; prompts to confirm or override
4. **Password** — collected as SecureString; never logged
5. **AD account creation** — full attribute set written to target OU
6. **AD group assignment** — optional default groups (auto-silent) + interactive selection from site Groups OU
7. **AD Connect sync** — fires delta sync via `Invoke-Command` if `UseADConnect = $true`; Cloud Sync agent restart if `$false`
8. **EXO distribution lists** — site-tagged and org-wide EXO DLs (if configured)
9. **AD-synced distribution lists** — on-prem AD groups that sync to EXO (if configured)
10. **Entra sync + M365 license + mailbox**:
    - Polls Entra ID until account appears (10-minute timeout)
    - Pauses for technician to assign M365 license in Admin Center
    - Polls Exchange Online via `Get-Mailbox` until mailbox is provisioned (5-minute timeout)

---

## Preflight Checks

1. ActiveDirectory PowerShell module present
2. ExchangeOnlineManagement module present
3. Configuration block populated (`$TargetDC`, `$UPNSuffix`, `$SiteOUMap`)
4. Log root directory writable
5. Target DC reachable via `Get-ADDomain`
6. Each site OU in `$SiteOUMap` exists in AD
7. Microsoft Graph context available
8. ADSync module present on AD Connect host (only when `$UseADConnect = $true`)
9. EXO session active (`TokenStatus -eq "Active"`)
10. Username conflict check (runs interactively at intake)

---

## Security Notes

- Credentials are collected interactively and never written to disk or logged.
- SecureString BSTR pointers are freed via `ZeroFreeBSTR` in `try/finally`.
- The audit log records every action taken, including WhatIf status.
- No hardcoded domain names, UPN suffixes, organizational values, or secrets.
- Do not commit environment-specific config files containing real DC names or domain data to public repositories.

---

## Bug Fixes (vs. common provisioning script patterns)

| Fix | Description |
|---|---|
| 1 | AD Connect sync fires via `Invoke-Command` on the AD Connect host, not the local machine |
| 2 | Entra poll and mailbox poll always run in Section 9; not gated on DL count or any condition |
| 3 | Mailbox ready check uses `Get-Mailbox` (confirms full provisioning), not `Get-User` |
| 4 | No Y/N mailbox confirmation prompt; replaced with programmatic polling loop |
| 5 | Username sanitization length calculated on post-replace string |
| 6 | BSTR pointer freed via `ZeroFreeBSTR` in `try/finally` |
| 7 | AD-synced DL lookup falls back to `Name` search if `mail` attribute absent |
| 8 | AD group search uses `SearchScope = OneLevel` on Groups OU |
| 9 | EXO session check uses `TokenStatus -eq "Active"` (not deprecated `IsEopSession`) |
| 10 | Removed erroneous pre-license mailbox poll from Section 6; mailbox can only provision after M365 license is assigned |

---

*Beyond Automation — beyondautomation.io*
