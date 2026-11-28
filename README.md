<div align="center">

<img src="assets/onboardpilot-banner.png" alt="OnboardPilot by Beyond Automation. From new hire to verified mailbox." width="1280" height="640" />

# OnboardPilot

![PowerShell 7.0+](https://img.shields.io/badge/PowerShell-7.0%2B-blue?style=flat-square&logo=powershell)
![Platform: Hybrid AD and Microsoft 365](https://img.shields.io/badge/Platform-Hybrid%20AD%20%2B%20M365-0078D4?style=flat-square&logo=microsoft)
![Version 1.0](https://img.shields.io/badge/Version-1.0-brightgreen?style=flat-square)
[![MIT License](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)](LICENSE)

**Guided new-hire provisioning for hybrid Active Directory and Microsoft 365.**

*By [Beyond Automation](https://beyondautomation.io)*

[Watch the demo](https://beyondautomation.io/journal/automate-employee-onboarding)

</div>

---

## The problem with manual onboarding

Every new hire triggers the same checklist. Create the AD account. Get the OU right. Add the right groups. Get them into the right distribution lists. Assign the license. Wait for sync. Confirm the mailbox. Miss one step and the new hire spends their first day without access.

There is also a timing problem in most provisioning workflows: scripts that trigger an Entra Cloud Sync and then immediately poll for the new account fail silently when the Graph API call is missing the right permission scopes. The sync trigger appears to run, logs no error, and the script falls back to waiting out the full sync interval — 5 to 10 minutes of dead time before the account appears.

**OnboardPilot fixes this by connecting to Microsoft Graph with the full scope set required for Cloud Sync triggering, so the sync fires immediately and the account appears in Entra ID in seconds, not minutes.**

---

## What it does

| Step | Action |
|------|--------|
| 1 | Collect new hire details interactively (name, title, department, site, manager, password) |
| 2 | Create a fully-configured Active Directory user account in the correct OU |
| 3 | Assign AD security groups by site tag |
| 4 | Assign Exchange Online distribution lists (EXO-native and AD-synced) by site and org-wide |
| 5 | Assign optional M365 application license groups |
| 6 | Trigger an Entra Cloud Sync cycle via Microsoft Graph API |
| 7 | Poll until the account appears in Entra ID |
| 8 | Pause for M365 license assignment, then poll until Exchange mailbox is provisioned |

Every run is logged to `C:\Scripts\Logs\OnboardPilot\` for a full audit trail.

---

## What is included

| File | Purpose |
|------|---------|
| `Invoke-OnboardPilot.ps1` | Main provisioning engine |

---

## Prerequisites

- Windows workstation (does **not** need to be domain-joined)
- PowerShell 7.0 or later
- RSAT: Active Directory Domain Services tools installed
- AD admin credentials with rights to create users and modify group memberships
- Exchange Online admin or equivalent role
- Microsoft Graph permissions: `User.Read.All`, `Directory.ReadWrite.All`, `Application.Read.All`, `Synchronization.ReadWrite.All`
- Microsoft Entra Cloud Sync (AADConnectProvisioningAgent) running on a domain controller

Required PowerShell modules are listed below and must be installed before running.

---

## Installation

### Step 1 — Install PowerShell 7

Download and install from [aka.ms/powershell](https://aka.ms/powershell) if not already present.

### Step 2 — Install RSAT Active Directory Tools

```powershell
Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0
```

### Step 3 — Install Required PowerShell Modules

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force
Install-Module Microsoft.Graph.Applications -Scope CurrentUser -Force
Install-Module Microsoft.Graph.Users -Scope CurrentUser -Force
Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force
```

### Step 4 — Download the Script

```powershell
Invoke-WebRequest -Uri "https://github.com/Beyond-Automation/OnboardPilot/releases/latest/download/Invoke-OnboardPilot.ps1" -OutFile "C:\Scripts\Invoke-OnboardPilot.ps1"
```

Or clone the repo:

```powershell
git clone https://github.com/Beyond-Automation/OnboardPilot.git
```

---

## Configuration

Open `Invoke-OnboardPilot.ps1` and update the **Configuration Block** near the top of the script. Every value you need to change is in one place:

```powershell
$TargetDC        = "YourDC.yourdomain.local"        # FQDN of your domain controller
$DomainFQDN      = "yourdomain.local"               # Your AD domain FQDN
$DomainNetBIOS   = "YOURDOMAIN"                     # NetBIOS domain name
$UPNSuffix       = "yourdomain.com"                 # UPN suffix for new accounts
$BaseOU          = "OU=Users,DC=yourdomain,DC=local" # Base OU for new users
$UseCloudSync    = $true                            # $true = Entra Cloud Sync, $false = AD Connect
```

### Site Configuration

The script uses a site tag system to assign OUs, groups, and distribution lists per location. Add an entry for each of your sites:

```powershell
$SiteConfig = @{
    "HQ" = @{
        OU         = "OU=Users,OU=HQ,DC=yourdomain,DC=local"
        GroupsOU   = "OU=Groups,OU=HQ,DC=yourdomain,DC=local"
        DLs        = @("dl-hq-allstaff@yourdomain.com")
    }
    "SITE2" = @{
        OU         = "OU=Users,OU=Site2,DC=yourdomain,DC=local"
        GroupsOU   = "OU=Groups,OU=Site2,DC=yourdomain,DC=local"
        DLs        = @("dl-site2-allstaff@yourdomain.com")
    }
}
```

### Org-Wide Distribution Lists

Add any distribution lists that every new hire should be added to regardless of site:

```powershell
$OrgWideDLs = @(
    "dl-company-allstaff@yourdomain.com",
    "dl-company-announcements@yourdomain.com"
)
```

---

## Supported workflows

### Hybrid user with Entra Cloud Sync

The full eight-step pipeline runs. Cloud Sync is triggered immediately via Graph API after the AD account is created. The script polls Entra ID until the account appears, then pauses for you to assign an M365 license before polling for the Exchange mailbox.

Set `$UseCloudSync = $true` in the configuration block.

### Hybrid user with AD Connect

The script triggers an AD Connect delta sync cycle instead of a Graph API call. Everything else runs identically.

Set `$UseCloudSync = $false` in the configuration block.

---

## Running the script

### Normal run (interactive)

```powershell
.\Invoke-OnboardPilot.ps1
```

The script will:
1. Check all prerequisites and connectivity
2. Connect to Exchange Online (browser login prompt)
3. Connect to Microsoft Graph (browser login prompt)
4. Walk you through new hire intake
5. Execute all provisioning steps with live status output
6. Pause for M365 license assignment, then continue
7. Confirm Entra ID account and Exchange mailbox are provisioned

### Dry run (no changes made)

```powershell
.\Invoke-OnboardPilot.ps1 -WhatIf
```

Runs the full intake and all lookups — reports exactly what would happen without writing anything to AD or M365.

### Environment check only

```powershell
.\Invoke-OnboardPilot.ps1 -PreflightOnly
```

Validates all prerequisites and connectivity without collecting any user data.

---

## Lab guide

This lab guide uses fictional users and a test domain. No production accounts are needed.

### What you need

- A Windows Server VM running Active Directory (domain controller)
- Microsoft Entra Cloud Sync configured and running on the DC
- An M365 trial tenant with Exchange Online
- A test admin account synced to Entra ID with Exchange Online and Graph admin rights
- RSAT installed on the machine where you run the script

### Test path — full hybrid provisioning

1. Confirm Entra Cloud Sync is running on the DC (`Get-Service AADConnectProvisioningAgent`).
2. Run `Invoke-OnboardPilot.ps1` and complete the intake for a fictional new hire.
3. Verify results:
   - AD user account created in the correct OU (`Get-ADUser -Identity <sam>`)
   - AD security groups assigned (`Get-ADPrincipalGroupMembership -Identity <sam>`)
   - EXO distribution lists assigned (`Get-DistributionGroupMember -Identity <dl>`)
   - Account appears in Entra ID (M365 Admin > Users > Active Users)
   - Exchange mailbox provisioned (`Get-Mailbox -Identity <email>`)
4. Assign an M365 license when the script pauses and prompts you to do so.
5. Confirm the mailbox poll completes successfully.

**Expected result:** All steps complete with green status. The new hire account is fully provisioned end-to-end in under 5 minutes.

---

## How to verify a run

The script outputs color-coded live status during execution:

- **Green** -- Completed successfully
- **Yellow** -- Warning or skipped step
- **Red** -- Failed (review the log for the error)

Every run writes a log to:

```
C:\Scripts\Logs\OnboardPilot\OnboardPilot-YYYYMMDD-HHMMSS.log
```

Review this file to confirm what ran and catch any step-level errors.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Get-MgServicePrincipal` not recognized | Run `Install-Module Microsoft.Graph.Applications -Scope CurrentUser -Force` |
| Cloud Sync trigger fails silently | Disconnect and reconnect Graph: `Disconnect-MgGraph`, then rerun the script |
| Entra poll times out | Check that AADConnectProvisioningAgent is running on the DC |
| EXO session fails | Ensure the account has Exchange Administrator or Global Admin role |
| AD user creation fails | Verify the DC is reachable and credentials have write access to the target OU |
| Script won't run | Check execution policy: `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser` |

---

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for how to report issues, suggest changes, and submit pull requests.

The lab guide above is designed so you can contribute without a production environment. If you run a test path and get a result that differs from what this README describes, that is worth reporting.

---

## About

Built by [Randall Lewis](https://beyondautomation.io), Senior Infrastructure Solutions Engineer.  
Part of the [Beyond Automation](https://beyondautomation.io) open-source toolkit for Windows IT infrastructure.

MIT License -- see [LICENSE](LICENSE).
