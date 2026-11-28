# OnboardPilot

**Automated new-hire provisioning for hybrid Active Directory + Microsoft 365 environments.**  
Built by [Beyond Automation](https://beyondautomation.io) — because manual onboarding is expensive and error-prone.

---

## What It Does

OnboardPilot runs a guided, interactive provisioning workflow that:

- Creates a fully-configured Active Directory user account
- Places the account in the correct OU based on site
- Assigns AD security groups by site tag
- Assigns Exchange Online distribution lists (EXO-native and AD-synced) by site and org-wide
- Assigns optional M365 application license groups
- Triggers an Entra Cloud Sync cycle via Microsoft Graph API
- Polls until the account appears in Entra ID
- Polls until the Exchange Online mailbox is provisioned
- Logs every action to a local audit file
- Supports `-WhatIf` (dry run) and `-PreflightOnly` (environment checks only)

> **Environment:** Designed for organizations using **Microsoft Entra Cloud Sync** (not AD Connect).  
> The script does **not** require the workstation to be domain-joined.

---

## Requirements

### Workstation Running the Script
| Requirement | Notes |
|---|---|
| PowerShell 7.0+ | Download from [aka.ms/powershell](https://aka.ms/powershell) |
| RSAT – Active Directory Tools | Required for AD cmdlets |
| Microsoft.Graph.Authentication | Installed with the Graph SDK |
| Microsoft.Graph.Applications | Required for Cloud Sync trigger |
| Microsoft.Graph.Users | Required for Entra ID polling |
| ExchangeOnlineManagement | Required for EXO distribution lists and mailbox polling |

### Environment
| Requirement | Notes |
|---|---|
| Active Directory domain | On-premises AD with standard OU structure |
| Microsoft Entra Cloud Sync | AADConnectProvisioningAgent running on a DC |
| Microsoft 365 tenant | Exchange Online enabled |
| Admin account with AD write access | Used to create users and assign groups |
| Account with Exchange Online admin rights | Used for EXO session |
| Account with Graph API permissions | Needs `User.Read.All`, `Directory.ReadWrite.All`, `Application.Read.All`, `Synchronization.ReadWrite.All` |

---

## Installation

### Step 1 — Install PowerShell 7

Download and install from [aka.ms/powershell](https://aka.ms/powershell) if not already present.

### Step 2 — Install RSAT Active Directory Tools

```powershell
Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0
```

### Step 3 — Install Required PowerShell Modules

Open PowerShell 7 and run:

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
# ==============================================================================
# CONFIGURATION — update these values for your environment
# ==============================================================================

$TargetDC        = "YourDC.yourdomain.local"   # FQDN of your domain controller
$DomainFQDN      = "yourdomain.local"           # Your AD domain FQDN
$DomainNetBIOS   = "YOURDOMAIN"                 # NetBIOS domain name
$UPNSuffix       = "yourdomain.com"             # UPN suffix for new accounts
$BaseOU          = "OU=Users,DC=yourdomain,DC=local"  # Base OU for new users
$UseCloudSync    = $true                        # $true = Entra Cloud Sync
                                                # $false = AD Connect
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

Add any distribution lists that all users should be added to regardless of site:

```powershell
$OrgWideDLs = @(
    "dl-company-allstaff@yourdomain.com",
    "dl-company-announcements@yourdomain.com"
)
```

---

## Running the Script

### Normal Run (Interactive)

```powershell
.\Invoke-OnboardPilot.ps1
```

The script will:
1. Check all prerequisites
2. Connect to Exchange Online (browser login prompt)
3. Connect to Microsoft Graph (browser login prompt)
4. Walk you through new hire intake (name, title, department, site, manager, etc.)
5. Execute all provisioning steps with live status output
6. Pause for you to assign an M365 license, then continue
7. Poll until Entra ID account and Exchange mailbox are confirmed

### Dry Run (No Changes Made)

```powershell
.\Invoke-OnboardPilot.ps1 -WhatIf
```

Runs the full intake and all lookups — reports exactly what would happen without writing anything to AD or M365.

### Environment Check Only

```powershell
.\Invoke-OnboardPilot.ps1 -PreflightOnly
```

Validates all prerequisites and connectivity without collecting any user data.

---

## Audit Logging

Every run creates a timestamped log file at:

```
C:\Scripts\Logs\OnboardPilot\OnboardPilot-YYYYMMDD-HHMMSS.log
```

The log captures every action taken, every group assigned, sync status, and any errors — giving you a full audit trail for each provisioning event.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Get-MgServicePrincipal` not recognized | Run `Install-Module Microsoft.Graph.Applications -Scope CurrentUser -Force` |
| Cloud Sync trigger fails silently | Disconnect and reconnect Graph to pick up new scopes: `Disconnect-MgGraph` then rerun the script |
| Entra poll times out (10 min) | Check that AADConnectProvisioningAgent is running on the DC |
| EXO session fails | Ensure the account has Exchange Administrator or Global Admin role |
| AD user creation fails | Verify the `-Server` target DC is reachable and credentials have write access to the target OU |
| Script won't run | Check PowerShell execution policy: `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser` |

---

## License

MIT License — free to use, modify, and distribute.  
Built by [Beyond Automation](https://beyondautomation.io)
