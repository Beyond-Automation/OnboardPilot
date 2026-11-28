# ==============================================================================
# Written by Randall Lewis, Senior Infrastructure Solutions Engineer
# Script Name: Invoke-OnboardPilot.ps1
# Purpose: Interactive new hire provisioning for hybrid AD + Microsoft 365
#          environments. Creates an Active Directory account with a full
#          attribute set, assigns AD security groups, Exchange Online
#          distribution lists (EXO-native by site tag and org-wide), AD-synced
#          distribution lists (on-prem AD groups), optional application license
#          groups, and an optional custom Notes field value. Runs from any
#          Windows machine with RSAT installed -- AD operations use explicit
#          credentials and an explicit -Server target so the host need not be
#          domain-joined. EXO is connected via interactive browser login.
#          All provisioning actions are logged to a local audit file.
#
#          Supports -WhatIf (dry-run: collect all inputs, perform all lookups,
#          report what WOULD happen without writing anything) and -PreflightOnly
#          (read-only environment checks before any intake begins).
#
# Date: 2026-11-22
#
# FIXES PRESENT IN THIS VERSION (inherited from production reference):
#   Fix 1 - ADSync fires via Invoke-Command on $ADConnectHost/$TargetDC,
#            not on the local machine running the script
#   Fix 2 - Entra poll and mailbox poll always run in Section 9; not
#            gated on DL count or any other condition
#   Fix 3 - Mailbox poll uses Get-Mailbox (confirms full provisioning),
#            not Get-User (which appears before mailbox is ready)
#   Fix 4 - Replaced Y/N mailbox-confirm prompt with programmatic
#            Get-Mailbox polling loop with configurable timeout
#   Fix 5 - Username sanitization length calculated on the post-replace
#            string, not the raw user input (prevents truncation errors)
#   Fix 6 - SecureString BSTR pointer freed via ZeroFreeBSTR in
#            try/finally block to prevent memory leak
#   Fix 7 - AD-synced DL group lookup falls back to Name search when
#            the mail attribute is absent on the AD object
#   Fix 8 - AD security group search targets the derived Groups OU with
#            SearchScope OneLevel to prevent cross-site group contamination
#   Fix 9 - EXO session check uses TokenStatus eq 'Active' (not the
#            deprecated IsEopSession property)
#  Fix 10 - Removed erroneous pre-license mailbox poll from Section 6;
#            mailbox can only provision after M365 license is assigned,
#            so the poll belongs exclusively in Section 9
#  Fix 11 - Replaced WinRM-based AADConnectProvisioningAgent restart with
#            a Microsoft Graph API sync trigger; eliminates TrustedHosts
#            and domain-join requirements for the Cloud Sync kick
#  Fix 12 - Added explicit Import-Module Microsoft.Graph.Applications before
#            the Cloud Sync Graph API block; Get-MgServicePrincipal and the
#            synchronization job cmdlets require this sub-module and it is
#            not auto-loaded by Connect-MgGraph alone
#  Fix 13 - Added Application.Read.All and Synchronization.ReadWrite.All to
#            the Connect-MgGraph scope list; without these scopes the Cloud
#            Sync trigger cmdlets fail with an authentication error even
#            though a Graph session is active
# ==============================================================================

#Requires -Version 7.0

[CmdletBinding(SupportsShouldProcess)]
param(
    [switch]$PreflightOnly
)

# ==============================================================================
# CONFIGURATION
# ==============================================================================

$TargetDC      = "OffboardPilot-DC01"
$UPNSuffix     = "beyondautomation.io"
$UseADConnect  = $false
$ADConnectHost = ""
$LogRoot       = "C:\Scripts\Logs\OnboardPilot"

$Departments = @(
    "Engineering"
    "Finance"
    "Human Resources"
    "Information Technology"
    "Marketing"
    "Operations"
    "Sales"
)

$SiteOUMap = [ordered]@{
    "Lab HQ" = "OU=DemoUsers,DC=offboardpilot,DC=test"
}

$ADSyncedDLMap = @{
    "Org-Wide" = @(
        # [PSCustomObject]@{ DisplayName = "All Staff"; PrimarySmtpAddress = "allstaff@yourdomain.com" }
    )
}

$EXOSiteAttribute = "CustomAttribute1"
$EXOHubSites      = @()
$CustomNotesLabel = ""

# --- Default groups (optional) ---
# Full Distinguished Names of AD groups every new hire joins automatically.
# Populated silently before the interactive group-selection menu.
# Leave empty (@()) to skip automatic group assignment entirely.
# Example: @("CN=All-Staff,OU=Groups,DC=contoso,DC=com")
$DefaultGroups = @()

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("Info","Success","Warn","Error","Header")]
        [string]$Level = "Info"
    )
    $ts = Get-Date -Format "HH:mm:ss"
    switch ($Level) {
        "Header"  { $consoleMsg = "`n$Message";             $color = "Cyan"   }
        "Success" { $consoleMsg = "  [OK]  $Message";       $color = "Green"  }
        "Warn"    { $consoleMsg = "  [!!]  $Message";       $color = "Yellow" }
        "Error"   { $consoleMsg = "  [ERR] $Message";       $color = "Red"    }
        default   { $consoleMsg = "  [-]   [$ts] $Message"; $color = "Gray"   }
    }
    Write-Host $consoleMsg -ForegroundColor $color
    if ($script:LogFile) {
        [System.IO.File]::AppendAllText($script:LogFile, "[$ts] [$Level] $Message`r`n", [System.Text.Encoding]::UTF8)
    }
}

function Write-LogRaw {
    param([string]$Message, [string]$Color = "White")
    Write-Host $Message -ForegroundColor $Color
    if ($script:LogFile) {
        [System.IO.File]::AppendAllText($script:LogFile, "$Message`r`n", [System.Text.Encoding]::UTF8)
    }
}

function Write-Divider {
    param([string]$Color = "Cyan")
    $line = "================================================================="
    Write-Host $line -ForegroundColor $Color
    if ($script:LogFile) {
        [System.IO.File]::AppendAllText($script:LogFile, "$line`r`n", [System.Text.Encoding]::UTF8)
    }
}

function Confirm-Action {
    param([string]$Prompt)
    $response = Read-Host "`n$Prompt [Y/N]"
    if ($script:LogFile) {
        [System.IO.File]::AppendAllText($script:LogFile, "[$(Get-Date -Format 'HH:mm:ss')] [PROMPT] $Prompt => $($response.Trim().ToUpper())`r`n", [System.Text.Encoding]::UTF8)
    }
    return ($response.Trim() -eq "Y" -or $response.Trim() -eq "y")
}

function Get-ADAdminCredential {
    Write-Host ""
    Write-Host "  Enter your AD admin credentials:" -ForegroundColor Yellow
    $adUsername = Read-Host "  AD Username (DOMAIN\user or user@domain.com)"
    $adPassword = Read-Host "  AD Password" -AsSecureString
    if ($script:LogFile) {
        [System.IO.File]::AppendAllText($script:LogFile, "[$(Get-Date -Format 'HH:mm:ss')] [Info] AD credentials entered for: $adUsername`r`n", [System.Text.Encoding]::UTF8)
    }
    return New-Object System.Management.Automation.PSCredential($adUsername, $adPassword)
}

function Get-RequiredInput {
    param([string]$Prompt)
    do {
        $value = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($value)) { Write-Host "  This field is required." -ForegroundColor Red }
    } while ([string]::IsNullOrWhiteSpace($value))
    return $value.Trim()
}

function Get-OptionalInput {
    param([string]$Prompt)
    $value = Read-Host "$Prompt (press Enter to skip)"
    return $value.Trim()
}

function Get-MenuSelection {
    param(
        [string]$Prompt,
        [array]$Options,
        [bool]$AllowMultiple = $false
    )
    Write-Host ""
    Write-Host $Prompt -ForegroundColor Cyan
    Write-Host ("-" * 50)
    for ($i = 0; $i -lt $Options.Count; $i++) {
        Write-Host "  [$($i + 1)] $($Options[$i])"
    }
    Write-Host ""

    if ($AllowMultiple) {
        do {
            $userInput = Read-Host "Enter numbers separated by commas (or press Enter to skip)"
            if ([string]::IsNullOrWhiteSpace($userInput)) { return @() }
            $selections = $userInput -split "," | ForEach-Object { $_.Trim() }
            $valid = $true; $selected = @()
            foreach ($sel in $selections) {
                if ($sel -match "^\d+$" -and [int]$sel -ge 1 -and [int]$sel -le $Options.Count) {
                    $selected += $Options[[int]$sel - 1]
                } else {
                    Write-Host "  Invalid selection: $sel" -ForegroundColor Red
                    $valid = $false; break
                }
            }
        } while (-not $valid)
        return $selected
    } else {
        do {
            $userInput = Read-Host "Enter number"
            if ($userInput -match "^\d+$" -and [int]$userInput -ge 1 -and [int]$userInput -le $Options.Count) {
                return $Options[[int]$userInput - 1]
            }
            Write-Host "  Invalid -- enter a number between 1 and $($Options.Count)" -ForegroundColor Red
        } while ($true)
    }
}

function Detect-UsernamePattern {
    param(
        [string]$FirstName,
        [string]$LastName,
        [string]$TargetOU,
        [System.Management.Automation.PSCredential]$Credential
    )

    $searchParams = @{
        SearchBase   = $TargetOU
        SearchScope  = "OneLevel"
        Filter       = "objectClass -eq 'user'"
        Properties   = "SamAccountName","GivenName","Surname"
        Server       = $TargetDC
        Credential   = $Credential
        ErrorAction  = "Stop"
    }

    $scores = @{
        "firstlast"  = 0
        "flast"      = 0
        "first.last" = 0
        "f.last"     = 0
        "lastf"      = 0
    }

    try {
        $existingUsers = Get-ADUser @searchParams |
            Where-Object { $_.GivenName -and $_.Surname }

        foreach ($user in $existingUsers) {
            $fn = ($user.GivenName -replace "[^a-zA-Z]", "").ToLower()
            $ln = ($user.Surname   -replace "[^a-zA-Z]", "").ToLower()
            if (-not $fn -or -not $ln) { continue }

            $candidates = @{
                "firstlast"  = "$fn$ln"
                "flast"      = "$($fn[0])$ln"
                "first.last" = "$fn.$ln"
                "f.last"     = "$($fn[0]).$ln"
                "lastf"      = "$ln$($fn[0])"
            }

            foreach ($pattern in $candidates.Keys) {
                if ($user.SamAccountName -eq $candidates[$pattern]) {
                    $scores[$pattern]++
                }
            }
        }

        $winner = ($scores.GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 1).Key

        $fn = $FirstName.ToLower()
        $ln = $LastName.ToLower()
        $suggested = switch ($winner) {
            "firstlast"  { "$fn$ln" }
            "flast"      { "$($fn[0])$ln" }
            "first.last" { "$fn.$ln" }
            "f.last"     { "$($fn[0]).$ln" }
            "lastf"      { "$ln$($fn[0])" }
            default      { "$fn$ln" }
        }

        Write-Log "Pattern scores: $(($scores.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ')" -Level Info
        return $suggested

    } catch {
        Write-Log "Pattern detection failed — defaulting to firstlast: $_" -Level Warn
        return "$($FirstName.ToLower())$($LastName.ToLower())"
    }
}

function Get-EXODistributionLists {
    param([string]$SiteTag)
    $dlList = @()
    if ($EXOSiteAttribute -and $SiteTag) {
        $tagged = Get-DistributionGroup -ResultSize Unlimited -ErrorAction SilentlyContinue |
            Where-Object { $_.CustomAttribute1 -eq $SiteTag }
        $dlList += $tagged
    }
    return $dlList
}

function Show-DLChecklist {
    param(
        [string]$Prompt,
        [array]$Items
    )
    if ($Items.Count -eq 0) { return @() }

    Write-Host ""
    Write-Host $Prompt -ForegroundColor Cyan
    Write-Host ("-" * 50)

    for ($i = 0; $i -lt $Items.Count; $i++) {
        $displayName = if ($Items[$i] -is [string]) { $Items[$i] } else { $Items[$i].DisplayName }
        Write-Host "  [$($i+1)] $displayName"
    }
    Write-Host "  [A] Add all"
    Write-Host "  [S] Skip all"
    Write-Host ""

    do {
        $input = Read-Host "Selection (numbers comma-separated, A, or S)"
        $input = $input.Trim().ToUpper()

        if ($input -eq "S") { return @() }
        if ($input -eq "A") { return $Items }

        $selections = $input -split "," | ForEach-Object { $_.Trim() }
        $valid = $true; $selected = @()
        foreach ($sel in $selections) {
            if ($sel -match "^\d+$" -and [int]$sel -ge 1 -and [int]$sel -le $Items.Count) {
                $selected += $Items[[int]$sel - 1]
            } else {
                Write-Host "  Invalid: $sel" -ForegroundColor Red
                $valid = $false; break
            }
        }
    } while (-not $valid)

    return $selected
}

function Get-ADSyncedDLsForSite {
    param(
        [string]$SiteName,
        [System.Management.Automation.PSCredential]$Credential
    )
    $dlEntries = @()
    if ($ADSyncedDLMap.ContainsKey("Org-Wide")) { $dlEntries += $ADSyncedDLMap["Org-Wide"] }
    if ($ADSyncedDLMap.ContainsKey($SiteName))  { $dlEntries += $ADSyncedDLMap[$SiteName] }
    return $dlEntries
}

function Invoke-OnboardPilotPreflight {
    param([System.Management.Automation.PSCredential]$Credential)

    Write-Divider
    Write-Log "PREFLIGHT CHECKS" -Level Header
    Write-Divider

    $allPassed = $true

    # 1 — AD module present
    if (Get-Module -ListAvailable -Name ActiveDirectory) {
        Write-Log "AD PowerShell module available" -Level Success
    } else {
        Write-Log "ActiveDirectory module not found (install RSAT or run on a domain host)" -Level Error
        $allPassed = $false
    }

    # 2 — EXO module present
    if (Get-Module -ListAvailable -Name ExchangeOnlineManagement) {
        Write-Log "ExchangeOnlineManagement module available" -Level Success
    } else {
        Write-Log "ExchangeOnlineManagement module not found (Install-Module ExchangeOnlineManagement)" -Level Error
        $allPassed = $false
    }

    # 3 — Config completeness
    $configOk = $true
    if ([string]::IsNullOrWhiteSpace($TargetDC))  { Write-Log "Config: \$TargetDC is not set"  -Level Error; $configOk = $false }
    if ([string]::IsNullOrWhiteSpace($UPNSuffix)) { Write-Log "Config: \$UPNSuffix is not set" -Level Error; $configOk = $false }
    if ($SiteOUMap.Count -eq 0)                   { Write-Log "Config: \$SiteOUMap is empty"   -Level Error; $configOk = $false }
    if ($configOk) { Write-Log "Configuration block populated" -Level Success }
    else { $allPassed = $false }

    # 4 — Log root writable
    try {
        if (-not (Test-Path $LogRoot)) { New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null } # ShouldProcess-exempt: log dir must exist for WhatIf run to produce output
        $testFile = Join-Path $LogRoot "preflight-write-test.tmp"
        [IO.File]::WriteAllText($testFile, "ok")
        Remove-Item $testFile -Force
        Write-Log "Log root writable: $LogRoot" -Level Success
    } catch {
        Write-Log "Log root not writable: $LogRoot -- $_" -Level Error
        $allPassed = $false
    }

    # 5 — DC reachable
    try {
        $null = Get-ADDomain -Server $TargetDC -Credential $Credential -ErrorAction Stop
        Write-Log "DC reachable: $TargetDC" -Level Success
    } catch {
        Write-Log "Cannot reach DC '$TargetDC': $_" -Level Error
        $allPassed = $false
    }

    # 6 — Each site OU exists
    foreach ($site in $SiteOUMap.Keys) {
        $ouDN = $SiteOUMap[$site]
        try {
            $null = Get-ADOrganizationalUnit -Identity $ouDN -Server $TargetDC -Credential $Credential -ErrorAction Stop
            Write-Log "OU exists [$site]: $ouDN" -Level Success
        } catch {
            Write-Log "OU not found [$site]: $ouDN" -Level Error
            $allPassed = $false
        }
    }

    # 7 — Graph connectivity
    try {
        $null = Get-MgContext -ErrorAction Stop
        Write-Log "Microsoft Graph context available." -Level Success
    } catch {
        Write-Log "Microsoft Graph not connected — run Connect-MgGraph before launching OnboardPilot." -Level Error
        $allPassed = $false
    }

    # 8 — ADSync module on target host (only when UseADConnect = $true)
    if ($UseADConnect) {
        $syncHost = if ($ADConnectHost) { $ADConnectHost } else { $TargetDC }
        try {
            $hasSyncModule = Invoke-Command -ComputerName $syncHost -Credential $Credential -ScriptBlock {
                $null -ne (Get-Module -ListAvailable -Name ADSync)
            } -ErrorAction Stop
            if ($hasSyncModule) {
                Write-Log "ADSync module present on $syncHost" -Level Success
            } else {
                Write-Log "ADSync module NOT found on $syncHost -- AD Connect sync will fail" -Level Error
                $allPassed = $false
            }
        } catch {
            Write-Log "Cannot check ADSync on $syncHost`: $_" -Level Error
            $allPassed = $false
        }
    } else {
        Write-Log "ADSync check skipped (UseADConnect = false)" -Level Info
    }

    # 9 — EXO session active
    try {
        $exoSession = Get-ConnectionInformation -ErrorAction Stop |
            Where-Object { $_.TokenStatus -eq "Active" }
        if ($exoSession) {
            Write-Log "EXO session active (TokenStatus = Active)" -Level Success
        } else {
            Write-Log "No active EXO session -- connect via Connect-ExchangeOnline before running" -Level Warn
        }
    } catch {
        Write-Log "EXO session check failed: $_" -Level Warn
    }

    # 10 — Username conflict check (runs interactively at intake)
    Write-Log "Username conflict check: runs interactively at new-hire intake" -Level Info

    # 11 — Log write test (covered by check 4)
    Write-Log "Log write test: validated in check 4" -Level Info

    Write-Divider
    if ($allPassed) {
        Write-Log "All preflight checks passed. Environment is ready." -Level Success
    } else {
        Write-Log "One or more preflight checks FAILED. Resolve issues above before running live." -Level Error
    }
    Write-Divider

    return $allPassed
}


# ==============================================================================
# SCRIPT ENTRY POINT
# ==============================================================================

Clear-Host
Write-Divider
Write-LogRaw "         OnboardPilot -- New Hire Provisioning" "Cyan"
Write-LogRaw "         Beyond Automation" "Gray"
Write-Divider

# --- Log file setup ---
if (-not (Test-Path $LogRoot)) { New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null } # ShouldProcess-exempt: log dir required before any output, including WhatIf runs
$script:LogFile = Join-Path $LogRoot ("OnboardPilot-{0}.log" -f (Get-Date -Format "yyyyMMdd-HHmmss"))
$logHeader = @(
    "=" * 65
    "OnboardPilot Session Started: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    "WhatIf: $($WhatIfPreference.ToString())"
    "PreflightOnly: $($PreflightOnly.ToString())"
    "=" * 65
) -join "`r`n"
[System.IO.File]::WriteAllText($script:LogFile, "$logHeader`r`n", [System.Text.Encoding]::UTF8)
Write-Log "Log: $script:LogFile" -Level Info

# --- Ensure Exchange Online session is active ---
Write-Log "Checking Exchange Online session..." -Level Info
$exoSession = Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' }
if (-not $exoSession) {
    Write-Log "No active EXO session detected. Connecting to Exchange Online..." -Level Warn
    try {
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        Write-Log "Exchange Online connected." -Level Success
    } catch {
        Write-Log "Failed to connect to Exchange Online: $_" -Level Error
        Write-Log "EXO is required for mailbox provisioning polling. Exiting." -Level Error
        exit 1
    }
} else {
    Write-Log "Exchange Online session active." -Level Success
}

# --- Ensure Microsoft Graph session is active ---
Write-Log "Checking Microsoft Graph session..." -Level Info
$mgContext = Get-MgContext -ErrorAction SilentlyContinue
if (-not $mgContext) {
    Write-Log "No active Graph session detected. Connecting to Microsoft Graph..." -Level Warn
    try {
        Connect-MgGraph -Scopes "User.Read.All","Directory.ReadWrite.All","Application.Read.All","Synchronization.ReadWrite.All" -NoWelcome -ErrorAction Stop
        Write-Log "Microsoft Graph connected." -Level Success
    } catch {
        Write-Log "Failed to connect to Microsoft Graph: $_" -Level Error
        Write-Log "Graph is required for Entra sync polling. Exiting." -Level Error
        exit 1
    }
} else {
    Write-Log "Microsoft Graph session active (Account: $($mgContext.Account))." -Level Success
}

# --- Collect AD credentials ---
$ADCredential = Get-ADAdminCredential

# --- Preflight ---
$preflightPassed = Invoke-OnboardPilotPreflight -Credential $ADCredential

if ($PreflightOnly) {
    Write-Log "PreflightOnly mode -- exiting after checks." -Level Info
    exit 0
}

if (-not $preflightPassed) {
    if (-not (Confirm-Action "Preflight checks failed. Continue anyway?")) {
        Write-Log "Aborted by operator after failed preflight." -Level Warn
        exit 1
    }
    Write-Log "Operator chose to continue despite preflight failures." -Level Warn
}

if ($WhatIfPreference) {
    Write-LogRaw ""
    Write-LogRaw "  *** DRY-RUN MODE (-WhatIf) ***  No changes will be written." "Yellow"
    Write-LogRaw ""
}

# ==============================================================================
# SECTION 1 — NEW HIRE INTAKE
# ==============================================================================
Write-Divider
Write-Log "SECTION 1 — New Hire Information" -Level Header
Write-Divider

$FirstName  = Get-RequiredInput "  First Name"
$LastName   = Get-RequiredInput "  Last Name"
$Title      = Get-RequiredInput "  Job Title"
$Department = Get-MenuSelection "Select Department" $Departments
$ManagerDN  = ""

Write-Log "Manager lookup (optional)" -Level Info
$managerInput = Get-OptionalInput "  Manager SamAccountName"
if ($managerInput) {
    try {
        $mgr = Get-ADUser -Identity $managerInput -Server $TargetDC -Credential $ADCredential -ErrorAction Stop
        $ManagerDN = $mgr.DistinguishedName
        Write-Log "Manager resolved: $($mgr.Name)" -Level Success
    } catch {
        Write-Log "Manager '$managerInput' not found in AD -- field will be skipped." -Level Warn
    }
}

$SiteKeys     = @($SiteOUMap.Keys)
$SelectedSite = Get-MenuSelection "Select Site / Location" $SiteKeys
$TargetOU     = $SiteOUMap[$SelectedSite]

$CustomNotes = ""
if ($CustomNotesLabel) {
    $CustomNotes = Get-OptionalInput "  $CustomNotesLabel"
}

# ==============================================================================
# SECTION 2 — USERNAME GENERATION
# ==============================================================================
Write-Divider
Write-Log "SECTION 2 — Username" -Level Header
Write-Divider

$FirstClean = ($FirstName -replace "[^a-zA-Z]", "").ToLower()
$LastClean  = ($LastName  -replace "[^a-zA-Z]", "").ToLower()

$DetectedUsername = Detect-UsernamePattern -FirstName $FirstClean -LastName $LastClean `
    -TargetOU $TargetOU -Credential $ADCredential

Write-Log "Detected pattern suggests: $DetectedUsername" -Level Info
$confirmUser = Confirm-Action "Use '$DetectedUsername' as SamAccountName?"
if (-not $confirmUser) {
    $DetectedUsername = Get-RequiredInput "  Enter SamAccountName manually"
}

# Fix 5 — Length calculated on sanitized string
$SamAccountName = $DetectedUsername.Substring(0, [Math]::Min(20, $DetectedUsername.Length))
$UPN = "$SamAccountName@$UPNSuffix"

Write-Log "SamAccountName: $SamAccountName" -Level Info
Write-Log "UPN: $UPN" -Level Info

$existingUser = Get-ADUser -Filter { SamAccountName -eq $SamAccountName } `
    -Server $TargetDC -Credential $ADCredential -ErrorAction SilentlyContinue
if ($existingUser) {
    Write-Log "Account '$SamAccountName' already exists in AD." -Level Error
    if (-not (Confirm-Action "Account already exists. Continue with this SamAccountName?")) {
        Write-Log "Aborted -- duplicate SamAccountName." -Level Warn
        exit 1
    }
}

# ==============================================================================
# SECTION 3 — PASSWORD
# ==============================================================================
Write-Divider
Write-Log "SECTION 3 — Initial Password" -Level Header
Write-Divider

$SecurePassword = Read-Host "  Initial Password" -AsSecureString
Write-Log "Password collected (not logged)." -Level Info

# ==============================================================================
# SECTION 4 — CREATE AD ACCOUNT
# ==============================================================================
Write-Divider
Write-Log "SECTION 4 — Create AD Account" -Level Header
Write-Divider

$DisplayName = "$FirstName $LastName"

$newUserParams = @{
    SamAccountName        = $SamAccountName
    UserPrincipalName     = $UPN
    GivenName             = $FirstName
    Surname               = $LastName
    DisplayName           = $DisplayName
    Name                  = $DisplayName
    Title                 = $Title
    Department            = $Department
    Path                  = $TargetOU
    AccountPassword       = $SecurePassword
    ChangePasswordAtLogon = $true
    Enabled               = $true
    Server                = $TargetDC
    Credential            = $ADCredential
    ErrorAction           = "Stop"
}
if ($ManagerDN)   { $newUserParams["Manager"]          = $ManagerDN }
if ($CustomNotes) { $newUserParams["OtherAttributes"]  = @{ info = $CustomNotes } }

if ($PSCmdlet.ShouldProcess($DisplayName, "Create AD user '$SamAccountName' in $TargetOU")) {
    try {
        New-ADUser @newUserParams
        Write-Log "AD account created: $SamAccountName" -Level Success
    } catch {
        Write-Log "Failed to create AD account: $_" -Level Error
        exit 1
    }
} else {
    Write-Log "[WhatIf] Would create AD account: $SamAccountName ($UPN) in $TargetOU" -Level Warn
}

# Fix 6 — BSTR freed in try/finally
$bstr = $null
try {
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecurePassword)
} finally {
    if ($bstr) { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

# ==============================================================================
# SECTION 5 — AD GROUP ASSIGNMENTS
# ==============================================================================
Write-Divider
Write-Log "SECTION 5 — AD Security Group Assignments" -Level Header
Write-Divider

# Fix 8 — Derive Groups OU; OneLevel search prevents cross-site contamination
$ouParts    = $TargetOU -split ","
$domainPart = ($ouParts | Where-Object { $_ -match "^DC=" }) -join ","
$groupsOU   = "OU=Groups,$domainPart"

$groupSearchParams = @{
    SearchBase   = $groupsOU
    SearchScope  = "OneLevel"
    Filter       = "objectClass -eq 'group'"
    Properties   = "Name","DistinguishedName"
    Server       = $TargetDC
    Credential   = $ADCredential
    ErrorAction  = "SilentlyContinue"
}

# --- Auto-assign default groups (silent, no technician prompt) ---
# $DefaultGroups holds DNs configured by the admin — every new hire gets these.
if ($DefaultGroups.Count -gt 0) {
    Write-Log "Adding $SamAccountName to $($DefaultGroups.Count) default group(s)..." -Level Info
    foreach ($defaultDN in $DefaultGroups) {
        if ($PSCmdlet.ShouldProcess($SamAccountName, "Add to default group '$defaultDN'")) {
            try {
                Add-ADGroupMember -Identity $defaultDN -Members $SamAccountName `
                    -Server $TargetDC -Credential $ADCredential -ErrorAction Stop
                Write-Log "Auto-added to default group: $defaultDN" -Level Success
            } catch {
                Write-Log "Failed to add to default group '$defaultDN': $_" -Level Error
            }
        } else {
            Write-Log "[WhatIf] Would auto-add $SamAccountName to default group: $defaultDN" -Level Warn
        }
    }
} else {
    Write-Log "No default groups configured -- skipping auto-assignment." -Level Info
}

$availableGroups = @(Get-ADGroup @groupSearchParams | Sort-Object Name | Select-Object -ExpandProperty Name)

if ($availableGroups.Count -gt 0) {
    $selectedGroups = Get-MenuSelection "Select AD Security Groups to assign" $availableGroups -AllowMultiple $true
    foreach ($grpName in $selectedGroups) {
        if ($PSCmdlet.ShouldProcess($SamAccountName, "Add to AD group '$grpName'")) {
            try {
                Add-ADGroupMember -Identity $grpName -Members $SamAccountName `
                    -Server $TargetDC -Credential $ADCredential -ErrorAction Stop
                Write-Log "Added to group: $grpName" -Level Success
            } catch {
                Write-Log "Failed to add to group '$grpName': $_" -Level Error
            }
        } else {
            Write-Log "[WhatIf] Would add $SamAccountName to AD group: $grpName" -Level Warn
        }
    }
} else {
    Write-Log "No AD groups found in $groupsOU -- skipping group assignment." -Level Warn
}

# ==============================================================================
# SECTION 6 — AD CONNECT SYNC (optional)
# ==============================================================================
Write-Divider
Write-Log "SECTION 6 — AD Connect Delta Sync" -Level Header
Write-Divider

if ($UseADConnect) {
    # Fix 1 — Sync runs on ADConnect host via Invoke-Command
    $syncHost = if ($ADConnectHost) { $ADConnectHost } else { $TargetDC }

    if ($PSCmdlet.ShouldProcess($syncHost, "Invoke AD Connect delta sync")) {
        try {
            Invoke-Command -ComputerName $syncHost -Credential $ADCredential -ScriptBlock {
                Import-Module ADSync -ErrorAction Stop
                Start-ADSyncSyncCycle -PolicyType Delta -ErrorAction Stop
            } -ErrorAction Stop
            Write-Log "AD Connect delta sync triggered on $syncHost" -Level Success
        } catch {
            Write-Log "AD Connect sync failed on $syncHost`: $_" -Level Error
        }
    } else {
        Write-Log "[WhatIf] Would trigger AD Connect delta sync on: $syncHost" -Level Warn
    }
    # Entra poll, license assignment, and mailbox verification are handled in Section 9.
} else {
    Write-Log "AD Connect skipped (UseADConnect = false)." -Level Info
}

# ==============================================================================
# SECTION 7 — EXO DISTRIBUTION LISTS
# ==============================================================================
Write-Divider
Write-Log "SECTION 7 — Exchange Online Distribution List Assignment" -Level Header
Write-Divider

$exoDLs = Get-EXODistributionLists -SiteTag $SelectedSite
if ($exoDLs.Count -gt 0) {
    $chosenEXODLs = Show-DLChecklist "Select EXO Distribution Lists to join:" $exoDLs
    foreach ($dl in $chosenEXODLs) {
        if ($PSCmdlet.ShouldProcess($UPN, "Add to EXO DL '$($dl.DisplayName)'")) {
            try {
                Add-DistributionGroupMember -Identity $dl.PrimarySmtpAddress -Member $UPN -ErrorAction Stop
                Write-Log "Added to EXO DL: $($dl.DisplayName)" -Level Success
            } catch {
                Write-Log "Failed to add to EXO DL '$($dl.DisplayName)': $_" -Level Error
            }
        } else {
            Write-Log "[WhatIf] Would add $UPN to EXO DL: $($dl.DisplayName)" -Level Warn
        }
    }
} else {
    Write-Log "No EXO DLs configured for site '$SelectedSite' -- skipping." -Level Info
}

if ($EXOHubSites -contains $SelectedSite) {
    Write-Log "Hub site: all tagged EXO DLs already included above." -Level Info
}

# ==============================================================================
# SECTION 8 — AD-SYNCED DISTRIBUTION LISTS
# ==============================================================================
Write-Divider
Write-Log "SECTION 8 — AD-Synced Distribution List Assignment" -Level Header
Write-Divider

$adSyncedDLs = Get-ADSyncedDLsForSite -SiteName $SelectedSite -Credential $ADCredential
if ($adSyncedDLs.Count -gt 0) {
    $chosenSyncedDLs = Show-DLChecklist "Select AD-synced Distribution Lists to join:" $adSyncedDLs
    foreach ($dl in $chosenSyncedDLs) {
        # Fix 7 — Fallback to Name search if mail attribute absent
        $adGroupParams = @{
            Server      = $TargetDC
            Credential  = $ADCredential
            ErrorAction = "Stop"
        }
        try {
            $adGroup = Get-ADGroup -Filter { mail -eq $dl.PrimarySmtpAddress } @adGroupParams |
                Select-Object -First 1
            if (-not $adGroup) {
                $adGroup = Get-ADGroup -Filter { Name -eq $dl.DisplayName } @adGroupParams |
                    Select-Object -First 1
            }
            if ($adGroup) {
                if ($PSCmdlet.ShouldProcess($SamAccountName, "Add to AD-synced DL '$($dl.DisplayName)'")) {
                    Add-ADGroupMember -Identity $adGroup.DistinguishedName -Members $SamAccountName `
                        -Server $TargetDC -Credential $ADCredential -ErrorAction Stop
                    Write-Log "Added to AD-synced DL: $($dl.DisplayName)" -Level Success
                } else {
                    Write-Log "[WhatIf] Would add $SamAccountName to AD-synced DL: $($dl.DisplayName)" -Level Warn
                }
            } else {
                Write-Log "AD group not found for DL '$($dl.DisplayName)' -- skipping." -Level Warn
            }
        } catch {
            Write-Log "Failed to add to AD-synced DL '$($dl.DisplayName)': $_" -Level Error
        }
    }
} else {
    Write-Log "No AD-synced DLs configured for site '$SelectedSite' -- skipping." -Level Info
}

# ==============================================================================
# SECTION 9 — ENTRA SYNC + M365 LICENSE ASSIGNMENT
# ==============================================================================
Write-Divider
Write-Log "SECTION 9 — Entra ID Sync and M365 License Assignment" -Level Header
Write-Divider

if (-not $WhatIfPreference) {

    if ($UseADConnect) {
        $syncHost = if ($ADConnectHost) { $ADConnectHost } else { $TargetDC }
        Write-Log "Triggering AD Connect delta sync on $syncHost..." -Level Info
        try {
            Invoke-Command -ComputerName $syncHost -Credential $ADCredential -ScriptBlock {
                Import-Module ADSync -ErrorAction Stop
                Start-ADSyncSyncCycle -PolicyType Delta | Out-Null
            } -ErrorAction Stop
            Write-Log "AD Connect delta sync triggered." -Level Success
        } catch {
            Write-Log "Failed to trigger AD Connect sync: $_" -Level Error
            Write-Log "Entra sync must be triggered manually before proceeding." -Level Warn
        }
    } else {
        # Entra Cloud Sync — trigger an immediate sync cycle via Microsoft Graph API.
        # This avoids any WinRM/TrustedHosts dependency on the DC and works from any
        # workstation that has an active Graph connection. The approach:
        #   1. Find the Cloud Sync service principal (by AppId)
        #   2. Get its active provisioning job
        #   3. POST a /start request to force an immediate cycle
        # Non-fatal if it fails — polling will catch the user on the natural sync schedule.
        # Ensure the Graph Applications sub-module is loaded (required for
        # Get-MgServicePrincipal and the synchronization job cmdlets).
        # Microsoft.Graph.Authentication is already imported via Connect-MgGraph,
        # but the Applications module is a separate sub-module that must be
        # explicitly loaded when the full Microsoft.Graph bundle is not installed.
        Import-Module Microsoft.Graph.Applications -ErrorAction SilentlyContinue

        Write-Log "Triggering Entra Cloud Sync cycle via Microsoft Graph API..." -Level Info
        try {
            # Cloud Sync agent app ID is fixed across all tenants
            $cloudSyncAppId = '6bf85cfa-ac8a-4be5-b5de-425a0d0dc016'
            $sp = Get-MgServicePrincipal -Filter "appId eq '$cloudSyncAppId'" -ErrorAction Stop |
                  Select-Object -First 1
            if (-not $sp) { throw "Cloud Sync service principal not found in this tenant." }

            # Get the active provisioning job for this service principal
            $job = Get-MgServicePrincipalSynchronizationJob -ServicePrincipalId $sp.Id -ErrorAction Stop |
                   Where-Object { $_.Schedule.State -ne 'Disabled' } |
                   Select-Object -First 1
            if (-not $job) { throw "No active Cloud Sync provisioning job found." }

            # Trigger an immediate sync cycle
            Invoke-MgServicePrincipalSynchronizationJobOnDemand `
                -ServicePrincipalId $sp.Id `
                -SynchronizationJobId $job.Id `
                -ErrorAction Stop | Out-Null

            Write-Log "Entra Cloud Sync cycle triggered via Graph API." -Level Success
        } catch {
            # Non-fatal — Cloud Sync runs on its own schedule; polling will catch the user.
            Write-Log "Could not trigger Cloud Sync via Graph: $_" -Level Warn
            Write-Log "Proceeding — will poll for Entra account appearance." -Level Info
        }
    }

    # --- Poll until user appears in Entra ID ---
    Write-Log "Polling for $UPN to appear in Entra ID (timeout: 10 minutes)..." -Level Info
    $entraMaxWait  = 600
    $entraInterval = 20
    $entraElapsed  = 0
    $entraFound    = $false

    while ($entraElapsed -lt $entraMaxWait) {
        try {
            $entraUser = Get-MgUser -UserId $UPN -ErrorAction SilentlyContinue
            if ($entraUser) {
                $entraFound = $true
                Write-Log "User $UPN confirmed in Entra ID after $entraElapsed seconds." -Level Success
                break
            }
        } catch { }
        Start-Sleep -Seconds $entraInterval
        $entraElapsed += $entraInterval
        Write-Log "Still waiting for Entra sync... ($entraElapsed / $entraMaxWait seconds)" -Level Info
    }

    if (-not $entraFound) {
        Write-Log "Entra sync timed out after 10 minutes for $UPN." -Level Error
        Write-Log "Verify Cloud Sync / AD Connect is running, then assign the M365 license manually." -Level Warn
    } else {

        # --- Prompt technician to assign M365 license ---
        Write-Host ""
        Write-Divider
        Write-LogRaw "  ACTION REQUIRED — ASSIGN M365 LICENSE NOW" "Yellow"
        Write-Divider
        Write-Host ""
        Write-Host "  1. Open: https://admin.microsoft.com" -ForegroundColor Cyan
        Write-Host "  2. Go to: Users > Active Users > $UPN" -ForegroundColor Cyan
        Write-Host "  3. Click 'Licenses and apps' and assign the appropriate M365 license." -ForegroundColor Cyan
        Write-Host "  4. Save changes, then return here and press Enter." -ForegroundColor Cyan
        Write-Host ""
        Write-Log "Paused — waiting for technician to assign M365 license." -Level Info
        Read-Host "Press Enter when the license has been assigned"
        Write-Log "Technician confirmed M365 license assigned. Polling for mailbox provisioning..." -Level Info

        # --- Poll Get-Mailbox until mailbox is provisioned ---
        Write-Host ""
        Write-Host "  Waiting for mailbox to provision (typically 1-3 minutes)..." -ForegroundColor Gray
        $mbxMaxWait   = 300
        $mbxInterval  = 20
        $mbxElapsed   = 0
        $mailboxReady = $false

        while ($mbxElapsed -lt $mbxMaxWait) {
            try {
                $mbxCheck = Get-Mailbox -Identity $UPN -ErrorAction SilentlyContinue
                if ($mbxCheck) {
                    $mailboxReady = $true
                    Write-Log "Mailbox provisioned for $UPN after $mbxElapsed seconds." -Level Success
                    break
                }
            } catch { }
            Start-Sleep -Seconds $mbxInterval
            $mbxElapsed += $mbxInterval
            Write-Log "Waiting for mailbox... ($mbxElapsed / $mbxMaxWait seconds)" -Level Info
        }

        if (-not $mailboxReady) {
            Write-Log "Mailbox not detected after 5 minutes for $UPN." -Level Error
            Write-Log "Verify the license was saved correctly in the M365 Admin Center." -Level Warn
        }
    }

} else {
    Write-Log "[WhatIf] Would trigger Entra sync, poll for $UPN in Entra ID, prompt for M365 license assignment, and poll for mailbox provisioning." -Level Warn
}

# ==============================================================================
# COMPLETION
# ==============================================================================
Write-Divider
Write-Log "PROVISIONING COMPLETE" -Level Header
Write-Divider
Write-Log "Name         : $DisplayName"   -Level Info
Write-Log "SamAccount   : $SamAccountName" -Level Info
Write-Log "UPN          : $UPN"            -Level Info
Write-Log "Department   : $Department"     -Level Info
Write-Log "Site         : $SelectedSite"   -Level Info
Write-Log "Target OU    : $TargetOU"       -Level Info
Write-Log "Log File     : $script:LogFile" -Level Info
if ($WhatIfPreference) {
    Write-LogRaw "  *** DRY-RUN COMPLETE -- no changes were written ***" "Yellow"
}
Write-Divider
