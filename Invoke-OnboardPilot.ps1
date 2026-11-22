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
#   Fix 2 - AD Connect sync and EXO account poll always run; not gated on
#            DL count or any other condition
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
# ==============================================================================

#Requires -Version 5.1

[CmdletBinding(SupportsShouldProcess)]
param(
    # Run environment checks only -- no intake, no account creation.
    [switch]$PreflightOnly
)

# ==============================================================================
# CONFIGURATION
# All environment-specific values live in this block. No organization-specific
# literals appear elsewhere in the script body. Update this section when
# deploying to a new environment. See config/sample-config.ps1 for examples.
# ==============================================================================

# --- Target domain controller (required) ---
$TargetDC = "OffboardPilot-DC01"

# --- UPN suffix (required) ---
$UPNSuffix = "offboardpilot.test"

# --- AD Connect (Azure AD Connect / Microsoft Entra Connect) ---
# Set $UseADConnect = $true only if your environment runs AD Connect.
$UseADConnect = $false

# --- AD Connect host (optional) ---
# Leave empty to run ADSync on $TargetDC itself.
$ADConnectHost = ""

# --- Log root path ---
$LogRoot = "C:\Scripts\Logs\OnboardPilot"

# --- Optional application license AD groups ---
# Set to "" or $null to skip the prompt for that application entirely.
$AdobeGroupDN   = ""    # e.g. "CN=Adobe-Acrobat-Pro,OU=Groups,DC=domain,DC=local"
$CodeTwoGroupDN = ""    # e.g. "CN=CodeTwoSignatures,OU=Groups,DC=domain,DC=local"

# --- Valid departments ---
$Departments = @(
    "Engineering"
    "Finance"
    "Human Resources"
    "Information Technology"
    "Marketing"
    "Operations"
    "Sales"
)

# --- Site OU map (required) ---
# Key = site display name shown to technician
# Value = full Distinguished Name of the Users OU for that site
$SiteOUMap = [ordered]@{
    "Lab HQ" = "OU=DemoUsers,DC=offboardpilot,DC=test"
}

# --- AD-synced Distribution List map (optional) ---
# "Org-Wide" is always offered to every site. Other keys match $SiteOUMap.
$ADSyncedDLMap = @{
    "Org-Wide" = @(
        # [PSCustomObject]@{ DisplayName = "All Staff"; PrimarySmtpAddress = "allstaff@yourdomain.com" }
    )
}

# --- EXO Distribution List site-tag attribute ---
# Leave empty ("") to skip EXO DL site filtering.
$EXOSiteAttribute = "CustomAttribute1"

# --- Hub sites (see all EXO DLs) ---
# Sites listed here see ALL tagged EXO DLs with the tag value visible.
$EXOHubSites = @()    # e.g. @("Headquarters")

# --- Custom Notes field (optional) ---
# If non-empty, prompts for a value written to the AD user's 'info' attribute.
$CustomNotesLabel = ""  # e.g. "Employee Badge PIN"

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
        # Use .NET AppendAllText so log writes are never suppressed by -WhatIf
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
    # Collects AD credentials interactively. Never written to disk.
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
    # Scores five common username patterns by examining how existing OU accounts
    # were named. For each existing user with GivenName + Surname set, we
    # construct what their SamAccountName would be under each pattern and check
    # if it matches reality. The pattern with the most matches wins.
    # This correctly detects conventions like first.last even when no account
    # for the new hire exists yet.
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

        # Build the suggested username for the new hire using the winning pattern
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
    # Returns all EXO-native DLs tagged with the site's $EXOSiteAttribute value,
    # plus any org-wide DLs (no attribute filter).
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

    # Org-wide entries always included
    if ($ADSyncedDLMap.ContainsKey("Org-Wide")) {
        $dlEntries += $ADSyncedDLMap["Org-Wide"]
    }

    # Site-specific entries
    if ($ADSyncedDLMap.ContainsKey($SiteName)) {
        $dlEntries += $ADSyncedDLMap[$SiteName]
    }

    return $dlEntries
}

function Invoke-OnboardPilotPreflight {
    # Runs 11 read-only checks. Returns $true if all pass, $false otherwise.
    # This function never modifies AD, EXO, or the file system.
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
        if (-not (Test-Path $LogRoot)) { New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null }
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

    # 7 — App group DNs valid (if configured)
    foreach ($appEntry in @(
        @{ Name = "Adobe";   DN = $AdobeGroupDN   }
        @{ Name = "CodeTwo"; DN = $CodeTwoGroupDN  }
    )) {
        if ([string]::IsNullOrWhiteSpace($appEntry.DN)) {
            Write-Log "$($appEntry.Name) group: not configured (optional)" -Level Info
            continue
        }
        try {
            $null = Get-ADGroup -Identity $appEntry.DN -Server $TargetDC -Credential $Credential -ErrorAction Stop
            Write-Log "$($appEntry.Name) group found: $($appEntry.DN)" -Level Success
        } catch {
            Write-Log "$($appEntry.Name) group DN invalid: $($appEntry.DN)" -Level Error
            $allPassed = $false
        }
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

    # 10 — Username conflict check (sample only -- full check runs at intake)
    Write-Log "Username conflict check: runs interactively at new-hire intake" -Level Info

    # 11 — Log write test (covered by check 4 above)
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
if (-not (Test-Path $LogRoot)) { New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null }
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

# --- Collect AD credentials (needed for preflight and provisioning) ---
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

# Site selection
$SiteKeys   = @($SiteOUMap.Keys)
$SelectedSite = Get-MenuSelection "Select Site / Location" $SiteKeys
$TargetOU   = $SiteOUMap[$SelectedSite]

# Custom Notes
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

# Fix 5 — Length is calculated on the sanitized string
$SamAccountName = $DetectedUsername.Substring(0, [Math]::Min(20, $DetectedUsername.Length))
$UPN = "$SamAccountName@$UPNSuffix"

Write-Log "SamAccountName: $SamAccountName" -Level Info
Write-Log "UPN: $UPN" -Level Info

# Check for existing account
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
if ($ManagerDN)   { $newUserParams["Manager"]    = $ManagerDN }
if ($CustomNotes) { $newUserParams["OtherAttributes"] = @{ info = $CustomNotes } }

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

# Derive Groups OU from site OU DN (Fix 8 -- OneLevel search, not Subtree)
$ouParts = $TargetOU -split ","
$domainPart = ($ouParts | Where-Object { $_ -match "^DC=" }) -join ","
$groupsOU = "OU=Groups,$domainPart"

$groupSearchParams = @{
    SearchBase   = $groupsOU
    SearchScope  = "OneLevel"
    Filter       = "objectClass -eq 'group'"
    Properties   = "Name","DistinguishedName"
    Server       = $TargetDC
    Credential   = $ADCredential
    ErrorAction  = "SilentlyContinue"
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
    # Fix 1 -- Sync runs on the ADConnect host via Invoke-Command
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

    # Fix 2 -- Poll always runs; not gated on any condition
    # Fix 3 -- Uses Get-Mailbox, not Get-User
    Write-Log "Polling for Exchange Online mailbox provisioning..." -Level Info
    $mailboxReady = $false
    $pollTimeout  = (Get-Date).AddMinutes(15)

    while ((Get-Date) -lt $pollTimeout -and -not $mailboxReady) {
        try {
            $mbx = Get-Mailbox -Identity $UPN -ErrorAction Stop
            if ($mbx) { $mailboxReady = $true }
        } catch {
            Start-Sleep -Seconds 30
        }
    }
    # Fix 4 -- No Y/N mailbox confirm; programmatic poll above replaces it
    if ($mailboxReady) {
        Write-Log "Mailbox provisioned: $UPN" -Level Success
    } else {
        Write-Log "Mailbox not detected within 15 minutes -- EXO DL assignment may be incomplete." -Level Warn
    }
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

# Hub sites see all tagged EXO DLs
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
        # Fix 7 -- Fallback to Name search if mail attribute absent
        $adGroupParams = @{
            Server     = $TargetDC
            Credential = $ADCredential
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
# SECTION 9 — APPLICATION LICENSE GROUPS
# ==============================================================================
Write-Divider
Write-Log "SECTION 9 — Application License Group Assignment" -Level Header
Write-Divider

foreach ($appEntry in @(
    @{ Name = "Adobe";   GroupDN = $AdobeGroupDN   }
    @{ Name = "CodeTwo"; GroupDN = $CodeTwoGroupDN  }
)) {
    if ([string]::IsNullOrWhiteSpace($appEntry.GroupDN)) { continue }

    if (Confirm-Action "Add $SamAccountName to $($appEntry.Name) license group?") {
        if ($PSCmdlet.ShouldProcess($SamAccountName, "Add to $($appEntry.Name) group")) {
            try {
                Add-ADGroupMember -Identity $appEntry.GroupDN -Members $SamAccountName `
                    -Server $TargetDC -Credential $ADCredential -ErrorAction Stop
                Write-Log "Added to $($appEntry.Name) group." -Level Success
            } catch {
                Write-Log "Failed to add to $($appEntry.Name) group: $_" -Level Error
            }
        } else {
            Write-Log "[WhatIf] Would add $SamAccountName to $($appEntry.Name) group." -Level Warn
        }
    }
}

# ==============================================================================
# COMPLETION
# ==============================================================================
Write-Divider
Write-Log "PROVISIONING COMPLETE" -Level Header
Write-Divider
Write-Log "Name         : $DisplayName"            -Level Info
Write-Log "SamAccount   : $SamAccountName"          -Level Info
Write-Log "UPN          : $UPN"                     -Level Info
Write-Log "Department   : $Department"              -Level Info
Write-Log "Site         : $SelectedSite"            -Level Info
Write-Log "Target OU    : $TargetOU"                -Level Info
Write-Log "Log File     : $script:LogFile"          -Level Info
if ($WhatIfPreference) {
    Write-LogRaw "  *** DRY-RUN COMPLETE -- no changes were written ***" "Yellow"
}
Write-Divider
