# ==============================================================================
# OnboardPilot Configuration: Beyond Automation Lab
# Domain: offboardpilot.test
# DC:     OffboardPilot-DC01
#
# To use: dot-source this file before running Invoke-OnboardPilot.ps1, OR
# copy the values below into the CONFIGURATION block at the top of the script.
#
# This config targets the BA lab environment only.
# DO NOT use production domain names, real user data, or live credentials here.
# ==============================================================================

$TargetDC        = "OffboardPilot-DC01"
$UPNSuffix       = "beyondautomation.io"
$UseADConnect    = $false
$ADConnectHost   = ""

$LogRoot         = "C:\Scripts\Logs\OnboardPilot"

$Departments = @(
    "Engineering"
    "Finance"
    "Human Resources"
    "Information Technology"
    "Marketing"
    "Operations"
    "Sales"
)

# Lab OUs created by Setup-OffboardPilotAD.ps1
$SiteOUMap = [ordered]@{
    "Lab HQ" = "OU=DemoUsers,DC=offboardpilot,DC=test"
}

# AD-synced DLs (none configured in lab)
$ADSyncedDLMap = @{
    "Org-Wide" = @()
}

# EXO DL site filtering (not used in lab — no EXO DLs configured)
$EXOSiteAttribute = ""
$EXOHubSites      = @()

# Custom Notes field (not used in lab)
$CustomNotesLabel = ""

# Default groups — every new hire in the lab is auto-added to BA-AllStaff
$DefaultGroups = @(
    "CN=BA-AllStaff,OU=Groups,DC=offboardpilot,DC=test"
)
