<#
.SYNOPSIS
    Checks the EWS switch and the AppID allow list in Exchange Online. Read-only.
.DESCRIPTION
    Run from an admin workstation after Connect-ExchangeOnline, not in the Exchange Management Shell.
.PARAMETER HybridAppId
    AppID of the dedicated hybrid app. 3-Test-HybridGraph.ps1 shows it.
.PARAMETER PassThru
    Also returns the results as objects.
.EXAMPLE
    Connect-ExchangeOnline
    .\4-Test-ExchangeOnlineEws.ps1 -HybridAppId 11111111-2222-3333-4444-555555555555
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][guid]$HybridAppId,
    [switch]$PassThru
)

. "$PSScriptRoot\Common.ps1"

# The on-premises cmdlet has the same name but lacks this parameter.
$command = Get-Command Get-OrganizationConfig -ErrorAction SilentlyContinue
if (-not $command -or -not $command.Parameters.ContainsKey("RetrieveEwsOperationAccessPolicy")) {
    throw "Run Connect-ExchangeOnline first, in a normal PowerShell window (not the Exchange Management Shell)."
}

$config = Get-OrganizationConfig -ErrorAction Stop
$raw = (Get-OrganizationConfig -RetrieveEwsOperationAccessPolicy -ErrorAction Stop).EwsAllowedAppIDs
$ids = @(@($raw) -split "," | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
$listed = $ids -contains $HybridAppId.ToString()
$others = @($ids | Where-Object { $_ -ne $HybridAppId.ToString() })
$known = @{ "d3590ed6-52b3-4102-aeff-aad2292ab01c" = "Microsoft Office / Skype for Business desktop client" }

# Deadline
$days = Get-EwsShutdownDaysLeft
if ($days -le 0) {
    Add-Check INFO "Tenant" "EWS shutdown date has passed" "2027-04-01" "Remove leftover EWS settings and permissions. Runbook step 8."
} elseif ($days -le 45) {
    Add-Check WARN "Tenant" "Permanent EWS shutdown on 2027-04-01" "$days days left" "Remove the remaining EWS dependencies now. Runbook step 8, including the February fallback."
} else {
    Add-Check INFO "Tenant" "Permanent EWS shutdown on 2027-04-01" "$days days left"
}

# EWS switch
$ews = $config.EwsEnabled
if ($null -eq $ews -or "$ews" -eq "") {
    Add-Check WARN "Tenant" "EwsEnabled is not set" "All EWS apps are allowed and the allow list is ignored" "After checking the allow list, set EwsEnabled to True so that only listed apps can use EWS."
} elseif ("$ews" -eq "True") {
    if ($ids.Count -eq 0) { Add-Check FAIL "Tenant" "EwsEnabled is True but the allow list is empty" "All application EWS traffic is blocked" "Add the AppIDs that still need EWS. Runbook step 1." }
    else { Add-Check OK "Tenant" "EwsEnabled" "True, $($ids.Count) apps allowed" }
} else {
    Add-Check WARN "Tenant" "EwsEnabled is False" "All EWS traffic is blocked" "Correct only if nothing needs EWS any more. Otherwise set it to True and check the allow list. Runbook step 1."
}

# Hybrid app
if ($listed) {
    Add-Check OK "Tenant" "Hybrid app is on the allow list" "$HybridAppId" "Keep the hybrid app on the list until the Graph tests pass and CU1 is done (or the February fallback applies). Runbook step 8."
} else {
    Add-Check WARN "Tenant" "Hybrid app is not on the allow list" "$HybridAppId" "Correct only after EWS removal in runbook step 8. Before that, add it with the commands in step 1; there is no EWS fallback without it."
}

# Other apps
foreach ($id in $others) {
    $name = if ($known.ContainsKey($id)) { $known[$id] } else { "unknown, look it up in Entra ID > Enterprise applications" }
    Add-Check INFO "Tenant" "Other app on the EWS allow list" "$id ($name)" "Find an owner for every other app on the list and move it off EWS before 2027-04-01."
}

# User agent policy is a second gate
$policy = "$($config.EwsApplicationAccessPolicy)"
if ($policy) {
    Add-Check WARN "Tenant" "User agent policy is active" $policy "Check EwsAllowList/EwsBlockList: an app must pass both this policy and the AppID list."
}

Show-NextStep -WhenClean @(
    "In Microsoft Graph PowerShell, run: .\5-Test-EntraHybridApp.ps1 -HybridAppId $HybridAppId"
    "Allow-list changes can take up to 24 hours to apply. Save a copy of the list before changing it."
)
if ($PassThru) { $script:Checks }
