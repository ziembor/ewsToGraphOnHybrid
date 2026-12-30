<#
.SYNOPSIS
    Checks the dedicated hybrid app, the Graph flow, the Auth Certificate and cloud archives. Read-only.
.DESCRIPTION
    Run once in an elevated Exchange Management Shell on a Mailbox server.
    Settings alone don't prove that Graph works, so the next steps include the manual tests.
.PARAMETER OnPremisesMailbox
    Optional on-premises mailbox address. Adds Test-OAuthConnectivity (gets a token and calls Exchange Online).
.PARAMETER SkipArchiveCheck
    Skips the search for cloud archives, which reads all mailboxes.
.PARAMETER PassThru
    Also returns the results as objects.
.EXAMPLE
    .\3-Test-HybridGraph.ps1 -OnPremisesMailbox user@contoso.com
#>
[CmdletBinding()]
param(
    [string]$OnPremisesMailbox,
    [switch]$SkipArchiveCheck,
    [switch]$PassThru
)

. "$PSScriptRoot\Common.ps1"

if (-not (Get-Command Get-SettingOverride -ErrorAction SilentlyContinue)) {
    throw "Run this script in the Exchange Management Shell."
}

# Overrides
$overrides = @(Get-SettingOverride)
$enabled = @{}
foreach ($section in "ExchangeOnpremAsThirdPartyAppId", "RouteThroughMSGraph") {
    $found = @($overrides | Where-Object { "$($_.SectionName)" -eq $section })
    $on = @($found | Where-Object { @($_.Parameters | ForEach-Object { "$_" }) -match "^\s*Enabled\s*=\s*true\s*$" })
    $enabled[$section] = $on.Count -gt 0

    foreach ($item in $on) {
        Add-Check OK "Organization" "Override $section" "Enabled=true; $($item.Reason)"
        $scope = @("Server", "MinVersion", "MaxVersion" | Where-Object { "$($item.$_)" } | ForEach-Object { "$_=$($item.$_)" })
        if ($scope.Count -gt 0) {
            Add-Check WARN "Organization" "Override $section is limited" ($scope -join ", ") "Make sure the limited override covers every Mailbox server, including after CU1."
        }
    }
    if ($found.Count -gt 1) {
        Add-Check WARN "Organization" "Several overrides for $section" (($found | ForEach-Object { "$($_.Name)" }) -join ", ") "Keep one override per section, so the effective value is clear."
    }
}
if (-not $enabled["ExchangeOnpremAsThirdPartyAppId"]) {
    Add-Check FAIL "Organization" "Dedicated hybrid app is not enabled" "" "Run ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication. Runbook step 3."
} elseif (-not $enabled["RouteThroughMSGraph"]) {
    Add-Check FAIL "Organization" "Graph flow is not enabled; hybrid still uses EWS" "" "Run ConfigureExchangeHybridApplication.ps1 again and add the Graph permissions. Runbook step 3."
}

# Auth Server
$appIds = @()
$authServers = @(Get-AuthServer | Where-Object { "$($_.Name)" -like "*evoSTS*" })
$configured = @($authServers | Where-Object { "$($_.ApplicationIdentifier)" })
if ($configured.Count -eq 0) {
    Add-Check FAIL "Organization" "No hybrid AppID on the EvoSTS Auth Server" "" "Configure the Auth Server with ConfigureExchangeHybridApplication.ps1. Runbook step 3."
}
foreach ($auth in $configured) {
    $appIds += "$($auth.ApplicationIdentifier)"
    Add-Check OK "Organization" "Hybrid AppID on $($auth.Name)" "$($auth.ApplicationIdentifier)"
    if ("$($auth.GraphBaseUrl)") { Add-Check OK "Organization" "GraphBaseUrl on $($auth.Name)" "$($auth.GraphBaseUrl)" }
    else { Add-Check WARN "Organization" "GraphBaseUrl is empty on $($auth.Name)" "" "Update ConfigureExchangeHybridApplication.ps1 and run it again; it sets GraphBaseUrl." }
}

# Auth Certificate
try {
    $thumbprint = "$((Get-AuthConfig -ErrorAction Stop).CurrentCertificateThumbprint)"
    $certificate = Get-ChildItem Cert:\LocalMachine\My -ErrorAction Stop | Where-Object { $_.Thumbprint -eq $thumbprint } | Select-Object -First 1
    if (-not $certificate) {
        Add-Check FAIL $env:COMPUTERNAME "Auth Certificate is missing on this server" $thumbprint "Check the Auth Certificate with MonitorExchangeAuthCertificate.ps1."
    } else {
        $days = [int][math]::Floor(($certificate.NotAfter - (Get-Date)).TotalDays)
        $detail = "expires $($certificate.NotAfter.ToString('yyyy-MM-dd')), $days days left"
        $renew = "Renew the Auth Certificate, then run ConfigureExchangeHybridApplication.ps1 -UpdateCertificate."
        if ($days -lt 0) { Add-Check FAIL $env:COMPUTERNAME "Auth Certificate" $detail $renew }
        elseif ($days -lt 60) { Add-Check WARN $env:COMPUTERNAME "Auth Certificate" $detail $renew }
        else { Add-Check OK $env:COMPUTERNAME "Auth Certificate" $detail }
    }
} catch {
    Add-Check WARN $env:COMPUTERNAME "Auth Certificate could not be checked" $_.Exception.Message
}

# OAuth token
if ($OnPremisesMailbox) {
    try {
        $result = Test-OAuthConnectivity -Service EWS -TargetUri "https://outlook.office365.com" -Mailbox $OnPremisesMailbox -ErrorAction Stop
        if ("$($result.ResultType)" -eq "Success") { Add-Check OK $env:COMPUTERNAME "Test-OAuthConnectivity" "Success" }
        else { Add-Check WARN $env:COMPUTERNAME "Test-OAuthConnectivity" "$($result.ResultType)" "Read the Detail property of Test-OAuthConnectivity. It tests EWS, so failure is expected once EWS is removed." }
    } catch {
        Add-Check WARN $env:COMPUTERNAME "Test-OAuthConnectivity could not run" $_.Exception.Message
    }
}

# Cloud archives
if ($SkipArchiveCheck) {
    Add-Check INFO "Organization" "Cloud archive check skipped" "" "Run this script without -SkipArchiveCheck before removing EWS."
} else {
    try {
        $archives = @(Get-Mailbox -ResultSize Unlimited -WarningAction SilentlyContinue -ErrorAction Stop | Where-Object { "$($_.ArchiveDomain)" })
        if ($archives.Count -gt 0) { Add-Check WARN "Organization" "Mailboxes with a cloud archive" "$($archives.Count)" "Don't remove EWS while on-premises mailboxes have a cloud archive. Runbook step 8." }
        else { Add-Check OK "Organization" "No cloud archives" }
    } catch {
        Add-Check WARN "Organization" "Cloud archives could not be checked" $_.Exception.Message "Check for cloud archives before removing EWS. Runbook step 8."
    }
}

$appId = if ($appIds.Count -gt 0) { $appIds[0] } else { "<AppID>" }
Show-NextStep -WhenClean @(
    "In classic Outlook, look up free/busy of Exchange Online users from an on-premises mailbox and compare with their calendars."
    "During the lookup, confirm in the proxy log that each DAG member connects to graph.microsoft.com."
    "In Exchange Online PowerShell, run: .\4-Test-ExchangeOnlineEws.ps1 -HybridAppId $appId"
    "In Microsoft Graph PowerShell, run: .\5-Test-EntraHybridApp.ps1 -HybridAppId $appId"
)
if ($PassThru) { $script:Checks }
