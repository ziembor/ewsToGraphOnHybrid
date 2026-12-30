<#
.SYNOPSIS
    Checks the hybrid app's permissions, consent, certificates and recent sign-ins in Entra ID. Read-only.
.DESCRIPTION
    Run from an admin workstation. Needs the Microsoft.Graph.Authentication module.
.PARAMETER HybridAppId
    AppID of the dedicated hybrid app. 3-Test-HybridGraph.ps1 shows it.
.PARAMETER SkipSignInCheck
    Skips sign-in logs, which need AuditLog.Read.All and an Entra ID P1 or P2 license.
.PARAMETER PassThru
    Also returns the results as objects.
.EXAMPLE
    Connect-MgGraph -Scopes Application.Read.All,AuditLog.Read.All
    .\5-Test-EntraHybridApp.ps1 -HybridAppId 11111111-2222-3333-4444-555555555555
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][guid]$HybridAppId,
    [switch]$SkipSignInCheck,
    [switch]$PassThru
)

. "$PSScriptRoot\Common.ps1"

if (-not (Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue)) {
    throw "Install the Microsoft.Graph.Authentication module first."
}
if (-not (Get-MgContext)) {
    throw "Run first: Connect-MgGraph -Scopes Application.Read.All,AuditLog.Read.All"
}

$graphAppId = "00000003-0000-0000-c000-000000000000"
$exchangeAppId = "00000002-0000-0ff1-ce00-000000000000"
$requiredGraph = "Calendars.Read", "MailboxSettings.Read", "MailTips.ReadBasic.All", "ProfilePhoto.Read.All"
$configure = "ConfigureExchangeHybridApplication.ps1"

function Get-GraphItem {
    # Returns every item of a collection, following paging.
    param([string]$Uri)
    while ($Uri) {
        $page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop
        $page.value
        $Uri = $page.'@odata.nextLink'
    }
}

function Get-ServicePrincipalByAppId {
    param([string]$AppId)
    Get-GraphItem "v1.0/servicePrincipals?`$filter=appId eq '$AppId'&`$select=id,appId,displayName,accountEnabled,appRoles,keyCredentials" | Select-Object -First 1
}

$app = Get-GraphItem "v1.0/applications?`$filter=appId eq '$HybridAppId'&`$select=id,appId,displayName,keyCredentials" | Select-Object -First 1
$principal = Get-ServicePrincipalByAppId "$HybridAppId"

if (-not $app -or -not $principal) {
    Add-Check FAIL "Entra" "Hybrid app not found in this tenant" "$HybridAppId" "Check the AppID from script 3 and that you are signed in to the right tenant."
} else {
    Add-Check OK "Entra" "Hybrid app" $app.displayName
    if ($principal.accountEnabled -eq $false) {
        Add-Check FAIL "Entra" "Sign-in is disabled for the app" "" "Enable sign-in for the app under Enterprise applications."
    }

    # Granted application permissions. An assignment exists only after admin consent.
    $granted = @{}
    $graphSp = Get-ServicePrincipalByAppId $graphAppId
    $exchangeSp = Get-ServicePrincipalByAppId $exchangeAppId
    foreach ($assignment in @(Get-GraphItem "v1.0/servicePrincipals/$($principal.id)/appRoleAssignments")) {
        foreach ($resource in $graphSp, $exchangeSp) {
            if ($resource -and $assignment.resourceId -eq $resource.id) {
                $role = $resource.appRoles | Where-Object { $_.id -eq $assignment.appRoleId } | Select-Object -First 1
                if ($role) { $granted["$($resource.appId)/$($role.value)"] = $true }
            }
        }
    }

    $missing = @($requiredGraph | Where-Object { -not $granted["$graphAppId/$_"] })
    if ($missing.Count -gt 0) {
        Add-Check FAIL "Entra" "Graph permissions missing or without admin consent" ($missing -join ", ") "Run $configure -FullyConfigureExchangeHybridApplication again and grant admin consent. Runbook step 3."
    } else {
        Add-Check OK "Entra" "Graph permissions with admin consent" ($requiredGraph -join ", ")
    }

    if ($granted["$exchangeAppId/full_access_as_app"]) {
        Add-Check INFO "Entra" "EWS permission full_access_as_app is still granted" "" "Once Graph is proven and EWS is off the allow list, run $configure -RemoveApiPermissions `"EWS`". Runbook step 8."
    } else {
        Add-Check INFO "Entra" "EWS permission is not granted" "Hybrid can't fall back to EWS"
    }

    # Certificates
    $keys = @($app.keyCredentials | Where-Object { $_ })
    $valid = @($keys | Where-Object { ([datetime]$_.endDateTime).ToUniversalTime() -gt [datetime]::UtcNow } | Sort-Object { [datetime]$_.endDateTime } -Descending)
    $update = "Run $configure -UpdateCertificate after checking the Auth Certificate."
    if ($valid.Count -eq 0) {
        Add-Check FAIL "Entra" "The app has no valid certificate" "$($keys.Count) in total" $update
    } else {
        $end = ([datetime]$valid[0].endDateTime).ToUniversalTime()
        $status = if ($end -lt [datetime]::UtcNow.AddDays(60)) { "WARN" } else { "OK" }
        $next = if ($status -eq "WARN") { $update } else { "" }
        Add-Check $status "Entra" "App certificate" "valid until $($end.ToString('yyyy-MM-dd'))" $next
    }

    # Old shared principal
    $oldKeys = @($exchangeSp.keyCredentials | Where-Object { $_ })
    if ($oldKeys.Count -gt 0) {
        Add-Check WARN "Entra" "Certificates on the shared Exchange Online principal" "$($oldKeys.Count)" "When all servers use the dedicated app, run $configure -ResetFirstPartyServicePrincipalKeyCredentials. Runbook step 9."
    } else {
        Add-Check OK "Entra" "No certificates on the shared Exchange Online principal"
    }

    # Sign-ins to Graph prove that the app gets tokens
    if ($SkipSignInCheck) {
        Add-Check INFO "Entra" "Sign-in check skipped" "" "Check Entra ID > Sign-in logs > Service principal sign-ins by hand."
    } else {
        try {
            $since = [datetime]::UtcNow.AddDays(-7).ToString("yyyy-MM-ddTHH:mm:ssZ", [Globalization.CultureInfo]::InvariantCulture)
            $filter = "signInEventTypes/any(t:t eq 'servicePrincipal') and appId eq '$HybridAppId' and createdDateTime ge $since"
            $page = Invoke-MgGraphRequest -Method GET -Uri "beta/auditLogs/signIns?`$top=200&`$filter=$filter" -OutputType PSObject -ErrorAction Stop
            $signIns = @($page.value | Where-Object { $_ -and $_.resourceId -eq $graphAppId })
            $good = @($signIns | Where-Object { $_.status.errorCode -eq 0 })
            $bad = @($signIns | Where-Object { $_.status.errorCode -ne 0 })
            if ($good.Count -gt 0) {
                Add-Check OK "Entra" "Recent sign-ins to Microsoft Graph" "$($good.Count) successful among the latest 200 entries"
            } else {
                Add-Check WARN "Entra" "No successful sign-in to Microsoft Graph found" "latest 200 entries, last 7 days" "Do a free/busy lookup, wait for the logs, and run this script again. If still none, hybrid may be using EWS."
            }
            if ($bad.Count -gt 0) {
                $codes = @($bad | ForEach-Object { $_.status.errorCode } | Select-Object -Unique) -join ", "
                Add-Check WARN "Entra" "Failed sign-ins to Microsoft Graph" "$($bad.Count), error codes $codes" "Look up the error codes in the sign-in logs."
            }
        } catch {
            Add-Check WARN "Entra" "Sign-in logs could not be read" $_.Exception.Message "Check Entra ID > Sign-in logs > Service principal sign-ins by hand."
        }
    }
}

Show-NextStep -WhenClean @(
    "If scripts 1-4 are clean too, and free/busy and the proxy log were checked by hand, prepare SE CU1. Runbook step 4."
    "If CU1 is not finished by 2027-02-15, use the February fallback. Runbook step 8."
)
if ($PassThru) { $script:Checks }
