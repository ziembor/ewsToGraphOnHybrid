<#
.SYNOPSIS
    Checks the three proxy settings and tests Microsoft endpoints through the proxy. Read-only.
.DESCRIPTION
    Run locally on EVERY Mailbox server, in an elevated Exchange Management Shell.
    Endpoint tests send no credentials to the proxy, as Exchange services can't authenticate to it.
.PARAMETER PassThru
    Also returns the results as objects.
.EXAMPLE
    .\2-Test-Proxy.ps1
#>
[CmdletBinding()]
param([switch]$PassThru)

. "$PSScriptRoot\Common.ps1"

# PowerShell 7 can't read the Windows proxy this way and hides the proxy's 407 status.
if ($PSVersionTable.PSEdition -eq "Core") {
    throw "Run this script in Windows PowerShell 5.1 (the Exchange Management Shell), not PowerShell 7."
}
if (-not (Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue)) {
    throw "Run this script in the Exchange Management Shell."
}
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$me = $env:COMPUTERNAME
$server = Get-ExchangeServer -Identity $me -ErrorAction Stop
$proxy = "$($server.InternetWebProxy)"

# 1. InternetWebProxy (Exchange services)
if (-not $proxy) {
    Add-Check FAIL $me "InternetWebProxy is not set" "" "Set InternetWebProxy and its bypass list on this server. Runbook step 2, Outbound proxy."
} else {
    Add-Check OK $me "InternetWebProxy" $proxy

    $bypass = @($server.InternetWebProxyBypassList | ForEach-Object { "$_" })
    $missing = @(Get-ExchangeServer | ForEach-Object { "$($_.Fqdn)" } | Where-Object { $_ -and $_ -notin $bypass })
    if ($missing.Count -gt 0) {
        Add-Check WARN $me "Exchange servers missing from InternetWebProxyBypassList" ($missing -join ", ") "Add all Exchange servers and internal Exchange namespaces to the bypass list. The cmdlet overwrites the list, so keep existing entries."
    } else { Add-Check OK $me "InternetWebProxyBypassList" "$($bypass.Count) entries, all Exchange servers included" }

    $cloud = @($bypass | Where-Object { $_ -match "microsoftonline\.com|graph\.microsoft\.com|office365\.com|office\.com|outlook\.com|officeclient\.microsoft\.com" })
    if ($cloud.Count -gt 0) {
        Add-Check FAIL $me "Microsoft 365 hosts are in the bypass list" ($cloud -join ", ") "Remove Microsoft 365 hosts from the bypass list; they must go through the proxy."
    }
}

# 2. WinHTTP (EM Service, certificate checks). netsh output is localized, so only look for the values.
$winHttp = (netsh winhttp show proxy) -join "`n"
if ($proxy) {
    $hostPort = ([uri]$proxy).Authority
    if ($winHttp -match [regex]::Escape($hostPort)) {
        Add-Check OK $me "WinHTTP proxy" $hostPort
        if ($winHttp -notmatch "<local>") {
            Add-Check WARN $me "WinHTTP bypass list has no <local> entry" "" "Add internal names to the WinHTTP bypass list, or internal traffic can go to the proxy. Runbook step 2."
        }
    } else {
        Add-Check FAIL $me "WinHTTP proxy differs from InternetWebProxy or is not set" "expected $hostPort" "Set the WinHTTP proxy with a bypass list. Runbook step 2, Outbound proxy."
    }
}

# 3. Windows proxy of this account (hybrid script only)
$graph = [uri]"https://graph.microsoft.com"
$system = [Net.WebRequest]::GetSystemWebProxy()
if ($system.IsBypassed($graph)) {
    Add-Check INFO $me "This account has no Windows proxy for Graph" "" "Only if you need to run ConfigureExchangeHybridApplication.ps1: set the Windows proxy for this account."
} else {
    Add-Check OK $me "Windows proxy of this account" $system.GetProxy($graph).Authority
}

# 4. Endpoints through the proxy
if ($proxy) {
    $tests = @(
        @{ Url = "https://login.microsoftonline.com/common/v2.0/.well-known/openid-configuration"; Expected = 200 }
        @{ Url = "https://graph.microsoft.com/v1.0/me"; Expected = 401 }
        @{ Url = "https://outlook.office365.com/EWS/Exchange.asmx"; Expected = 401 }
        @{ Url = "https://officeclient.microsoft.com/GetExchangeMitigations"; Expected = 200 }
    )
    foreach ($test in $tests) {
        $hostName = ([uri]$test.Url).Host
        $message = ""
        try {
            $code = [int](Invoke-WebRequest -Uri $test.Url -Proxy $proxy -UseBasicParsing -TimeoutSec 12 -ErrorAction Stop).StatusCode
        } catch {
            $code = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { 0 }
            $message = $_.Exception.Message
        }

        if ($code -eq $test.Expected) {
            Add-Check OK $me "$hostName through the proxy" "HTTP $code, as expected"
        } elseif ($code -eq 407) {
            Add-Check FAIL $me "$hostName through the proxy" "HTTP 407" "Allow the Exchange servers through the proxy without authentication."
        } elseif ($code -eq 403) {
            Add-Check FAIL $me "$hostName through the proxy" "HTTP 403" "Ask the proxy team to allow this host from the Exchange servers: $hostName"
        } elseif ($code -eq 0) {
            Add-Check FAIL $me "$hostName through the proxy" $message "Check the proxy address, firewall and TLS inspection for $hostName."
        } else {
            Add-Check WARN $me "$hostName through the proxy" "HTTP $code, expected $($test.Expected)" "Check in the proxy log who answered the request to $hostName."
        }
    }
}

Show-NextStep -WhenClean @(
    "Run this script on every other Mailbox server."
    "Then run 3-Test-HybridGraph.ps1 on one Mailbox server."
)
if ($PassThru) { $script:Checks }
