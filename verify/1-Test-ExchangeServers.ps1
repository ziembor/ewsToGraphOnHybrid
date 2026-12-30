<#
.SYNOPSIS
    Checks build, maintenance state, DAG health and the OWA mitigation on every Mailbox server. Read-only.
.DESCRIPTION
    Run once in an elevated Exchange Management Shell on any Mailbox server.
    Reads the exact build from the other servers over PowerShell remoting.
.PARAMETER PassThru
    Also returns the results as objects.
.EXAMPLE
    .\1-Test-ExchangeServers.ps1
#>
[CmdletBinding()]
param([switch]$PassThru)

. "$PSScriptRoot\Common.ps1"

if (-not (Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue)) {
    throw "Run this script in the Exchange Management Shell."
}

# Known builds as of 2026-12-29. Newer updates may exist:
# https://learn.microsoft.com/exchange/new-features/build-numbers-and-release-dates
$rtmGraphMinimum = [version]"15.2.2562.41"
$rtmFreeBusyFix = [version]"15.2.2562.57"
$rtmLatest = [version]"15.2.2562.58"
$cu1Base = [version]"15.2.2956.0"
$cu1Latest = [version]"15.2.2956.6"

$readBuild = {
    $setup = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\ExchangeServer\v15\Setup" -ErrorAction Stop
    (Get-Item (Join-Path $setup.MsiInstallPath "bin\ExSetup.exe") -ErrorAction Stop).VersionInfo.FileVersion
}

$builds = @{}
$servers = @(Get-ExchangeServer | Where-Object { "$($_.ServerRole)" -match "Mailbox" } | Sort-Object Name)
if ($servers.Count -eq 0) { throw "No Mailbox servers found." }

try { $orgMitigations = (Get-OrganizationConfig -ErrorAction Stop).MitigationsEnabled } catch { $orgMitigations = $null }
if ($orgMitigations -eq $false) {
    Add-Check WARN "Organization" "Emergency Mitigation is disabled" "" "Enable it (Set-OrganizationConfig -MitigationsEnabled `$true) or apply mitigations with EOMT. Runbook step 7."
}

foreach ($server in $servers) {
    $name = $server.Name

    # Build
    $text = $null
    try {
        if ($name -eq $env:COMPUTERNAME) { $text = & $readBuild }
        else { $text = Invoke-Command -ComputerName "$($server.Fqdn)" -ScriptBlock $readBuild -ErrorAction Stop }
    } catch {
        Add-Check WARN $name "Build could not be read" $_.Exception.Message "Read it locally on the server: (Get-Command Exsetup.exe).FileVersionInfo.FileVersion"
    }
    $build = ConvertTo-BuildVersion "$text"
    if ($build) {
        $builds[$name] = $build
        if ($build -ge $cu1Latest) { Add-Check OK $name "Build" "$text (SE CU1, December 2026 SU or newer)" }
        elseif ($build -ge $cu1Base) { Add-Check FAIL $name "Build" "$text (SE CU1 without the December SU)" "Install the latest SU for CU1 (KB5133456 or newer). Runbook step 6." }
        elseif ($build -ge $rtmLatest) { Add-Check OK $name "Build" "$text (SE RTM, December 2026 SU or newer)" "Plan SE CU1 plus its latest SU. Runbook steps 4-6." }
        elseif ($build -ge $rtmFreeBusyFix) { Add-Check WARN $name "Build" "$text (SE RTM, missing the December SU)" "Install the latest SU for SE RTM (KB5133455 or newer). Runbook step 2." }
        elseif ($build -ge $rtmGraphMinimum) { Add-Check FAIL $name "Build" "$text (Graph works, but free/busy can be wrong)" "Install the latest SU for SE RTM (KB5133455 or newer). Runbook step 2." }
        elseif ($build -ge [version]"15.2.2562.0") { Add-Check FAIL $name "Build" "$text (no Graph support)" "Install the latest SU for SE RTM (KB5133455 or newer). Runbook step 2." }
        else { Add-Check FAIL $name "Build" "$text (not Exchange SE)" "Upgrade this server to Exchange SE; older versions don't support hybrid over Graph." }
    } elseif ($text) {
        Add-Check WARN $name "Build not recognized" "$text"
    }

    # License
    if ($server.IsExchangeTrialEdition -eq $true) {
        Add-Check WARN $name "Trial edition" "" "Enter the product key. SE CU1 needs a new CU1+ key."
    }

    # Maintenance state
    foreach ($component in "ServerWideOffline", "HubTransport") {
        try {
            $state = "$((Get-ServerComponentState -Identity $name -Component $component -ErrorAction Stop).State)"
            if ($state -eq "Active") { Add-Check OK $name "$component" "Active" }
            else { Add-Check FAIL $name "$component" $state "Finish or leave maintenance mode. Runbook step 6, item 5." }
        } catch {
            Add-Check WARN $name "$component state could not be read" $_.Exception.Message
        }
    }

    # OWA mitigation (M2 covers CVE-2026-42897 and CVE-2026-145693)
    $applied = @($server.MitigationsApplied | ForEach-Object { "$_" })
    $blocked = @($server.MitigationsBlocked | ForEach-Object { "$_" })
    if ($blocked -match "^M0*2(\.|$)") {
        Add-Check FAIL $name "OWA mitigation M2 is blocked" ($blocked -join ", ") "Unblock M2 (MitigationsBlocked) or apply it with EOMT. Runbook step 7."
    } elseif ($applied -match "^M0*2(\.|$)") {
        Add-Check OK $name "OWA mitigation M2" ($applied -join ", ")
    } else {
        Add-Check WARN $name "OWA mitigation M2 is not reported" "Mitigations applied by EOMT may not appear here" "Confirm the CVE-2026-145693 mitigation with Health Checker. If missing, check the proxy (script 2) or run EOMT. Runbook step 7."
    }
    if ($server.MitigationsEnabled -eq $false) {
        Add-Check WARN $name "Emergency Mitigation is disabled on this server" "" "Enable it (Set-ExchangeServer -MitigationsEnabled `$true) or apply mitigations with EOMT. Runbook step 7."
    }
}

if (@($builds.Values | Select-Object -Unique).Count -gt 1) {
    $list = ($builds.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ", "
    Add-Check WARN "Organization" "Servers run different builds" $list "Finish the rolling update so that all DAG members run the same build."
}

# DAG
foreach ($dag in @(Get-DatabaseAvailabilityGroup)) {
    foreach ($member in @($dag.Servers | ForEach-Object { "$_" } | Sort-Object)) {
        try {
            $copies = @(Get-MailboxDatabaseCopyStatus -Server $member -ErrorAction Stop)
            $bad = @($copies | Where-Object { "$($_.Status)" -notin "Mounted", "Healthy" })
            if ($bad.Count -gt 0) {
                Add-Check FAIL $member "Database copies" (($bad | ForEach-Object { "$($_.Name): $($_.Status)" }) -join "; ") "Repair the database copies before any maintenance."
            } else { Add-Check OK $member "Database copies" "$($copies.Count) mounted or healthy" }

            # Informational: lagged copies keep a replay queue by design.
            $queued = @($copies | Where-Object { $_.CopyQueueLength -gt 10 })
            if ($queued.Count -gt 0) {
                Add-Check WARN $member "Copy queue" (($queued | ForEach-Object { "$($_.Name): $($_.CopyQueueLength)" }) -join "; ") "Wait for the copy queues to drain before maintenance."
            }
        } catch {
            Add-Check WARN $member "Database copies could not be read" $_.Exception.Message
        }

        try {
            $tests = @(Test-ReplicationHealth -Identity $member -ErrorAction Stop)
            $failed = @($tests | Where-Object { "$($_.Result)" -match "fail" })
            if ($tests.Count -eq 0) { Add-Check WARN $member "Replication health returned no results" }
            elseif ($failed.Count -gt 0) { Add-Check FAIL $member "Replication health" (($failed | ForEach-Object { "$($_.Check)" }) -join ", ") "Fix replication health before any maintenance." }
            else { Add-Check OK $member "Replication health" "$($tests.Count) tests, none failed" }
        } catch {
            Add-Check WARN $member "Replication health could not be read" $_.Exception.Message
        }

        try {
            $policy = "$((Get-MailboxServer -Identity $member -ErrorAction Stop).DatabaseCopyAutoActivationPolicy)"
            if ($policy -ne "Unrestricted") {
                Add-Check INFO $member "Activation policy" $policy "Note this activation policy: StopDagServerMaintenance.ps1 resets it to Unrestricted."
            }
        } catch {
            Add-Check WARN $member "Activation policy could not be read" $_.Exception.Message
        }
    }
}

Show-NextStep -WhenClean @(
    "Run 2-Test-Proxy.ps1 locally on every Mailbox server."
    "Check for updates newer than this script knows (builds as of 2026-12-29)."
)
if ($PassThru) { $script:Checks }
