# Exchange SE RTM: move hybrid from EWS to Graph first, then upgrade to SE CU1

Sources checked: 2026-12-29. Check for a newer SU before the maintenance window.

- **Start:** Exchange SE RTM (15.02.2562.x), dedicated hybrid app in place, EWS in EXO allowed by exception.
- **Phase A (steps 1-3):** update and verify hybrid over Microsoft Graph (already enabled), on SE RTM (**15.02.2562.57** or newer).
- **Phase B (steps 4-7):** SE CU1 + Dec26SU (**15.02.2956.6** or later).
- **Phase C (steps 8-9):** remove the EWS exception, normally after CU1 is done and validated. If CU1 is not finished by February 15, 2027, use the fallback in step 8.
- **Deadline:** EWS in Exchange Online is permanently shut down on April 1, 2027. On-premises EWS stays.

Where to run commands: **[EMS]** elevated Exchange Management Shell, **[EXO]** Exchange Online PowerShell. Replace values in `<...>`.

## Settle before you start

| Question | Why it matters |
|---|---|
| Any on-premises mailboxes with a cloud archive? | **Answered: no.** Don't enable any before EWS is removed: "Move to Archive" doesn't work over Graph (documentation dated 2026-05-07). |
| Are the servers in a DAG? | **Answered: yes.** Steps 5 and 6 are a rolling update, one member at a time. |
| Is the server used only for hybrid management? | An in-place upgrade then needs no new product key. |
| Is the tenant in the Microsoft 365 Global cloud? | Hybrid over Graph works only there. In any other cloud, don't do step 3. |
| How do servers reach the internet? | **Answered: through an HTTPS proxy.** Direct port tests don't apply; use the proxy setup in step 2. |
| Does AD use split permissions? | `PrepareAD` must be run separately. |

## Check the current state

Read-only scripts in [verify](verify/). Each one lists its checks and ends with possible next steps. Copy the whole folder, because all scripts use `Common.ps1`.

| Script | Where to run | Checks |
|---|---|---|
| `1-Test-ExchangeServers.ps1` | [EMS], once | Builds, maintenance state, DAG health, OWA mitigation |
| `2-Test-Proxy.ps1` | [EMS], locally on **every** Mailbox server | Proxy settings, Microsoft endpoints through the proxy |
| `3-Test-HybridGraph.ps1` | [EMS], once | Overrides, hybrid AppID, Auth Certificate, cloud archives |
| `4-Test-ExchangeOnlineEws.ps1` | [EXO] | EWS switch, AppID allow list |
| `5-Test-EntraHybridApp.ps1` | Microsoft Graph PowerShell | Permissions, consent, certificates, sign-ins |

Script 3 shows the AppID that scripts 4 and 5 need. If Windows blocks the copied files, run `Unblock-File .\verify\*.ps1`. The scripts can't check free/busy accuracy or the proxy log; do those by hand (step 3).

Rerun them after each phase: before the first change, after every SU or CU, and before and after removing EWS.

## 1. Secure the EWS exception (now, regardless of the upgrade)

**[EMS]** The hybrid app's AppID is `ApplicationIdentifier` on the EvoSTS object:

```powershell
Get-AuthServer | Where-Object {$_.Name -like "*evoSTS*"} | Format-List Name,ApplicationIdentifier,DomainName,Realm
```

**[EXO]** Read the current state:

```powershell
Get-OrganizationConfig | Format-List EwsEnabled,EwsApplicationAccessPolicy
Get-OrganizationConfig -RetrieveEwsOperationAccessPolicy | Format-List EwsAllowedAppIDs
```

Expected: `EwsEnabled = True` and the app's AppID is on the list. `True` with an empty list **blocks** all application EWS traffic.

**[EXO]** Only if the AppID is missing. The cmdlet writes the whole list, so this keeps the existing entries:

```powershell
$appId = "<hybrid app AppID>"
$raw = (Get-OrganizationConfig -RetrieveEwsOperationAccessPolicy).EwsAllowedAppIDs
$ids = @(@($raw) -split "," | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
$new = @($ids + $appId | Select-Object -Unique)
$ids   # save as a copy of the previous state
$new   # review before writing
Set-OrganizationConfig -EwsAllowedAppIDs ($new -join ",")
```

List changes can take up to 24 hours to apply.

## 2. Bring SE RTM up to date

**Status:** all DAG members are on 15.02.2562.57 or newer, so Graph support and the free/busy fix are already installed.

- **On .58:** skip the SU installation; do the proxy and mitigation checks.
- **On .57, CU1 within about two weeks:** you can skip KB5133455 and go straight to CU1 + KB5133456, which saves one pass through the DAG. Until then the servers lack the December security fixes.
- **On .57, CU1 later than that:** install KB5133455 now.

The proxy and mitigation checks apply in every case. Set a missing proxy value in a maintenance window, and restart that server afterwards.

1. Record the configuration with the script in step 4 (the `$out` block), and take backups.
2. One DAG member at a time, enter maintenance mode (step 5), check or set the proxy (below), install [KB5133455](https://support.microsoft.com/help/5133455) (Dec26SU for **RTM**), restart, and leave maintenance mode and validate (step 6, items 5 and 6).
3. Check the build. Expected: 15.02.2562.058.

   ```powershell
   Get-Command Exsetup.exe | ForEach-Object {$_.FileVersionInfo}
   ```

4. Do the CVE-2026-145693 mitigation check in step 7 now; don't wait for CU1.

### Outbound proxy (every Mailbox server)

Three separate settings matter:

| Setting | Used by |
|---|---|
| `InternetWebProxy` on the Exchange server object | Exchange services |
| WinHTTP proxy | EM Service (Microsoft requires both this and `InternetWebProxy`), Windows certificate checks |
| Windows (user) proxy of the account running the script | `ConfigureExchangeHybridApplication.ps1` and its browser sign-in |

Microsoft documents `InternetWebProxy` as the proxy Exchange uses to reach the internet, but doesn't explicitly confirm it for the Graph hybrid flow. The proxy log check in step 3 is therefore required.

**Proxy requirements:**

- Allow the Exchange servers **without proxy authentication**. `InternetWebProxy` takes only a URL, with no credentials.
- Allow HTTPS (443) to `login.microsoftonline.com`, `graph.microsoft.com`, `outlook.office365.com`, `autodiscover-s.outlook.com` and `officeclient.microsoft.com`.
- Allow HTTP (80) to `ctldl.windowsupdate.com` and the CRL endpoints in [Azure CA details](https://learn.microsoft.com/en-us/azure/security/fundamentals/azure-ca-details).
- Exclude `officeclient.microsoft.com` from TLS inspection (Microsoft requirement). Excluding the other Microsoft hosts too is recommended.

**1. Read the current values first.** If they are already correct, change nothing:

```powershell
Get-ExchangeServer | Format-List Name,InternetWebProxy,InternetWebProxyBypassList
netsh winhttp show proxy
```

**2. Set `InternetWebProxy` only where it is missing or wrong. [EMS]** The bypass list takes FQDNs, not wildcards, and this overwrites the existing list. Include all Exchange servers and the internal Exchange namespaces:

```powershell
$proxy  = "http://<proxy.contoso.com>:<port>"
$bypass = @(Get-ExchangeServer | ForEach-Object { $_.Fqdn }) + "<mail.contoso.com>" + "<autodiscover.contoso.com>"
Set-ExchangeServer -Identity $env:COMPUTERNAME -InternetWebProxy $proxy -InternetWebProxyBypassList $bypass
```

**3. Set WinHTTP only where it is missing or wrong**, elevated. This also overwrites the current value. Without the bypass list, internal traffic such as remote PowerShell can be sent to the proxy:

```powershell
netsh winhttp set proxy proxy-server="<proxy.contoso.com>:<port>" bypass-list="<local>;*.<ad.contoso.com>;*.<contoso.com>"
```

Leave Microsoft 365 hosts out of both bypass lists. The restart after the SU makes sure all services load the new values.

**4. Test through the proxy on every server**, in Windows PowerShell. `Test-NetConnection` tests a direct connection, so it is expected to fail here:

```powershell
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$proxy = "$((Get-ExchangeServer $env:COMPUTERNAME).InternetWebProxy)"
if (-not $proxy) { throw "InternetWebProxy is not set on this server" }
$tests = [ordered]@{
    "https://login.microsoftonline.com/common/v2.0/.well-known/openid-configuration" = 200
    "https://graph.microsoft.com/v1.0/me"                                            = 401
    "https://outlook.office365.com/EWS/Exchange.asmx"                                = 401
}
foreach ($url in $tests.Keys) {
    try   { $code = [int](Invoke-WebRequest -Uri $url -Proxy $proxy -UseBasicParsing -TimeoutSec 20).StatusCode; $msg = "" }
    catch { $code = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { 0 }; $msg = $_.Exception.Message }
    [pscustomobject]@{ OK = ($code -eq $tests[$url]); Status = $code; Expected = $tests[$url]; Url = $url; Error = $msg }
}
```

The two `401` results are correct: the request reached Microsoft without a token. `407` means the proxy wants authentication, `403` usually means it blocks the host, and `0` means no connection or a TLS error.
## 3. Verify hybrid over Graph (already enabled)

**Status:** both overrides are present in this environment, so the Graph flow was enabled earlier. Don't rerun the script unless a check below fails. Do this step in order:

1. Confirm both overrides have `Enabled=true` in `Parameters`, and check `Reason`.
2. Check the conditions, permissions and consent below.
3. Do all the tests, including the proxy log. The override shows that Graph is enabled, not that it works.

Conditions:

- [ ] All Mailbox servers are on 15.02.2562.57 or newer (contains the Graph free/busy fix)
- [ ] The tenant is in the Global cloud
- [ ] The proxy test in step 2 shows `OK = True` for every URL on **every** Mailbox server
- [ ] The account running the script has the proxy set in Windows, with `localhost` bypassed (the sign-in returns to `http://localhost:8004`)

Check the last point in the session that will run the script. The first command should return the proxy, the second should return `True`:

```powershell
[Net.WebRequest]::GetSystemWebProxy().GetProxy("https://graph.microsoft.com").AbsoluteUri
[Net.WebRequest]::GetSystemWebProxy().IsBypassed("http://localhost:8004")
```

The script finds this proxy itself. Its own Graph check counts any HTTP answer as reachable, even a proxy's `407`, so rely on the step 2 test instead.

### Was the script already run?

**[EMS]** Read-only check:

```powershell
Get-SettingOverride | Where-Object {$_.SectionName -in "ExchangeOnpremAsThirdPartyAppId","RouteThroughMSGraph"} | Format-List Name,SectionName,Parameters,Reason
Get-AuthServer | Where-Object {$_.Name -like "*evoSTS*"} | Format-List Name,ApplicationIdentifier,GraphBaseUrl,DomainName
```

| Overrides with `Enabled=true` | State | Action |
|---|---|---|
| Neither | Dedicated app not enabled on-premises | Run the script |
| Only `ExchangeOnpremAsThirdPartyAppId` | Dedicated app enabled, still on EWS | Run the script again to add Graph |
| Both | Graph flow already enabled | Don't run it again; check the permissions below, then go to Tests |

`Reason` starting with `Created by`, the script name and a timestamp shows that the script created the override. Any other text points to a manual setup, for example after HCW.

Then in Entra ID → App registrations → All applications, search for the `ApplicationIdentifier` value (default name `ExchangeServerApp-{GUID}`). Under API permissions, all of these need admin consent for Graph: `Calendars.Read`, `MailboxSettings.Read`, `MailTips.ReadBasic.All`, `ProfilePhoto.Read.All`. `full_access_as_app` is the EWS permission.

If the Graph override is on but permissions or consent are missing, hybrid features fail. Fix the permissions, or use the rollback below.

### Run the script (only if the check above says so)

Download the current [ConfigureExchangeHybridApplication.ps1](https://microsoft.github.io/CSS-Exchange/Hybrid/ConfigureExchangeHybridApplication/). **[EMS]** on a Mailbox server, Windows PowerShell 5.1, with an Application Administrator or Global Administrator account:

```powershell
.\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication
```

Confirm adding the Graph permissions, admin consent, and enabling the Graph flow. **Keep** the EWS permission at this stage. Windows Server Core, and running the script without internet access, require the split mode from the documentation. The servers still need access to Graph to use this flow.

Check the overrides:

```powershell
Get-SettingOverride | Where-Object {$_.SectionName -in "ExchangeOnpremAsThirdPartyAppId","RouteThroughMSGraph"} | Format-List Name,ComponentName,SectionName,Parameters
```

The change can take up to 60 minutes, during which free/busy may be temporarily unavailable.

### Tests

- [ ] **Free/busy accuracy:** an on-premises user looks up several EXO mailboxes. Compare with the actual calendars, including free, tentative, busy, out of office, recurring and all-day entries
- [ ] Free/busy the other way (EXO → on-premises)
- [ ] Profile photos
- [ ] MailTips: only automatic replies work over Graph
- [ ] Entra → Sign-in logs → Service principal sign-ins: successful sign-ins by the app, resource Microsoft Graph
- [ ] **Proxy log:** during a free/busy lookup, the Exchange servers connect to `graph.microsoft.com` through the proxy. Repeat for each DAG member. If the firewall shows direct attempts instead, that component ignores `InternetWebProxy`: roll back and open a Microsoft support case

> **Known issue, fixed from 15.02.2562.57:** on older builds, on-premises users of classic Outlook got incorrect free/busy for EXO mailboxes over Graph. [KB5135867](https://support.microsoft.com/en-us/servicing/exchange/server/update/2026/5135867) lists the fix in the November RTM SU (KB5133453), which KB5133455 replaces, and in the CU1 SU (KB5133456). Test it in classic Outlook anyway; if it fails, use the rollback below.

### Rollback

Remove the Graph override. Hybrid should fall back to EWS while the exception from step 1 is in place and the app has `full_access_as_app`. This is inferred from how the override works; Microsoft doesn't document it as a separate procedure, so test it in a lab.

```powershell
Get-SettingOverride | Where-Object {$_.SectionName -eq "RouteThroughMSGraph"} | Remove-SettingOverride
Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh
```

## 4. Prepare for CU1

- [ ] Tested in a non-production environment
- [ ] Tested AD and Exchange backups. **A CU can't be rolled back:** uninstalling it removes Exchange from the server
- [ ] "Exchange Server SE Standard/Enterprise CU1+" key (M365 admin center → Billing → Your products → View downloads and keys)
- [ ] Visual C++ v14 Redistributable, a supported .NET Framework and IIS URL Rewrite installed
- [ ] Remote Registry service set to Automatic
- [ ] Copy of customizations in `web.config`, `EdgeTransport.exe.config` and TLS/cipher settings. The CU can overwrite them
- [ ] ISO `ExchangeServerSE-x64-cu1.iso` (KB5086984) and the SU (KB5133456) downloaded from Microsoft

The ISO's SHA256 must be `5249893382E3118F428424AF10AD6393CEF43C0488583C0F795A60AD2CB22B13`:

```powershell
Get-FileHash "<path>\ExchangeServerSE-x64-cu1.iso" -Algorithm SHA256
```

**[EMS]** Record the configuration again (it changed in step 3):

```powershell
$out = "C:\ExchangeBackup\{0}" -f (Get-Date -Format "yyyyMMdd-HHmm")
New-Item -ItemType Directory -Path $out -Force | Out-Null
Get-ExchangeServer             | Format-List * | Out-File "$out\servers.txt"
Get-SettingOverride            | Format-List * | Out-File "$out\overrides.txt"
Get-AuthServer                 | Format-List * | Out-File "$out\authserver.txt"
Get-AuthConfig                 | Format-List * | Out-File "$out\authconfig.txt"
Get-OrganizationRelationship   | Format-List * | Out-File "$out\orgrel.txt"
Get-IntraOrganizationConnector | Format-List * | Out-File "$out\ioc.txt"
Get-HybridConfiguration        | Format-List * | Out-File "$out\hybrid.txt"
Get-SendConnector              | Format-List * | Out-File "$out\send.txt"
Get-ReceiveConnector           | Format-List * | Out-File "$out\receive.txt"
Get-ExchangeCertificate        | Format-List Thumbprint,Subject,Services,NotAfter | Out-File "$out\certs.txt"
Get-PopSettings                | Format-List * | Out-File "$out\pop.txt"
Get-ImapSettings               | Format-List * | Out-File "$out\imap.txt"
Get-DatabaseAvailabilityGroup -Status | Format-List * | Out-File "$out\dag.txt"
Get-MailboxServer              | Format-List Name,DatabaseCopyAutoActivationPolicy | Out-File "$out\activation.txt"
Get-MailboxDatabase            | Format-List Name,Server,ActivationPreference | Out-File "$out\databases.txt"
```

Also run [Health Checker](https://aka.ms/ExchangeHealthChecker) and keep the report as a baseline.

### Active Directory

From SE RTM you need `PrepareAD`, but not `PrepareSchema`. With shared permissions, Setup can do it if the account has the rights. With split permissions, run it separately from the ISO drive:

```powershell
E:\Setup.exe /PrepareAD /IAcceptExchangeServerLicenseTerms_DiagnosticDataOFF
```

Wait for AD replication before upgrading the first server (`repadmin /replsummary`).

## 5. DAG maintenance mode (one member at a time)

Order: internet-facing members, other members, Edge last. Finish and validate one member before starting the next. Different builds in a DAG are acceptable only during the rolling update, so don't leave the DAG mixed for long.

Run everything in **[EMS]** on the member being updated, because `Restart-Service` acts on the local server.

**Check first.** Stop if any copy is not `Mounted` or `Healthy`, if queues are growing, or if the remaining members can't carry the load and keep cluster quorum:

```powershell
$s = $env:COMPUTERNAME
Get-MailboxDatabaseCopyStatus * | Format-Table Name,Status,CopyQueueLength,ReplayQueueLength,ContentIndexState -AutoSize
Test-ReplicationHealth -Identity $s
Get-ClusterNode | Format-Table Name,State
```

**Note the activation policy.** `StopDagServerMaintenance.ps1` always sets it to `Unrestricted`:

```powershell
Get-MailboxServer $s | Format-List DatabaseCopyAutoActivationPolicy
```

**Enter maintenance:**

```powershell
Set-ServerComponentState $s -Component HubTransport -State Draining -Requester Maintenance
Restart-Service MSExchangeTransport
Set-Location $ExScripts
.\StartDagServerMaintenance.ps1 -ServerName $s -MoveComment Maintenance -PauseClusterNode
Redirect-Message -Server $s -Target "<FQDN of another DAG member>"
Set-ServerComponentState $s -Component ServerWideOffline -State Inactive -Requester Maintenance
```

**Confirm before installing anything:**

```powershell
Get-ServerComponentState $s | Format-Table Component,State -AutoSize
Get-MailboxServer $s | Format-List DatabaseCopyAutoActivationPolicy
Get-MailboxDatabaseCopyStatus -Server $s | Where-Object {$_.Status -eq "Mounted"}
Get-ClusterNode $s | Format-List Name,State
Get-Queue -Server $s
```

Expected: only `Monitoring` and `RecoveryActionsEnabled` active, policy `Blocked`, no mounted databases, node `Paused`, queues empty (shadow queues can be ignored).

Then restart the server to finish any pending Windows updates before running Setup.

## 6. CU1 and the SU

1. Install CU1 from an elevated prompt. Give the full path to `Setup.exe`; without it, Setup can wrongly report success:

   ```powershell
   E:\Setup.exe /Mode:Upgrade /IAcceptExchangeServerLicenseTerms_DiagnosticDataOFF /ProductKey:"<SE CU1+ key>"
   ```

   Omit `/ProductKey` on a server used only for hybrid management.
2. Restart the server.
3. Install the latest SU for **CU1** (KB5133456 at minimum). The RTM package is a different one. This SU fixes incorrect free/busy over Graph.
4. Restart the server and check the build. Expected: 15.02.2956.006 or later.

   ```powershell
   Get-Command Exsetup.exe | ForEach-Object {$_.FileVersionInfo}
   ```

5. **[EMS]** Leave maintenance mode, on the updated member:

   ```powershell
   $s = $env:COMPUTERNAME
   Set-ServerComponentState $s -Component ServerWideOffline -State Active -Requester Maintenance
   Set-Location $ExScripts
   .\StopDagServerMaintenance.ps1 -ServerName $s
   Set-ServerComponentState $s -Component HubTransport -State Active -Requester Maintenance
   Restart-Service MSExchangeTransport
   ```

   Only if the policy you noted in step 5 was not `Unrestricted`:

   ```powershell
   Set-MailboxServer $s -DatabaseCopyAutoActivationPolicy "<noted value>"
   ```

6. Validate this member before moving to the next one:

   ```powershell
   Test-ServiceHealth
   Get-ServerComponentState $s | Format-Table Component,State -AutoSize
   Test-ReplicationHealth -Identity $s
   Get-ClusterNode | Format-Table Name,State
   Get-MailboxDatabaseCopyStatus * | Format-Table Name,Status,CopyQueueLength,ReplayQueueLength,ContentIndexState -AutoSize
   Get-ExchangeServer | Format-Table Name,Edition,AdminDisplayVersion,IsExchangeTrialEdition -AutoSize
   ```

   Wait until all copies are `Healthy` or `Mounted` and the copy and replay queues are back to normal (lagged copies keep a replay queue by design).

   If a failed update leaves components inactive, Microsoft's fix is:

   ```powershell
   Set-ServerComponentState $s -Component ServerWideOffline -State Active -Requester Functional
   Set-ServerComponentState $s -Component Monitoring -State Active -Requester Functional
   Set-ServerComponentState $s -Component RecoveryActionsEnabled -State Active -Requester Functional
   ```

7. After the last member, rebalance the databases if needed:

   ```powershell
   Set-Location $ExScripts
   .\RedistributeActiveDatabases.ps1 -DagName "<DAG>" -BalanceDbsByActivationPreference
   ```

Final checks:

- [ ] Mail flows both ways, including between on-premises and EXO
- [ ] OWA, Outlook, ActiveSync
- [ ] POP/IMAP certificates match the record from step 4
- [ ] Both hybrid overrides from step 3 are still present
- [ ] Free/busy over Graph works, and the accuracy test from step 3 passes again
- [ ] Health Checker shows no new problems

## 7. Check the OWA mitigation (CVE-2026-145693)

It is being actively exploited. Microsoft's post, updated 2026-12-10, has no permanent fix yet, so CU1 + Dec26SU does not remove it. Confirm the mitigation is applied on **every** server:

```powershell
Get-OrganizationConfig | Format-List MitigationsEnabled
Get-ExchangeServer | Format-List Name,MitigationsEnabled,MitigationsApplied,MitigationsBlocked
```

Without EM Service, use [EOMT](https://aka.ms/UnifiedEOMT): `.\EOMT.ps1 -CVE "CVE-2026-145693"`. Side effects: OWA calendar printing doesn't work, and inline images and published calendars may fail.

## 8. Remove EWS (after CU1 and 1–2 weeks of stable operation)

### February fallback: CU1 is late

Waiting for CU1 is a precaution, not a technical requirement: SE RTM from 15.02.2562.57 already supports Graph. If CU1 is not on all members by **February 15, 2027**, remove EWS on RTM instead of waiting. That leaves time to find hidden dependencies while EWS can still be turned back on. The dates are planning targets; only April 1, 2027 is Microsoft's.

Conditions:

- [ ] All Mailbox servers are on 15.02.2562.57 or newer, with the latest RTM SU
- [ ] All tests in step 3 pass, including Graph traffic in the proxy log for every DAG member
- [ ] Hybrid over Graph has been stable for 1-2 weeks
- [ ] The archive query below returns no mailboxes

Use the commands below, but in this order, because the allow-list change is easier to undo:

1. Remove the hybrid app's AppID from `EwsAllowedAppIDs`. Keep a copy of the previous list.
2. Wait at least 24 hours for the change to apply, then repeat the step 3 tests and run normally for a week.
3. If something fails, put the AppID back (step 1 commands, up to 24 hours to apply), find what still uses EWS, and fix it.
4. If all is well, remove the EWS permission from the app. Aim to finish by mid-March 2027.

CU1 is still needed afterwards: Microsoft says hybrid organizations should run the latest CU to be supported. Repeat the step 3 tests after CU1. From April 1, 2027, rolling back to EWS is no longer possible.

### Standard removal

This environment has no cloud archives, so the hybrid app can go Graph-only. **[EMS]** Confirm just before removing the permission; the result should be empty:

```powershell
Get-Mailbox -ResultSize Unlimited | Where-Object {$_.ArchiveDomain} | Format-Table DisplayName,ArchiveDomain,ArchiveStatus
```

If it returns any mailbox, stop: its archive still depends on EWS. Otherwise:

```powershell
.\ConfigureExchangeHybridApplication.ps1 -RemoveApiPermissions "EWS"
```

**[EXO]** Then remove the app's AppID from the list:

```powershell
$appId = "<hybrid app AppID>"
$raw = (Get-OrganizationConfig -RetrieveEwsOperationAccessPolicy).EwsAllowedAppIDs
$ids = @(@($raw) -split "," | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
$new = @($ids | Where-Object { $_ -ne $appId })
$new   # review before writing
Set-OrganizationConfig -EwsAllowedAppIDs ($new -join ",")
```

Any remaining AppIDs are other applications. Each must be off EWS before April 1, 2027. If nothing remains, run `Set-OrganizationConfig -EwsEnabled $false` instead of writing an empty list.

## 9. Cleanup and upkeep

- Once all servers use the dedicated app, clear the certificates from the shared service principal (Global Administrator):

  ```powershell
  .\ConfigureExchangeHybridApplication.ps1 -ResetFirstPartyServicePrincipalKeyCredentials
  ```

- Repeat this after every HCW run with the "OAuth, Intra Organization Connector and Organization Relationship" option.
- After replacing the Auth Certificate, run the script with `-UpdateCertificate`.

## 10. Optional: OAuth for mailbox migrations (MRS)

A separate project with a **separate** Entra ID app. It replaces Basic Auth on the migration endpoint and isn't needed to move free/busy to Graph. SE CU1 meets the requirements. The load balancer needs cookie-based session affinity. [Instructions](https://learn.microsoft.com/en-us/exchange/hybrid-deployment/oauth-migration-endpoint).

## Sources

- [SE CU1 announcement](https://techcommunity.microsoft.com/blog/exchange/released-exchange-subscription-edition-se-cumulative-update-1/4581076), [KB5086984](https://support.microsoft.com/help/5086984), [SU KB5133456](https://support.microsoft.com/help/5133456)
- [CU1 prerequisites](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/prerequisites), [product key](https://learn.microsoft.com/exchange/plan-and-deploy/upgrade-to-exchange-server-se-cu1), [installing a CU](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/install-cumulative-updates)
- [DAG maintenance](https://learn.microsoft.com/en-us/exchange/high-availability/manage-ha/manage-dags)
- [Dedicated hybrid app and Graph](https://learn.microsoft.com/en-us/exchange/hybrid-deployment/deploy-dedicated-hybrid-app)
- [EwsAllowedAppIDs](https://techcommunity.microsoft.com/blog/exchange/introducing-ewsallowedappids-preparing-for-the-final-phase-of-ews-retirement/4529471), [EWS shutdown timeline](https://techcommunity.microsoft.com/blog/exchange/exchange-online-ews-your-time-is-almost-up/4492361)
- [CVE-2026-145693](https://techcommunity.microsoft.com/blog/exchange/addressing-the-exchange-server-december-2026-vulnerability-cve-2026-145693/4579588)
