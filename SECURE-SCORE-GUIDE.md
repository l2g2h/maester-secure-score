# Guide to this fork: Secure Score reporting and added checks

This repository is a fork of [Maester](https://github.com/maester365/maester). It adds Microsoft Secure Score to a
Maester run and writes it as Word documents. It also carries checks that are still waiting for review in the Maester
project.

This page is the one place that explains the fork from setup to finished documents. Maester's own
[README](./README.md) and documentation describe Maester itself and are left as upstream wrote them.

**How to read the status marks.** Each step says whether it has been done for real:

- **Verified**: done and checked, and the step says how.
- **Not yet verified**: written from the code and Maester's documentation, not yet run end to end. Expect corrections.

## Commands at a glance

Everything below is explained further down. `$repo` is the clone; run from a working folder for the tenant.

```powershell
$repo = "$HOME\M365Tools\repos\maester-secure-score"

# Update the clone before a run.
git -C $repo checkout main; git -C $repo pull

# Secure Score only: about two minutes, one read permission, three Word documents.
& "$repo\Invoke-SecureScoreReport.ps1" -ScoreOnly

# The same for a client tenant: send no usage telemetry.
& "$repo\Invoke-SecureScoreReport.ps1" -ScoreOnly -DisableTelemetry

# Everything: all of Maester's checks plus Secure Score; adds the "Maester findings" document.
# Signs in to every service (Graph, Azure, Exchange Online, Security & Compliance, Teams, SharePoint Online, Dataverse).
& "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry

# The same, signing in to the named services only (Graph is always included).
& "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry -Service Graph, ExchangeOnline

# SharePoint Online needs the client ID of your PnP PowerShell app registration.
& "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry -SharePointClientId '<client ID>'

# Also the Azure secure score and the Defender for Endpoint scores (HTML report only; not yet run against a tenant).
& "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry -IncludeAzureScore -IncludeDefenderScore

# With your name, cover picture and colour, for a named client.
& "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry -BrandingFile "$HOME\M365Tools\branding\branding.json" -PreparedFor 'Fabrikam'

# A second run from the same folder compares itself with the run before it: the technical action list
# then starts with "Changes since <date>". To pick the earlier run yourself, or to switch it off:
& "$repo\Invoke-SecureScoreReport.ps1" -ScoreOnly -CompareWith .\Output\<earlier date-time>\TestResults-<date-time>.json
& "$repo\Invoke-SecureScoreReport.ps1" -ScoreOnly -NoComparison

# Troubleshooting: show every message.
& "$repo\Invoke-SecureScoreReport.ps1" -ScoreOnly -Detailed

# Write the documents again from a results file, without running anything.
Import-Module "$repo\powershell\Maester.psd1" -Force
Export-MtWordReport -Path .\Output\<date-time>\TestResults-<date-time>.json
```

```powershell
# A Word document from a run of the Copilot readiness pack (see section 10).
Export-MtWordReport -CopilotResultsPath "$HOME\M365Tools\runs\copilot\Fabrikam\Output\<date-time>\results.json" -PreparedFor 'Fabrikam'
```

Output lands in `.\Output\<date-time>\` under the folder you run from: Maester's HTML report (open it for the
Microsoft scores page), the results file, and the Word documents.

## The quick way

One script does steps 3 to 7 below: it checks the requirements, loads the fork, signs in, runs Maester with Secure
Score turned on and writes the Word documents.

```powershell
# Once: a folder for the tools, with the clones in one place and the results in another.
$root = "$HOME\M365Tools"
mkdir "$root\repos", "$root\runs\secure-score", "$root\branding" -Force
git clone https://github.com/l2g2h/maester-secure-score "$root\repos\maester-secure-score"

# For each tenant: a folder of its own, then run from inside it.
mkdir "$root\runs\secure-score\Fabrikam" -Force
cd "$root\runs\secure-score\Fabrikam"
& "$HOME\M365Tools\repos\maester-secure-score\Invoke-SecureScoreReport.ps1" -ScoreOnly
```

Everything lands in `.\Output\<date-time>\` under the folder you run it from: Maester's report and results file, and
the three Word documents.

### Everything in one paste

One block for a PC that may have nothing set up yet. Paste it into a new PowerShell 7 window. It allows scripts to
run in that window only, checks the PowerShell version, installs Git with winget when it is missing, clones the fork
or updates it, runs the full assessment with a log, and opens the output folder. Set the two values at the top first.

```powershell
& {
    $tenantFolder = 'Fabrikam'          # a folder name for this tenant's results
    $sharePointClientId = ''            # client ID of your PnP PowerShell app registration; leave empty to skip SharePoint Online
    $repo = "$HOME\M365Tools\repos\maester-secure-score"
    $run  = "$HOME\M365Tools\runs\secure-score\$tenantFolder"

    # 1. Allow scripts to run, in this window only
    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force

    # 2. PowerShell 7.4 or later
    if ($PSVersionTable.PSVersion -lt [version]'7.4') {
        Write-Warning "This is PowerShell $($PSVersionTable.PSVersion). Open PowerShell 7.4 or later (pwsh) and paste again."
        return
    }

    # 3. Git: install it with winget when it is missing
    if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
        Write-Host 'Git was not found. Installing it with winget...'
        winget install --id Git.Git -e --source winget --accept-source-agreements --accept-package-agreements
        $env:Path = [Environment]::GetEnvironmentVariable('Path', 'Machine') + ';' + [Environment]::GetEnvironmentVariable('Path', 'User')
        if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
            Write-Warning 'Git is still not available. Install it from https://git-scm.com/downloads, open a new PowerShell 7 window and paste again.'
            return
        }
    }

    # 4. Get the fork, or update it
    if (Test-Path "$repo\.git") {
        git -C $repo checkout main
        git -C $repo pull
    } else {
        New-Item -ItemType Directory -Force -Path (Split-Path $repo) | Out-Null
        git clone https://github.com/l2g2h/maester-secure-score $repo
    }
    if (-not (Test-Path "$repo\Invoke-SecureScoreReport.ps1")) {
        Write-Warning "The fork is not in $repo. Check the git messages above."
        return
    }

    # 5. Run the assessment, with a log
    New-Item -ItemType Directory -Force -Path $run | Out-Null
    Set-Location $run
    $log = Join-Path $run "full-run-$(Get-Date -Format yyyyMMdd-HHmmss).log"
    $options = @{ DisableTelemetry = $true }
    if ($sharePointClientId) { $options.SharePointClientId = $sharePointClientId }
    Start-Transcript -Path $log
    try { & "$repo\Invoke-SecureScoreReport.ps1" @options } finally { Stop-Transcript }

    # 6. Open the newest output folder
    $newest = Get-ChildItem "$run\Output" -Directory -ErrorAction SilentlyContinue | Sort-Object Name | Select-Object -Last 1
    if ($newest) { explorer $newest.FullName; Write-Host "Output: $($newest.FullName)" }
    Write-Host "Log:    $log"
}
```

- **Scripts allowed in this window only.** `Set-ExecutionPolicy -Scope Process` changes nothing on the computer; the
  setting ends when the window is closed
  ([Set-ExecutionPolicy](https://learn.microsoft.com/powershell/module/microsoft.powershell.security/set-executionpolicy)).
  Where a Group Policy sets the execution policy, that policy wins and the script must be allowed there.
- **Git through winget.** winget is part of Windows 11 and current Windows 10
  ([winget](https://learn.microsoft.com/windows/package-manager/winget/)). On a PC without it, or on Linux and
  macOS, install Git from [git-scm.com](https://git-scm.com/downloads) first.
- **A new window for every run.** The sign-in libraries of the different services clash when one window is reused.

### Running it in a client's tenant

What leaves the PC during a run, and how to turn each part off:

| What | Where it goes | How to turn it off |
|---|---|---|
| Maester's usage telemetry | `api.maester.dev` and PostHog, run by the Maester project | `-DisableTelemetry`, or `$env:MAESTER_DISABLE_TELEMETRY = '1'` for every Maester command in the window (that also covers `Install-MtPack`). The script prints "Usage telemetry: off" in step 4 |
| Maester's check for a newer version | PowerShell Gallery; it asks for the latest version number and sends nothing about the tenant | Not switched off by this script. `Invoke-Maester` has `-SkipVersionCheck` for a run by hand |
| Module installs | PowerShell Gallery | Install the modules beforehand and add `-SkipInstall` |
| PowerShell's own telemetry | Microsoft | Set `POWERSHELL_TELEMETRY_OPTOUT` to `1` before PowerShell starts ([about_Telemetry](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_telemetry)); setting it inside an open window is too late |
| Azure PowerShell's data collection | Microsoft | `Disable-AzDataCollection`, once per user on the PC ([Disable-AzDataCollection](https://learn.microsoft.com/powershell/module/az.accounts/disable-azdatacollection)) |
| The reads themselves | The client's own tenant, through Microsoft's services | This is the assessment |

Not looked into: whether the Exchange Online, Teams and PnP PowerShell modules send usage data of their own.

The results stay on the PC that ran it, in the run's `Output` folder. They hold the client's tenant name, tenant ID,
user names and settings: keep them out of any repository.

**Which account.** The run only reads. Two ways to sign in:

- **A Global Administrator** (or an account that activates the role for the run). Simplest, and every check can
  read its setting, so nothing is "Not assessed". At the first Microsoft Graph sign-in the consent page for
  "Microsoft Graph Command Line Tools" appears: leave "Consent on behalf of your organization" unticked, so the
  permissions are granted for that one account and not for everyone in the tenant. Afterwards the grant can be
  taken away again (section 5 has the click path).
- **A read-only assessment account** (Global Reader plus the reader roles the services need). Nothing with write
  access is used, which is what most clients prefer; a Global Administrator approves the permissions once for
  that account (section 5), and a few checks that need more than reader rights are listed as "Not assessed".

Either way: a new PowerShell 7 window, the same account at every sign-in prompt, and roles from Privileged
Identity Management activated before the window is opened.

```powershell
# In a new PowerShell 7 window. Signs in to every service except SharePoint Online, which needs a PnP PowerShell
# app registration in the client's own tenant (-SharePointClientId).
$env:MAESTER_DISABLE_TELEMETRY = '1'
& "$HOME\M365Tools\repos\maester-secure-score\Invoke-SecureScoreReport.ps1" -DisableTelemetry -PreparedFor 'Fabrikam'
```

*The table is from the code of this fork and Microsoft's documentation; the Global Administrator route has not
been run against a tenant from this fork (the verified full runs used a read-only account and, earlier, an
administrator account for Microsoft Graph only).*

**Suggested folders.** Nothing depends on these names; they keep clones and client results apart, and give each
tool a PowerShell window of its own, started in its `runs` folder.

```text
M365Tools\
  repos\                         clones from GitHub; no results in here
    maester-secure-score\
  runs\
    secure-score\<tenant>\Output\<date-time>\     one folder per tenant, one sub-folder per run
  branding\                      your cover picture and branding file
```

| Option | What it does |
|---|---|
| `-ScoreOnly` | Runs only the Secure Score check and signs in asking for `SecurityEvents.Read.All` alone. Fast, and the fewest permissions. Leave it out to run all of Maester's tests. |
| `-BrandingFile`, `-PreparedBy`, `-PreparedFor` | Your name, cover picture and colour, as in [section 7](#7-write-the-word-documents) |
| `-Audience` | Which documents to write: `Executive`, `Technical`, `Implementation`, `Findings` |
| `-OutputRoot` | The folder that gets a new sub-folder for each run. By default `Output` under the folder you run from |
| `-ConfigPath` | A `maester-config.json` to use for the run. By default the one in the folder you run from, when there is one. Secure Score is turned on for the run whatever the file says |
| `-Service` | Which services a full run signs in to. Default `All`: Graph, Azure, ExchangeOnline, SecurityCompliance, Teams, SharePointOnline, Dataverse. Name one or more to sign in to those only (`-Service Graph, SharePoint`; `Exchange` and `SharePoint` are accepted as short names). Graph is always included. Each service opens its own sign-in; one that cannot be connected is reported, its checks are skipped, and the run carries on. Ignored with `-ScoreOnly` |
| `-SharePointClientId` | The client ID of the Entra app registration PnP PowerShell signs in with. Without it SharePoint Online is left out. See [Register an application for PnP PowerShell](https://pnp.github.io/powershell/articles/registerapplication.html) |
| `-GraphClientId`, `-TenantId` | Sign in to Microsoft Graph through your own app registration instead of Microsoft's shared one, so an administrator can approve its permissions once in the portal ([section 5](#5-sign-in)) |
| `-SkipConnect` | Uses a session you already signed in, for example with your own app registration |
| `-SkipInstall` | Does not install a missing module; stops and says what is missing |
| `-Detailed` | Also shows every message Maester and the sign-in write. Without it you see five numbered steps and their results |
| `-DisableTelemetry` | Sends no usage telemetry for this run (see below). **Use it for client tenants.** |
| `-CompareWith` | The results file of an earlier run to compare with. Without it the script uses the newest earlier run of the same tenant under the output folder |
| `-NoComparison` | Does not compare with an earlier run |
| `-IncludeAzureScore` | Off by default. Adds the Azure secure score of Defender for Cloud, per subscription, to the results and the HTML report |
| `-IncludeDefenderScore` | Off by default. Adds the Defender for Endpoint exposure score and Microsoft Secure Score for Devices to the results and the HTML report |

`Get-Help "$HOME\M365Tools\repos\maester-secure-score\Invoke-SecureScoreReport.ps1" -Full` lists everything.

**Usage telemetry.** Maester sends usage telemetry for every run, and this fork leaves that as the Maester project
has it. `Write-Telemetry` in the module documents what is sent: a start and an end event to `api.maester.dev` with
a random installation ID, the Maester and PowerShell versions, the operating system, the result counts and a hash of
the tenant ID; and, at the start, one event to PostHog that carries the tenant ID itself. No tenant name, user or
result detail is sent. To send nothing, add `-DisableTelemetry`, or set the environment variable
`MAESTER_DISABLE_TELEMETRY` to `1` for every Maester command in the session.

**For a client tenant, add `-DisableTelemetry`.** The tenant ID is the client's, and the start event sends it
unhashed. The usual client command is therefore:

```powershell
& "$HOME\M365Tools\repos\maester-secure-score\Invoke-SecureScoreReport.ps1" -ScoreOnly -DisableTelemetry
```

**The Azure and Defender for Endpoint scores.** Both are off unless you add their switch. They are read through
an Azure sign-in, not Microsoft Graph, so the script checks for the `Az.Accounts` module (and installs it when
missing) and opens a second sign-in window when there is no Azure session.

- `-IncludeAzureScore` needs Reader on the subscriptions. It reads the score of each subscription from Azure
  Resource Graph and combines them with Defender for Cloud's weights
  ([Secure score in Defender for Cloud](https://learn.microsoft.com/azure/defender-for-cloud/secure-score-security-controls)).
- `-IncludeDefenderScore` needs permission to read the Defender Vulnerability Management score. It reads the
  [exposure score](https://learn.microsoft.com/defender-endpoint/api/get-exposure-score) and the
  [device secure score](https://learn.microsoft.com/defender-endpoint/api/get-device-secure-score) from the
  Defender API with a token the Azure session requests.

They appear in the HTML report's Microsoft scores page and in the results file, not in the Word documents. A score
that cannot be read shows as "Not connected" or "Not authorized" with the reason, never as zero. A run that did not
ask for the Azure or Defender for Endpoint scores shows no card for them on the "Microsoft scores" page.

*Not yet verified: neither switch has run against a real tenant. Built from Microsoft's documentation and tested
with made-up data. Whether Microsoft accepts the Azure session's token for the Defender API is the least certain
part.*

*Verified on a Windows PC against a real test tenant (2026-12-08), four runs: `-ScoreOnly` (101 seconds, three
documents); a full run of Maester's checks with Microsoft Graph only (438 seconds, four documents, the comparison
with the earlier run found by itself); a full run that signs in to every service (648 seconds); and the same full
run signed in as a read-only assessment account that is not an administrator, with `-SharePointClientId` (654
seconds, 938 checks). In that last run Microsoft Graph, SharePoint Online, Azure, Exchange Online and Teams
connected in the order the script uses; Security & Compliance failed in the Windows sign-in window and connected
through the browser retry; Dataverse was skipped because the tenant has no Copilot Studio environment. The first
load of the module took over a minute there; Maester's contributing guide suggests excluding the clone's folder from
antivirus scanning when loading is slow. Not yet verified: the module installs (the modules were already in place),
Dataverse, and `-GraphClientId`.*

Run a full run in a new PowerShell 7 window, before any other sign-in command. The sign-in libraries of the
services clash when they are loaded in the wrong order: if Az.Accounts or PnP.PowerShell has already been used in
the window, Microsoft Graph can fail to sign in with "Method not found ...
InteractiveBrowserCredential.AuthenticateAsync", and PnP.PowerShell fails with "Method not found ...
PnP.Framework.AuthenticationManager" when the Azure, Exchange Online or Teams module was loaded before it. The
script therefore signs in to Microsoft Graph first and on its own, to SharePoint Online second, and to the rest
after that, and it stops with this advice when Graph does not sign in.

Security & Compliance prints "Error Acquiring Token ... Operation did not start in the allotted time" when the
Windows sign-in window does not open in time; the script then opens a browser tab for it. That is the retry
working, not a failure.

If the script warns that the services are signed in with different accounts, sign out first and run again, so the
whole assessment is read as one account:

```powershell
Disconnect-MgGraph; Disconnect-AzAccount; Disconnect-ExchangeOnline -Confirm:$false
```

A read-only assessment account cannot read every setting. In the verified run four checks ended in an error for
that reason; the documents list them as "Not assessed" ([section 8](#8-what-each-document-is-for)).

The rest of this page explains each step, for when you want to do them one at a time.

## Contents

1. [What this fork adds](#1-what-this-fork-adds)
2. [What you need](#2-what-you-need)
3. [Get the fork and load it](#3-get-the-fork-and-load-it)
4. [Turn Secure Score on](#4-turn-secure-score-on)
5. [Sign in](#5-sign-in)
6. [Run Maester](#6-run-maester)
7. [Write the Word documents](#7-write-the-word-documents)
8. [What each document is for](#8-what-each-document-is-for)
9. [The added checks](#9-the-added-checks)
10. [The Copilot readiness pack](#10-the-copilot-readiness-pack)
11. [What has been verified](#11-what-has-been-verified)
12. [Keeping the fork in step with Maester](#12-keeping-the-fork-in-step-with-maester)
13. [What never goes into this repository](#13-what-never-goes-into-this-repository)
14. [Where the details are](#14-where-the-details-are)

## 1. What this fork adds

| Addition | What it does | State |
|---|---|---|
| Secure Score in the results | A run can add the tenant's Microsoft Secure Score to its results: the score, up to 90 days of history, the score per category, Microsoft's averages for similar organizations, and every improvement action with Microsoft's remediation text. Off by default. | Merged here |
| One result per Secure Score action | Check MT.1264, copied unchanged from a pull request in the Maester project | Merged here |
| Microsoft scores in the HTML report | When a run includes Secure Score, Maester's HTML report shows it: a section on the overview and a "Microsoft scores" page with the comparison to similar organizations, the trend, the score per category, the open actions by product and every open action, each opening its Maester result. The Azure secure score and the Defender for Endpoint exposure and device scores are off by default and have their own switches; a source that is off gets no card, and one that was asked for and could not be read shows its status and the reason. A run without the scores shows nothing. | Merged here |
| Azure secure score and Defender for Endpoint scores | Two more scores for the results and the HTML report, each off unless asked for: the Defender for Cloud secure score per subscription, and the Defender for Endpoint exposure score and device score | Merged here. Not yet run against a tenant |
| `Export-MtWordReport` | Writes Word documents from a run: for Secure Score an executive summary, a technical action list and an implementation plan; and "Maester findings", the failed checks and the checks to investigate | Merged here |
| `Invoke-SecureScoreReport.ps1` | One command that checks what is needed, signs in, runs Maester and writes the documents (see "The quick way") | Merged here |
| Defender for Endpoint, Entra ID Protection and Intune checks | Ten checks copied from pull requests in the Maester project | Merged here |
| Copilot readiness pack | A separate add-on in its own repository; see section 10. `Export-MtWordReport -CopilotResultsPath` writes "Copilot readiness.docx" from its results | In progress there |


## 2. What you need

- **PowerShell 7.4 or later**, on Windows, Linux or macOS.
- **The Microsoft.Graph.Authentication module**, version 2.27.0 or later:

  ```powershell
  Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
  ```

- **For a full run, the module of each service it signs in to**: Az.Accounts (Azure and Dataverse),
  ExchangeOnlineManagement (Exchange Online and Security & Compliance), MicrosoftTeams, and PnP.PowerShell
  (SharePoint Online, only with `-SharePointClientId`). The run script installs a missing one for the current user
  unless `-SkipInstall` is given; a module that cannot be installed does not stop the run, its checks are skipped.
- **Git**, to get the fork. The block under "Everything in one paste" installs it when it is missing.
- **An account that can read Secure Score.** Microsoft Graph needs the `SecurityEvents.Read.All` permission for it,
  and the Security Reader role is enough to read the score
  ([List secureScores](https://learn.microsoft.com/graph/api/security-list-securescores)). Granting the permission
  to the sign-in application the first time may need an administrator's consent.
- **Microsoft Word is not needed** to write the documents, only to open them.

## 3. Get the fork and load it

*Verified on a Windows PC: cloned, loaded by path and run. The first load took over a minute there.*

```powershell
git clone https://github.com/l2g2h/maester-secure-score
Import-Module ./maester-secure-score/powershell/Maester.psd1 -Force
```

Load it by path, as shown. If the released Maester module is also installed, `Import-Module Maester` would load that
one, which does not have these additions.

To update later:

```powershell
cd ./maester-secure-score
git pull
Import-Module ./powershell/Maester.psd1 -Force
```

## 4. Turn Secure Score on

A run reads Secure Score only when its configuration asks for it. Make a working folder for the run, outside the
clone, and put a file named `maester-config.json` in it:

```json
{
  "GlobalSettings": {
    "MicrosoftScores": [ "SecureScore" ]
  }
}
```

Keep one working folder per tenant. The results are written beneath it, so they stay apart and out of the clone.

The list takes two more values, each read only when it is there: `AzureSecureScore` (the Defender for Cloud secure
score per subscription) and `DefenderForEndpoint` (the exposure score and the device score). Both need an Azure
session; see "The quick way" for what they read and what they need.

*Verified by unit tests: without this setting a run does not read the score. Verified in a real run through the run
script, which adds the setting itself. Not yet verified: a run that takes the setting from this file, and the two
other values against any tenant.*

## 5. Sign in

*The run script's own sign-in is verified (see "The quick way"). Signing in by hand as below, and then running
`Invoke-Maester` yourself, is not yet verified end to end.*

**Interactive.** The preview scopes include `SecurityEvents.Read.All`:

```powershell
Connect-Maester -IncludePreview
```

**With your own app registration.** Give the app the permissions Maester lists, plus `SecurityEvents.Read.All`, then
connect with it. See [Connect-Maester](./website/docs/connect-maester/readme.md) and
[Connect-MgGraph authentication](https://learn.microsoft.com/powershell/microsoftgraph/authentication-commands) for
certificates, secrets and managed identities.

If the session does not hold the permission, the run still completes. It just has no Secure Score.

**For the Azure secure score and the Defender for Endpoint scores**, also connect to Azure:
`Connect-Maester -Service Graph, Azure -IncludePreview`. Without an Azure session those two show as "Not
connected" and everything else works.

### "Need admin approval" at the Microsoft Graph sign-in

When the account that runs the assessment is not an administrator, the first sign-in window can show a page titled
**Need admin approval**, naming the application **Microsoft Graph Command Line Tools** (Microsoft Corporation) and
saying it "needs permission to access resources in your organization that only an admin can grant". The page offers
"Have an admin account? Sign in with that account" and "Return to the application without granting consent".

![The "Need admin approval" page for Microsoft Graph Command Line Tools](docs/images/need-admin-approval.png)

There are two ways to deal with it. Both need a Global Administrator once per tenant.

**Way 1: approve Microsoft's shared application for the assessment account, with a command.**

This is expected. The checks read through Microsoft's own Graph PowerShell sign-in application, and most of the
permissions they ask for can only be approved by an administrator. An administrator who signed in earlier approved
them for that administrator alone, not for the assessment account. Do not sign in with the admin account on that
page: the run would then use the admin account. Close the page, and have a Global Administrator approve the
permissions for the assessment account once. After that the assessment account signs in without this page.

The commands below approve Maester's read permissions (all of them read-only) for one account only, which is the
narrowest approval that works. This is Microsoft's documented method for
[granting delegated permissions with Microsoft Graph PowerShell](https://learn.microsoft.com/entra/identity/enterprise-apps/grant-admin-consent#grant-admin-consent-for-delegated-permissions-using-microsoft-graph-powershell),
with `consentType` set to `Principal` (one user) instead of `AllPrincipals` (every user). Microsoft's page warns that
a permission granted this way takes effect immediately, without a confirmation screen. An approval does not give the
account any right it does not already hold through its roles; it only lets the sign-in application act for it.

```powershell
# Run once per tenant, signed in as a Global Administrator. Set the account that will run the assessment.
$assessmentAccount = 'assessment@contoso.onmicrosoft.com'

Import-Module "$HOME\M365Tools\repos\maester-secure-score\powershell\Maester.psd1" -Force
Connect-MgGraph -Scopes 'DelegatedPermissionGrant.ReadWrite.All', 'Application.Read.All', 'User.Read.All' -NoWelcome

$scopes  = (Get-MtGraphScope -IncludePreview) -join ' '
$tool    = (Invoke-MgGraphRequest -Uri "v1.0/servicePrincipals?`$filter=appId eq '14d82eec-204b-4c2f-b7e8-296a70dab67e'" -OutputType PSObject).value[0]
$graph   = (Invoke-MgGraphRequest -Uri "v1.0/servicePrincipals?`$filter=appId eq '00000003-0000-0000-c000-000000000000'" -OutputType PSObject).value[0]
$user    = Invoke-MgGraphRequest -Uri "v1.0/users/$assessmentAccount" -OutputType PSObject
$current = (Invoke-MgGraphRequest -Uri "v1.0/oauth2PermissionGrants?`$filter=clientId eq '$($tool.id)' and principalId eq '$($user.id)'" -OutputType PSObject).value |
    Where-Object { $_.resourceId -eq $graph.id } | Select-Object -First 1

if ($current) {
    $all = @(($current.scope -split ' ') + ($scopes -split ' ') | Where-Object { $_ } | Select-Object -Unique) -join ' '
    Invoke-MgGraphRequest -Method PATCH -Uri "v1.0/oauth2PermissionGrants/$($current.id)" -Body @{ scope = $all }
} else {
    Invoke-MgGraphRequest -Method POST -Uri 'v1.0/oauth2PermissionGrants' -Body @{
        clientId = $tool.id; consentType = 'Principal'; principalId = $user.id; resourceId = $graph.id; scope = $scopes
    }
}
Disconnect-MgGraph | Out-Null
"Approved $(($scopes -split ' ').Count) read permissions for $assessmentAccount."
```

To approve for every user in the tenant instead, use `consentType = 'AllPrincipals'` and leave `principalId` out.
To take the approval away again: Entra admin center > Entra ID > Enterprise applications > Microsoft Graph Command
Line Tools > Permissions > User consent, and revoke the entry for the account.

*Verified against a real test tenant (2026-12-08): the commands approved 35 read permissions for an assessment
account, which then signed in without the "Need admin approval" page and completed a full run. The click path for
taking the approval away is not yet verified.*

**Way 2: your own app registration, set up in the portal, with no command.** The tenant gets an application of its
own that holds exactly the permissions the checks read with. An administrator approves it with one button, and it can
be limited to the assessment account. It can be the same registration PnP PowerShell uses for SharePoint Online.

1. [Entra admin center](https://entra.microsoft.com) > Entra ID > App registrations > New registration (or open the
   PnP PowerShell registration). Note the **Application (client) ID** and the **Directory (tenant) ID**.
2. Manage > Authentication > add the platform "Mobile and desktop applications" with the redirect URI
   `http://localhost`, when it is not there yet.
3. Manage > API permissions > Add a permission > Microsoft Graph > Delegated permissions, and add each permission
   this command lists (35 at the time of writing, all read-only):
   ```powershell
   Import-Module "$HOME\M365Tools\repos\maester-secure-score\powershell\Maester.psd1" -Force
   Get-MtGraphScope -IncludePreview
   ```
4. Press **Grant admin consent** and confirm.
5. Optional, to limit who can use it: Entra ID > Enterprise applications > the application > Properties > set
   "Assignment required?" to Yes, then Users and groups > add the assessment account.
6. Run with the two IDs:
   ```powershell
   & "$repo\Invoke-SecureScoreReport.ps1" -DisableTelemetry -GraphClientId '<client ID>' -TenantId '<tenant ID>' -SharePointClientId '<client ID>'
   ```

*Not yet verified against a tenant.*

## 6. Run Maester

*Not yet verified end to end.*

From the working folder that holds `maester-config.json`:

```powershell
cd "$HOME\M365Tools\runs\secure-score\Fabrikam"
Invoke-Maester
```

Maester writes its HTML report and a JSON results file to `./test-results`. The Secure Score is in the JSON file
under `MicrosoftScores.SecureScore`. It does not change the result of any test.

To check that the score was read:

```powershell
$results = Get-Content ./test-results/TestResults-*.json -Raw | ConvertFrom-Json
$results.MicrosoftScores.SecureScore | Select-Object Status, CurrentScore, MaxScore, Percentage
```

`Status` is `Available` when it worked. Otherwise `Reason` says why.

## 7. Write the Word documents

```powershell
Export-MtWordReport -Path ./test-results/TestResults-2026-01-15-093000.json
```

This writes the three Secure Score documents next to the results file and, when the run included more than the
Secure Score check, a fourth: "Maester findings". To write only some, name them:

```powershell
Export-MtWordReport -Path ./results.json -Audience Executive, Technical
```

**Your name, picture and colour.** Put them in a branding file kept on your own computer, outside any repository:

```json
{
  "PreparedBy": "Contoso Consulting",
  "CoverImage": "cover.png",
  "CoverImageWidthInches": 6.5,
  "AccentColor": "1F3864"
}
```

```powershell
Export-MtWordReport -Path ./results.json -BrandingFile ~/maester-branding.json -PreparedFor 'Fabrikam'
```

- A relative `CoverImage` is read from the folder of the branding file. PNG and JPEG work.
- `-PreparedBy`, `-PreparedFor`, `-CoverImage` and `-AccentColor` on the command win over the file.
- Without `-PreparedFor`, the tenant name from the results is used.
- With no branding at all, the cover has no picture and no "prepared by" name.

*Verified: built from sample data of a real tenant, the three documents pass an Open XML schema check and render in
LibreOffice; and written at the end of a real run by the run script. Not yet verified: opening them in Microsoft
Word.*

## 8. What each document is for

| Document | Reader | Holds | Leaves out |
|---|---|---|---|
| Executive summary | People who decide what gets funded | The score, the comparison with similar organizations, how the score moved, the score per category, candidate projects by product area with why each matters (Microsoft's threat labels and a sourced public incident), the ten actions worth the most | Remediation steps and links to remediation pages |
| Technical action list | The IT team | Every scored action by product area: status, points, Microsoft's current-state text, a link to where it is changed | Remediation steps |
| Implementation plan | Whoever carries out the work | For each open action: Microsoft's remediation steps, its ratings for user impact and implementation cost, a link, and empty fields for an owner, a target date and notes | Completed actions, except as a list |
| Maester findings | The IT team | Maester's own results: every failed check and every check to investigate, grouped by benchmark (Maester, CIS, CISA, EIDSCA, ORCA, packs) with the highest severity first; the counts of passed and skipped checks; each ID links to the check's guide | Passed, skipped and not-run checks; the full result text and affected objects, which are in the HTML report; the Secure Score actions |

Things to know when you hand them over:

- The figures, action titles, ratings and remediation texts are Microsoft's. Grouping the actions by product area,
  the status colours and the project names are this report's own convention.
- The estimate in the implementation plan counts Microsoft's implementation-cost ratings. It is not a number of hours.
- The licence line names the product an area belongs to and links to Microsoft's licensing description. It does not
  say which plan a particular action needs.
- Links to Microsoft's portals are written without the tenant ID.
- Secure Score covers the settings Microsoft scores. It is not a complete security assessment.
- A folder path under a user profile in a check's result (for example `C:\Users\<name>\...\Evidence`) is shortened
  to its last part (`...\Evidence`) in "Maester findings" and "Copilot readiness", so a document does not show the
  user name or folder layout of the PC the assessment was run from. The results files keep the full text.
- A check that ended in an error is shown as **Not assessed**, in a list of its own at the end of "Maester findings"
  with the reason, and counted in a "Not assessed" column. It could not read the setting, most often because the
  sign-in account is not allowed to (a read-only assessment account sees a few of these), so it is not a finding
  and it is left out of "Changes since". Running again with an account that may read the setting assesses it. A
  check of an installed pack that reports it could not run (the Copilot readiness and Configuration Manager
  migration packs do so as "Investigate" with a text that starts "this test could not run") is listed the same way,
  with the pack's own reason.
- The "Maester findings" document is written only when the run included checks besides the Secure Score check, so
  not after `-ScoreOnly`. When it is written, the executive summary also gets a short "Maester findings" section:
  the counts per benchmark and the failed checks of the highest severity.

**What changed since the last run.** Give `Export-MtWordReport` the results file of an earlier run of the same
tenant with `-PreviousPath`, and the technical action list starts with a section "Changes since <date>":

- Microsoft Secure Score then and now, and each category then and now;
- the actions that gained points (and which are now complete) and the actions that lost points;
- Maester's own checks that did not pass before and pass now, and those that passed and no longer do. This part
  needs both runs to have run Maester's checks; after `-ScoreOnly` it says so and compares the score only.

The run script does this by itself: it looks under the output folder for the newest earlier run of the same tenant.
That is why each tenant gets a working folder of its own. An earlier run of a different tenant is refused with a
warning. The executive summary, the implementation plan and the findings document are unchanged.

*Verified with made-up results and on real runs of one test tenant (2026-12-08): the run script found the earlier
run by itself and the technical list started with the changes; two runs on the same day are told apart by their
times. A check that could not be assessed in either run is left out of the comparison. Not yet verified: opening
the document in Microsoft Word.*

**One finding, reported once.** A Maester check and a Secure Score action can test the same setting. A check can
say so in its `Control` values, the place where Maester maps a check to a framework, with a value that points at
the action's control ID. When a run holds such a check and the Secure Score:

- the action's row in the technical list and in the implementation plan names the check and its result;
- the "Maester findings" document does not list the check as a finding again; it names it in a short list at the
  end, "Reported with a Secure Score action", and still counts it;
- in the HTML report, the action's row on the Microsoft scores page shows the check as a small button that opens it.

The Secure Score side keeps the finding because that side can run on its own (`-ScoreOnly`), and because the
points and Microsoft's steps are there. *Not active yet: no check carries such a value. The mapping is being built
in the Maester project (its issue `2512`). The key the code looks for is `secure-score`, set in one place for the
documents (`Get-MtSecureScoreControlMatch`) and one for the report (`SECURE_SCORE_CONTROL_KEY`); when the
Maester project settles on a name, those two lines change. Tested with made-up links only.*

**Decisions to come back to once the documents have been used with real results:**

| Decision | Chosen for now | Alternatives considered |
|---|---|---|
| Where Maester's findings go | Both: a short section in the executive summary and a document of their own | Only a fourth document; a section inside each of the three audience documents, retitled "Security assessment" (the usual shape of a consultant's report) |
| How the findings are grouped | By benchmark | By product, worst first, with a top-findings table (the usual shape of a configuration assessment); by severity only |
| Which results are listed | Failed and Investigate, the rest counted | Failed only; everything |
| What the executive summary says about each suggested project | "Why it matters": the threats Microsoft lists for the area's open actions, plus one public incident per product area with its source (kept in `Get-MtSecureScoreRiskNote.ps1`, each with the date it was last checked) | A risk line and a real-world example for each action (71 in the test tenant). Larger research job, and many actions have no public incident that names them. Review whether it is worth it once the per-area notes have been used |

*Verified: with made-up results the document passes an Open XML schema check and renders in LibreOffice, and
"Maester findings" from real full runs of one test tenant (2026-12-08) passes the schema check. Not yet verified:
opening in Microsoft Word.*

## 9. The added checks

*Merged in this fork. They were part of the full runs against a test tenant on 2026-12-08, but their individual
results were not reviewed there.*

They are the work of contributors to the Maester project and are still under review there. If the Maester project
changes them before merging, this fork's copies will differ until they are refreshed.

| Check | What it reports | Needs |
|---|---|---|
| MT.1264 | One result per Secure Score improvement action | `SecurityEvents.Read.All` |
| MT.1260, MT.1261 | High-risk and medium-risk users left unremediated | Microsoft Entra ID P2 |
| MT.1262 | High-risk service principals left unremediated | Microsoft Entra Workload ID |
| MT.1284, MT.1285 | High-risk and medium-risk agents left unremediated | Microsoft Entra ID P2 and Agent 365 |
| MT.1267, MT.1268 | Device compliance and security baseline status | Microsoft Intune |
| MT.1269, MT.1270 | Device security recommendations and exploitable software | Microsoft Defender XDR with Defender for Endpoint data |

Each check's own guide, in `tests/maester/<service>/Test.<ID>.md`, says exactly what it reads and which licence and
permission it needs; take the "Needs" column above as a pointer to it. A tenant without the licence gets a skipped
result with the reason, not a failure.

## 10. The Copilot readiness pack

*In progress in its own repository. Its README says how far it is and whether it has a release to install; the
steps below run it from a clone, which is also what writes the `results.json` this fork's Word export reads.*

The Microsoft 365 Copilot readiness assessment is a Maester pack in its own repository:
<https://github.com/l2g2h/Maester-Copilot-Assessment>. A pack is an add-on that Maester loads. See
[Maester Packs](./website/docs/packs/index.md) for how packs work.

Clone it next to this fork and use its own run script from a working folder for the tenant. It finds this fork's
Maester in the sibling folder:

```powershell
git clone https://github.com/l2g2h/Maester-Copilot-Assessment "$HOME\M365Tools\repos\Maester-Copilot-Assessment"
mkdir "$HOME\M365Tools\runs\copilot\Fabrikam" -Force
cd "$HOME\M365Tools\runs\copilot\Fabrikam"
& "$HOME\M365Tools\repos\Maester-Copilot-Assessment\Invoke-CopilotReadinessAssessment.ps1"
```

Its results go to `.\Output\<date-time>\` under that folder. That repository's README is the place for its
switches, the services it can connect and the exports it reads; it changes often.

**A Word document from the pack's results.** The pack's run script writes `results.json` to its output folder.
Give that file to `Export-MtWordReport` (load this fork first, as in section 3) and it writes "Copilot
readiness.docx" beside it:

```powershell
Import-Module "$HOME\M365Tools\repos\maester-secure-score\powershell\Maester.psd1" -Force
Export-MtWordReport -CopilotResultsPath .\Output\<date-time>\results.json -PreparedFor 'Fabrikam' -BrandingFile "$HOME\M365Tools\branding\branding.json"
```

The document has a cover, the counts per area, the points that need action with the highest severity first, and
one table per area: what was checked, its status, and what was found. Status is worded for a reader who is not
technical: Action needed, Needs review, Meets requirement, Not assessed, For information. A check the pack
could not run (a service that was not connected, a missing licence) is shown as Not assessed with its reason, not as
Needs review.

After the areas comes an **action plan**: the points that need action, highest severity first, then the points a
person has to look at, each with what to do (the start of the pack's recommendation). Where the pack points to a
Maester test ("See the remediation steps of Maester's test MT.1172") and that test's guide has a "Remediation
action" section, the plan prints those steps instead of the pointer. A point that could not be
assessed, or that waits for an exported report or a Copilot licence, is a gap in the assessment and is left out of
the plan. An **appendix** lists every point by its ID in the pack, with how it is checked (automatic, from an
export, by hand) and its status.

`-CopilotResultsPath`
can also be added to a command that writes the Secure Score documents; the Copilot document is then written to the
same folder.

*Verified with made-up rows in the shape the pack's run script writes: the document passes an Open XML schema check
and renders in LibreOffice. Built once from the results of a real run of the pack (54 points, a test tenant,
2026-12-09): schema check passed. Not yet verified: opening it in Microsoft Word.*

When the pack's rows carry a `Recommendation` (the pack writes one from its version 0.6.0), each area table gets a
fourth column, "Recommendation": the start of the pack's remediation guidance as plain text, for every point that
needs action, needs review or was not assessed. Results of an older pack version give the three-column table.

How the pack and this fork meet otherwise:

- The pack's run script runs the pack's tests on their own. Its results are not in a Maester results file, so the
  other documents and the HTML report do not include them.
- When a pack is installed into Maester and runs as part of `Invoke-Maester`, its failed checks and checks to
  investigate appear in "Maester findings" under the pack's name. Checked with both of this author's packs installed
  from their source and run with nothing connected (141 checks, schema check passed); not yet with a tenant.

## 11. What has been verified

| Item | State |
|---|---|
| Secure Score figures match the Defender portal | Verified against one real tenant: the scored actions add up to the score, the category percentages match, and the number of open actions matches |
| Unit tests | Pass on Linux, Windows and macOS in this repository's checks for everything merged |
| The run script end to end | `powershell/tests/functions/Invoke-SecureScoreReport.Tests.ps1` runs `Invoke-SecureScoreReport.ps1 -ScoreOnly -SkipConnect -SkipInstall` on every pull request with made-up Contoso answers in place of Microsoft Graph, and checks the dated run folder, the results file, the HTML report and the three Word documents. A second set of tests in the same file checks the sign-in order of a full run with stand-ins for the sign-in commands: Microsoft Graph first and alone, SharePoint Online second with the admin address worked out, the rest in one call, the browser retry for Security & Compliance, `-Service`, `-GraphClientId`, and the warning for different accounts. These run on Windows and macOS, not on the Linux leg that measures code coverage. Real sign-in, module installs and the full Maester run are not covered |
| Word documents | Schema-valid; render in LibreOffice. Not opened in Microsoft Word yet |
| A full run: load the fork, `Invoke-Maester`, `Export-MtWordReport` | Verified with the run script against a real test tenant on a Windows PC: `-ScoreOnly`, all of Maester's tests with Microsoft Graph only, and all of them with every service signed in, also as a read-only assessment account |
| The script's own sign-in | Verified for Microsoft Graph, SharePoint Online (`-SharePointClientId`), Azure, Exchange Online, Teams and Security & Compliance (through the browser retry). Dataverse is not done yet: the test tenant has no Copilot Studio environment |
| "Need admin approval" for an account that is not an administrator | Way 1 (approval for one account, by command) verified on the test tenant. Way 2 (own app registration, `-GraphClientId`) not done yet |
| "Not assessed", "Why it matters", shortened folder paths, the corrected open points | Unit tests and made-up data; the Copilot document also from a real pack run. Not yet seen in documents from a real Secure Score run made after they were merged |
| Module installs by the script | Not done yet; the modules were already in place for the verified runs |
| Azure secure score and Defender for Endpoint scores (`-IncludeAzureScore`, `-IncludeDefenderScore`) | Not done yet against any tenant. Unit tests with made-up data only |
| Microsoft Graph sign-in with an own app registration | Not done yet. (SharePoint Online through a PnP PowerShell app registration is verified) |
| The added checks from the Maester project | Part of the verified full runs; their individual results were not reviewed |
| The Copilot readiness pack with this fork | Its own run script has run against a test tenant with this fork's Maester loaded by path, and "Copilot readiness.docx" was built from that run's `results.json` (schema check passed; not opened in Microsoft Word). The pack installed into Maester and reported in "Maester findings": not done yet |

## 12. Keeping the fork in step with Maester

- On GitHub, sync the fork with **Update branch**. Never choose **Discard commits**: that deletes this fork's work.
- Every change to this fork is its own pull request, and its checks must pass before it is merged. The ones that
  count are build-validation on Linux, Windows and macOS; a macOS job that GitHub cancels before it starts is not a
  failure. Two of the Maester project's checks run only when a pull request touches what they watch (the attribute
  review, for a new or changed test; the explainer reminder) and can fail here by design, because they need secrets
  only the Maester project has. After a merge, a few of the Maester project's publishing jobs on `main` also fail in
  this fork ("Build website", "Run full published action", "create-preview-release"; seen 2026-12-09). They were not
  looked into and do not affect the checks of a pull request.
- The Secure Score work is meant to be offered to the Maester project. The report panel is built; the offer has not
  been made yet. The Word export stays in this fork for now.

## 13. What never goes into this repository

This repository is public. Nothing that identifies a customer, a person or a tenant belongs in it: not in files,
commit messages, branch names, pull request text or logs. In particular:

- results files and Word documents from a real tenant;
- tenant IDs, tenant names and domain names;
- the branding file and cover picture;
- `maester-config.json` files that hold a customer's accounts or domains.

Keep working folders outside the clone. Examples and test data use made-up names and figures.

## 14. Where the details are

This guide says what to do and in which order. The detail of each piece lives in one place:

| For | Look in |
|---|---|
| Every option of the Word export | `Get-Help Export-MtWordReport -Full` |
| The `MicrosoftScores` setting | [Configuration overview](./website/docs/configuration/overview.md#microsoft-scores) |
| Exporting results | [Exporting results](./website/docs/export-results.md) |
| Signing in, in all its forms | [Connect-Maester](./website/docs/connect-maester/readme.md) |
| Maester itself | [README](./README.md) and <https://maester.dev> |
