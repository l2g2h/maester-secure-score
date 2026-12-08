<#
.SYNOPSIS
    Runs Maester from this fork with Microsoft Secure Score turned on and writes the Word documents.

.DESCRIPTION
    One command for the whole path the guide (SECURE-SCORE-GUIDE.md) describes:

    1. Checks PowerShell and the Microsoft.Graph.Authentication module, and installs the module for the
       current user when it is missing.
    2. Loads Maester from this clone.
    3. Signs in with the permission Secure Score needs.
    4. Runs Maester with Secure Score turned on.
    5. Writes the executive summary, the technical action list and the implementation plan, and Maester's
       findings when the run includes more than the Secure Score check.

    Everything is written to a new folder, Output\<date-time>, under the folder you run it from. Run it from
    a working folder outside this clone, one per tenant, so results never end up in the repository.

    It shows five numbered steps as it goes. Use -Detailed to also see every message Maester and the sign-in
    write, for troubleshooting.

    Maester sends anonymous usage telemetry for each run, as it does in the Maester project (Write-Telemetry in
    the module says exactly what). Use -DisableTelemetry to send nothing.

.PARAMETER OutputRoot
    The folder that gets a new sub-folder for this run. By default Output under the current folder.

.PARAMETER ScoreOnly
    Runs only the Secure Score check (MT.1264) instead of all of Maester's tests, and signs in asking for
    SecurityEvents.Read.All only. Much faster, needs far fewer permissions, and is enough for the Word
    documents.

.PARAMETER ConfigPath
    A maester-config.json to use for the run. By default the one in the current folder, when there is one.
    Secure Score is turned on for this run whatever the file says.

.PARAMETER Audience
    Which documents to write: Executive, Technical, Implementation, Findings. By default all four. Findings
    is Maester's own failed checks and checks to investigate; it is written only when the run includes more
    than the Secure Score check, so not with -ScoreOnly.

.PARAMETER BrandingFile
    A JSON file with PreparedBy, CoverImage, CoverImageWidthInches and AccentColor. See the guide.

.PARAMETER PreparedBy
    Who prepared the report, shown on the cover.

.PARAMETER PreparedFor
    The organization the report is for, shown on the cover. By default the tenant name.

.PARAMETER Service
    Which services a full run signs in to. The default is All: Microsoft Graph, Azure, Exchange Online, Security &
    Compliance, Microsoft Teams, SharePoint Online and Dataverse, so that as few checks as possible are skipped. Name
    one or more to sign in to those only, for example -Service Graph, SharePointOnline. Graph is always included.
    Each service opens its own sign-in. A service that cannot be connected is reported and the run carries on; its
    checks show as skipped. SharePoint Online also needs -SharePointClientId. Ignored with -ScoreOnly, which needs
    Microsoft Graph only.

.PARAMETER SharePointClientId
    The client ID of the Entra app registration that PnP PowerShell uses to sign in to SharePoint Online. Without it
    SharePoint Online is left out and its checks are skipped. See
    https://pnp.github.io/powershell/articles/registerapplication.html

.PARAMETER GraphClientId
    The client ID of your own Entra app registration for the Microsoft Graph sign-in of a full run, in place of
    Microsoft's shared "Microsoft Graph Command Line Tools" application. An administrator can approve such an
    application's permissions once in the portal, so an account that is not an administrator does not see "Need admin
    approval". Give -TenantId with it. See SECURE-SCORE-GUIDE.md, section 5.

.PARAMETER TenantId
    The tenant to sign in to, as an ID or a domain name. Needed with -GraphClientId.

.PARAMETER SkipConnect
    Does not sign in. Use it when the session is already connected with SecurityEvents.Read.All, for example
    with your own app registration through Connect-MgGraph.

.PARAMETER SkipInstall
    Does not install a missing module; stops and says what is missing.

.PARAMETER IncludeAzureScore
    Off by default. Also reads the Azure secure score of Defender for Cloud, per subscription, into the
    results and the HTML report. Needs the Az.Accounts module (installed when missing) and an Azure sign-in;
    a second sign-in window opens when there is no Azure session. Not yet tested against a real tenant.

.PARAMETER IncludeDefenderScore
    Off by default. Also reads the Defender for Endpoint exposure score and Microsoft Secure Score for
    Devices into the results and the HTML report. They are read through the Azure sign-in, so the same
    module and sign-in as -IncludeAzureScore apply. Not yet tested against a real tenant.

.PARAMETER CompareWith
    The results file of an earlier run to compare with. Without it the script uses the newest earlier run
    of the same tenant it finds under the output root. The technical action list then starts with what
    changed since that run.

.PARAMETER NoComparison
    Does not compare with an earlier run.

.PARAMETER Detailed
    Also shows Maester's own detailed messages and those of the sign-in. Without it only the numbered steps
    and their results are shown.

.PARAMETER DisableTelemetry
    Sends no usage telemetry for this run. Passed to Invoke-Maester -DisableTelemetry. Without it Maester
    behaves as it does upstream: it sends a start and an end event to the Maester project, and the start
    event also goes to PostHog with the tenant ID. Setting the environment variable
    MAESTER_DISABLE_TELEMETRY to 1 does the same for every Maester command.

.PARAMETER Quiet
    Kept so older command lines still work. The script is quiet by default now; this switch does nothing.

.EXAMPLE
    C:\Tools\maester-secure-score\Invoke-SecureScoreReport.ps1 -ScoreOnly

    From a working folder: signs in, reads Secure Score and writes the three documents to .\Output\<date-time>.

.EXAMPLE
    C:\Tools\maester-secure-score\Invoke-SecureScoreReport.ps1 -BrandingFile ~\maester-branding.json -PreparedFor 'Fabrikam'

    Runs all of Maester's tests and writes the documents with your cover picture and both names.

.EXAMPLE
    C:\Tools\maester-secure-score\Invoke-SecureScoreReport.ps1 -ScoreOnly -DisableTelemetry -Detailed

    The same as the first example, sends no usage telemetry and shows every message.
#>
[CmdletBinding()]
param(
    [string] $OutputRoot = (Join-Path -Path (Get-Location).ProviderPath -ChildPath 'Output'),

    [switch] $ScoreOnly,

    [string] $ConfigPath,

    [ValidateSet('Executive', 'Technical', 'Implementation', 'Findings')]
    [string[]] $Audience = @('Executive', 'Technical', 'Implementation', 'Findings'),

    [string] $BrandingFile,

    [string] $PreparedBy,

    [string] $PreparedFor,

    [ValidateSet('All', 'Graph', 'Azure', 'ExchangeOnline', 'Exchange', 'SecurityCompliance', 'Teams', 'SharePointOnline', 'SharePoint', 'Dataverse')]
    [string[]] $Service = @('All'),

    [string] $SharePointClientId,

    [string] $GraphClientId,

    [string] $TenantId,

    [switch] $SkipConnect,

    [switch] $SkipInstall,

    [switch] $IncludeAzureScore,

    [switch] $IncludeDefenderScore,

    [string] $CompareWith,

    [switch] $NoComparison,

    [switch] $Detailed,

    [switch] $DisableTelemetry,

    [switch] $Quiet
)

$ErrorActionPreference = 'Stop'
$started = Get-Date
$detail = [bool]$Detailed
if ($Quiet) { Write-Verbose 'The script is quiet by default; -Quiet is no longer needed.' }
$requiredScope = 'SecurityEvents.Read.All'
$graphModule = 'Microsoft.Graph.Authentication'
$graphModuleVersion = [version]'2.27.0'

# The services of a full run, in Maester's own names. All stands for every service Connect-Maester counts as All.
$allServices = @('Graph', 'Azure', 'ExchangeOnline', 'SecurityCompliance', 'Teams', 'SharePointOnline', 'Dataverse')
$alias = @{ Exchange = 'ExchangeOnline'; SharePoint = 'SharePointOnline' }
$services = if ($ScoreOnly) { @('Graph') } elseif ($Service -contains 'All') { $allServices } else {
    @('Graph') + @($Service | ForEach-Object { if ($alias.ContainsKey($_)) { $alias[$_] } else { $_ } }) | Select-Object -Unique
}
$services = @($services)
if ($ScoreOnly -and $PSBoundParameters.ContainsKey('Service')) { Write-Verbose '-Service is ignored with -ScoreOnly: the Secure Score needs Microsoft Graph only.' }
# The PowerShell module each service signs in with.
$serviceModule = [ordered]@{
    Azure              = 'Az.Accounts'
    Dataverse          = 'Az.Accounts'
    ExchangeOnline     = 'ExchangeOnlineManagement'
    SecurityCompliance = 'ExchangeOnlineManagement'
    Teams              = 'MicrosoftTeams'
    SharePointOnline   = 'PnP.PowerShell'
}

function Write-Step {
    param([int] $Number, [string] $Text)
    $elapsed = [int]((Get-Date) - $started).TotalSeconds
    Write-Information -MessageData ("[{0}/5] {1}  (+{2}s)" -f $Number, $Text, $elapsed) -InformationAction Continue
}
function Write-Note {
    param([string] $Text)
    Write-Information -MessageData "      $Text" -InformationAction Continue
}

# ---- 1. Requirements
Write-Step 1 'Checking requirements'
if ($PSVersionTable.PSVersion -lt [version]'7.4') {
    throw "PowerShell 7.4 or later is needed. This is $($PSVersionTable.PSVersion). Install it from https://aka.ms/powershell and run this in 'pwsh'."
}
Write-Note "PowerShell $($PSVersionTable.PSVersion)"

$installed = Get-Module -ListAvailable -Name $graphModule | Sort-Object -Property Version -Descending | Select-Object -First 1
if (-not $installed -or $installed.Version -lt $graphModuleVersion) {
    if ($SkipInstall) {
        throw "$graphModule $graphModuleVersion or later is needed. Install it with: Install-Module $graphModule -Scope CurrentUser"
    }
    Write-Note "$graphModule $graphModuleVersion or later is missing. Installing it for the current user from the PowerShell Gallery."
    Install-Module -Name $graphModule -MinimumVersion $graphModuleVersion -Scope CurrentUser -Force -AllowClobber
    $installed = Get-Module -ListAvailable -Name $graphModule | Sort-Object -Property Version -Descending | Select-Object -First 1
}
Write-Note "$graphModule $($installed.Version)"

# The Azure secure score and the Defender for Endpoint scores are read through an Azure session.
$needsAzure = $IncludeAzureScore -or $IncludeDefenderScore
if ($needsAzure) {
    $azModule = Get-Module -ListAvailable -Name 'Az.Accounts' | Sort-Object -Property Version -Descending | Select-Object -First 1
    if (-not $azModule) {
        if ($SkipInstall) {
            throw 'Az.Accounts is needed for -IncludeAzureScore and -IncludeDefenderScore. Install it with: Install-Module Az.Accounts -Scope CurrentUser'
        }
        Write-Note 'Az.Accounts is missing. Installing it for the current user from the PowerShell Gallery.'
        Install-Module -Name 'Az.Accounts' -Scope CurrentUser -Force -AllowClobber
        $azModule = Get-Module -ListAvailable -Name 'Az.Accounts' | Sort-Object -Property Version -Descending | Select-Object -First 1
    }
    Write-Note "Az.Accounts $($azModule.Version)"
}

# The modules of the other services a full run signs in to. A module that cannot be installed does not stop the run.
if (-not $ScoreOnly -and -not $SkipConnect) {
    $wanted = @($services | Where-Object { $serviceModule.Contains($_) } | Where-Object { $_ -ne 'SharePointOnline' -or $SharePointClientId } | ForEach-Object { $serviceModule[$_] } | Select-Object -Unique)
    foreach ($name in $wanted) {
        $found = Get-Module -ListAvailable -Name $name | Sort-Object -Property Version -Descending | Select-Object -First 1
        if (-not $found -and -not $SkipInstall) {
            Write-Note "$name is missing. Installing it for the current user from the PowerShell Gallery."
            try {
                Install-Module -Name $name -Scope CurrentUser -Force -AllowClobber
                $found = Get-Module -ListAvailable -Name $name | Sort-Object -Property Version -Descending | Select-Object -First 1
            } catch {
                Write-Warning "$name could not be installed: $($_.Exception.Message) The checks that need it will be skipped."
            }
        }
        if ($found) { Write-Note "$name $($found.Version)" } else { Write-Note "$name is not installed; the checks that need it will be skipped. Install it with: Install-Module $name -Scope CurrentUser" }
    }
}

# ---- 2. Load Maester from this clone
Write-Step 2 'Loading Maester from this fork'
$manifest = Join-Path -Path $PSScriptRoot -ChildPath 'powershell/Maester.psd1'
if (-not (Test-Path -LiteralPath $manifest)) { throw "Maester was not found at $manifest. Run this script from its place in the clone of the fork." }
Import-Module $manifest -Force
if (-not (Get-Command -Name Export-MtWordReport -ErrorAction SilentlyContinue)) {
    throw 'This copy of the fork has no Export-MtWordReport. Update the clone (git pull) and try again.'
}
Write-Note "Maester $((Get-Module Maester).Version) from $PSScriptRoot"

# ---- 3. Sign in
Write-Step 3 $(if ($ScoreOnly -or $services.Count -eq 1) { 'Signing in to Microsoft Graph' } else { "Signing in to $($services.Count) services" })
$hasScope = { $context = Get-MgContext; [bool]($context -and ($context.Scopes -contains $requiredScope -or $context.Scopes -contains 'SecurityEvents.ReadWrite.All')) }
if ($SkipConnect) {
    Write-Note 'Skipped: using the session that is already connected.'
} elseif ($ScoreOnly) {
    if (& $hasScope) {
        Write-Note "Already signed in as $((Get-MgContext).Account) with $requiredScope."
    } else {
        Write-Note 'A sign-in window opens.'
        Write-Note 'An account that is not an administrator may see "Need admin approval"; an administrator then has to consent once.'
        # Only what the Secure Score needs, so a low-privilege account has less to get approved.
        Write-Note "Asking for $requiredScope only."
        Connect-MgGraph -Scopes $requiredScope -NoWelcome -Verbose:$detail
    }
} else {
    # A full run always goes through Connect-Maester, so a session left by an earlier score-only run is topped up
    # with the permissions the checks need instead of being reused as it is.
    Write-Note "Services: $($services -join ', '). Each one opens its own sign-in; -Service names fewer."
    Write-Note 'An account that is not an administrator may see "Need admin approval": close that page; an administrator approves the permissions once. The steps are in SECURE-SCORE-GUIDE.md, section 5.'
    if ($services -contains 'SharePointOnline' -and -not $SharePointClientId) {
        Write-Note 'SharePoint Online is left out: it needs -SharePointClientId (the PnP PowerShell app registration). Its checks will be skipped.'
    }
    # Microsoft Graph signs in first and on its own. Az.Accounts and PnP.PowerShell carry their own copies of the
    # sign-in library Graph uses; when one of them is loaded first in a PowerShell window, Connect-MgGraph fails
    # with "Method not found ... InteractiveBrowserCredential.AuthenticateAsync".
    $graphConnect = @{ Service = 'Graph'; IncludePreview = $true; Verbose = $detail }
    if ($GraphClientId) { $graphConnect.GraphClientId = $GraphClientId; Write-Note "Microsoft Graph signs in through your own app registration ($GraphClientId)." }
    if ($TenantId) { $graphConnect.TenantId = $TenantId }
    try { Connect-Maester @graphConnect -ErrorAction Continue } catch { Write-Warning "Microsoft Graph: $($_.Exception.Message)" }
    if (-not (Get-MgContext)) {
        throw 'Microsoft Graph did not sign in, so the run cannot go on. If the message above says "Method not found", another module was loaded in this PowerShell window before Microsoft Graph: close the window, open a new PowerShell 7 window and run the script again before any other sign-in command.'
    }
    # SharePoint Online comes second, before the remaining services. PnP.PowerShell also clashes with the sign-in
    # libraries of the Azure, Exchange Online and Teams modules: loaded after them, Connect-PnPOnline fails with
    # "Method not found ... PnP.Framework.AuthenticationManager".
    if ($services -contains 'SharePointOnline' -and $SharePointClientId) {
        $sharePoint = @{ Service = 'SharePointOnline'; SharePointClientId = $SharePointClientId; Verbose = $detail }
        if ($TenantId) { $sharePoint.TenantId = $TenantId }
        # Without Graph in this call Maester cannot work out the SharePoint admin address, so it is worked out here.
        try {
            $initial = @((Invoke-MgGraphRequest -Uri 'v1.0/domains?$select=id,isInitial' -OutputType PSObject).value | Where-Object { $_.isInitial }) | Select-Object -First 1
            if ($initial) { $sharePoint.SharePointAdminUrl = "https://$((([string]$initial.id) -split '\.')[0])-admin.sharepoint.com" }
        } catch { Write-Verbose "The SharePoint admin address could not be worked out: $($_.Exception.Message)" }
        if ($sharePoint.ContainsKey('SharePointAdminUrl')) {
            try { Connect-Maester @sharePoint -ErrorAction Continue } catch { Write-Warning "SharePoint Online: $($_.Exception.Message) Its checks will be skipped." }
        } else {
            Write-Warning 'The SharePoint admin address could not be worked out from the tenant, so SharePoint Online is left out.'
        }
    }
    $others = @($services | Where-Object { $_ -notin 'Graph', 'SharePointOnline' })
    if ($others.Count -gt 0) {
        $connect = @{ Service = $others; Verbose = $detail }
        if ($TenantId) { $connect.TenantId = $TenantId }
        # One service that cannot be connected must not stop the run: Maester reports it and skips its checks.
        try { Connect-Maester @connect -ErrorAction Continue } catch { Write-Warning "Signing in did not finish for every service: $($_.Exception.Message) The run carries on with what is connected." }
    }
    # Security & Compliance: the Windows sign-in window sometimes never opens ("Error Acquiring Token ... Operation
    # did not start in the allotted time"). The Exchange module can sign in through the browser instead.
    if ($services -contains 'SecurityCompliance' -and (Get-Command -Name Clear-MtExoCache -ErrorAction SilentlyContinue)) {
        # Maester remembers the list of Exchange sessions; a list taken before the retry would keep saying "not connected".
        Clear-MtExoCache
        $complianceOk = $false
        try { $complianceOk = [bool](Test-MtConnection -Service SecurityCompliance -ErrorAction Stop) } catch { $complianceOk = $false }
        $ipps = Get-Command -Name Connect-IPPSSession -ErrorAction SilentlyContinue
        if (-not $complianceOk -and $ipps -and $ipps.Parameters.ContainsKey('DisableWAM')) {
            Write-Note 'Security & Compliance did not connect through the Windows sign-in window. Trying again through the browser (a browser tab opens).'
            try {
                Connect-IPPSSession -DisableWAM -ShowBanner:$false -ErrorAction Stop -Verbose:$detail
                # That session brings its own Get-AdminAuditLogConfig, which does not report the tenant's audit
                # setting. Put the Exchange Online one back, as Connect-Maester does after it connects.
                $exchangeModules = @(Get-ConnectionInformation | Where-Object { $_.IsEopSession -ne $true -and $_.State -eq 'Connected' } | ForEach-Object { $_.ModuleName })
                if ($exchangeModules.Count -gt 0) {
                    Remove-Item -Path 'Function:\Get-AdminAuditLogConfig' -Force -ErrorAction SilentlyContinue
                    $exchangeModules | Import-Module -Function 'Get-AdminAuditLogConfig' | Out-Null
                }
                Write-Note 'Security & Compliance: connected through the browser.'
            } catch {
                Write-Warning "The browser sign-in to Security & Compliance failed too: $($_.Exception.Message) Its checks will be skipped."
            }
            Clear-MtExoCache
        }
    }

    $context = Get-MgContext
    # One assessment, one account: results read as different people are not one picture of the tenant.
    $accounts = [ordered]@{}
    if ($context -and $context.Account) { $accounts['Microsoft Graph'] = [string]$context.Account }
    $azAccount = try { [string](Get-AzContext -ErrorAction Stop).Account.Id } catch { '' }
    if ($azAccount) { $accounts['Azure'] = $azAccount }
    $exoAccount = try { [string](@(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.State -eq 'Connected' })[0].UserPrincipalName) } catch { '' }
    if ($exoAccount) { $accounts['Exchange Online'] = $exoAccount }
    if (@($accounts.Values | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique).Count -gt 1) {
        Write-Warning "The services are signed in with different accounts ($(($accounts.GetEnumerator() | ForEach-Object { "$($_.Key): $($_.Value)" }) -join '; ')). The results then mix what each account may read. To use one account, sign out first (Disconnect-MgGraph; Disconnect-AzAccount; Disconnect-ExchangeOnline -Confirm:`$false) and run again."
    }
    if ($context) {
        $missing = @(Get-MtGraphScope -IncludePreview | Where-Object { $context.Scopes -notcontains $_ })
        if ($missing.Count -gt 0) {
            Write-Warning "The Microsoft Graph session lacks $($missing.Count) of the permissions Maester asks for, so some checks will be skipped or fail to read. -Detailed lists them."
            Write-Verbose "Missing Microsoft Graph permissions: $($missing -join ', ')"
        }
    }
}
if ($needsAzure) {
    $azContext = try { Get-AzContext -ErrorAction Stop } catch { $null }
    if ($azContext) {
        Write-Note "Azure: already signed in as $($azContext.Account)."
    } elseif ($SkipConnect) {
        Write-Warning 'There is no Azure session, so the Azure and Defender for Endpoint scores will show as not connected. Sign in with Connect-AzAccount first.'
    } else {
        Write-Note 'A second sign-in window opens, for Azure.'
        Connect-AzAccount -Verbose:$detail | Out-Null
    }
}
if (-not (& $hasScope)) {
    Write-Warning "The session does not hold $requiredScope, so Secure Score cannot be read. Sign in with an account that can consent to it, or connect with an app registration that has it, then run again with -SkipConnect."
}

# ---- 4. Run Maester with Secure Score turned on
Write-Step 4 $(if ($ScoreOnly) { 'Running the Secure Score check' } else { 'Running Maester (all tests; this can take several minutes)' })
$runFolder = Join-Path -Path $OutputRoot -ChildPath (Get-Date -Format 'yyyyMMdd-HHmmss')
New-Item -Path $runFolder -ItemType Directory -Force | Out-Null

if (-not $ConfigPath) {
    $candidate = Join-Path -Path (Get-Location).ProviderPath -ChildPath 'maester-config.json'
    if (Test-Path -LiteralPath $candidate) { $ConfigPath = $candidate }
}
$config = @()
if ($ConfigPath) {
    if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "The configuration file was not found: $ConfigPath" }
    $config += (Resolve-Path -LiteralPath $ConfigPath).ProviderPath
    Write-Note "Configuration: $($config[0])"
}
# Merged over the file, so Secure Score is on for this run whatever the file says.
$scores = @('SecureScore')
if ($IncludeAzureScore) { $scores += 'AzureSecureScore' }
if ($IncludeDefenderScore) { $scores += 'DefenderForEndpoint' }
$config += @{ GlobalSettings = @{ MicrosoftScores = $scores } }

$run = @{
    Config       = $config
    OutputFolder = $runFolder
    PassThru     = $true
    Verbose      = $detail
}
if ($ScoreOnly) { $run.TestId = 'MT.1264' }
# With -ScoreOnly or -SkipConnect the session may hold fewer permissions than a full run asks for.
# Maester then runs with what the session has, and a test that lacks a permission is skipped.
if ($ScoreOnly -or $SkipConnect) { $run.SkipGraphConnect = $true }
if ($DisableTelemetry) {
    $run.DisableTelemetry = $true
    Write-Note 'Usage telemetry: off for this run.'
} elseif ($env:MAESTER_DISABLE_TELEMETRY -and $env:MAESTER_DISABLE_TELEMETRY -notin '0', 'false') {
    Write-Note 'Usage telemetry: off (MAESTER_DISABLE_TELEMETRY is set).'
} else {
    Write-Note 'Usage telemetry: on, as in Maester. Add -DisableTelemetry to send nothing.'
}
$results = Invoke-Maester @run

$secureScore = if ($results -and $results.PSObject.Properties['MicrosoftScores']) { $results.MicrosoftScores.SecureScore } else { $null }
if (-not $secureScore) {
    throw "The run finished but holds no Secure Score. The results are in $runFolder. Check that the sign-in holds $requiredScope."
}
if ($secureScore.Status -ne 'Available') {
    throw "Secure Score could not be read ($($secureScore.Status)): $($secureScore.Reason). The results are in $runFolder."
}
Write-Note "Secure Score: $($secureScore.Percentage)% ($($secureScore.CurrentScore) of $($secureScore.MaxScore) points), $(@($secureScore.Actions).Count) scored actions."
if ($IncludeAzureScore) {
    $azureScore = if ($results.MicrosoftScores.PSObject.Properties['AzureSecureScore']) { $results.MicrosoftScores.AzureSecureScore } else { $null }
    if ($azureScore -and $azureScore.Status -eq 'Available') { Write-Note "Azure secure score: $($azureScore.Percentage)% across $($azureScore.SubscriptionCount) subscription(s). In the HTML report." }
    else { Write-Warning "Azure secure score was not read: $(if ($azureScore) { "$($azureScore.Status). $($azureScore.Reason)" } else { 'no answer' })" }
}
if ($IncludeDefenderScore) {
    $deviceScore = if ($results.MicrosoftScores.PSObject.Properties['DefenderForEndpoint']) { $results.MicrosoftScores.DefenderForEndpoint } else { $null }
    if ($deviceScore -and $deviceScore.Status -eq 'Available') { Write-Note "Defender for Endpoint: exposure score $($deviceScore.ExposureScore) ($($deviceScore.ExposureLevel)), device score $($deviceScore.DeviceScore) points. In the HTML report." }
    else { Write-Warning "Defender for Endpoint scores were not read: $(if ($deviceScore) { "$($deviceScore.Status). $($deviceScore.Reason)" } else { 'no answer' })" }
}

# ---- 5. Word documents
Write-Step 5 'Writing the Word documents'
$export = @{
    MaesterResults = $results
    OutputFolder   = $runFolder
    Audience       = $Audience
    Verbose        = $detail
}
if ($BrandingFile) { $export.BrandingFile = $BrandingFile }
if ($PSBoundParameters.ContainsKey('PreparedBy')) { $export.PreparedBy = $PreparedBy }
if ($PSBoundParameters.ContainsKey('PreparedFor')) { $export.PreparedFor = $PreparedFor }

# An earlier run to compare with: the one named, or the newest earlier run of this tenant under the output root.
if (-not $NoComparison) {
    $earlier = $null
    if ($CompareWith) {
        if (Test-Path -LiteralPath $CompareWith) { $earlier = (Resolve-Path -LiteralPath $CompareWith).ProviderPath }
        else { Write-Warning "The run to compare with was not found: $CompareWith" }
    } else {
        $tenantId = if ($results.PSObject.Properties['TenantId']) { [string]$results.TenantId } else { '' }
        $candidates = Get-ChildItem -Path $OutputRoot -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -ne $runFolder } | Sort-Object -Property Name -Descending | Select-Object -First 5
        foreach ($folder in $candidates) {
            $file = Get-ChildItem -Path $folder.FullName -Filter 'TestResults-*.json' -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match '^TestResults-[\d-]+\.json$' } | Sort-Object -Property Name -Descending | Select-Object -First 1
            if (-not $file) { continue }
            try { $candidateTenant = [string]((Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json).TenantId) } catch { continue }
            if (-not $tenantId -or $candidateTenant -eq $tenantId) { $earlier = $file.FullName; break }
        }
    }
    if ($earlier) {
        $export.PreviousPath = $earlier
        Write-Note "Comparing with the earlier run in $(Split-Path -Path (Split-Path -Path $earlier -Parent) -Leaf). The technical action list starts with what changed. -NoComparison turns this off."
    } else {
        Write-Note 'No earlier run of this tenant found here, so there is no comparison. The next run will compare with this one.'
    }
}
$documents = @(Export-MtWordReport @export)
foreach ($document in $documents) { Write-Note $document.Name }

$elapsed = [int]((Get-Date) - $started).TotalSeconds
Write-Information -MessageData "Done in ${elapsed}s. Everything is in $runFolder" -InformationAction Continue
Write-Information -MessageData 'These files hold data of a real tenant. Keep them out of any repository.' -InformationAction Continue
