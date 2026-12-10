Describe 'Invoke-SecureScoreReport.ps1' {
    BeforeAll {
        # The run script end to end, with nothing connected and made-up Contoso answers in place of Microsoft
        # Graph. The script loads the module itself, so Pester mocks would not survive: the stand-ins are global
        # functions, which PowerShell finds before a cmdlet of the same name. They are removed in AfterAll.
        $script:RunScript = (Resolve-Path "$PSScriptRoot/../../../Invoke-SecureScoreReport.ps1").ProviderPath
        $script:Root = Join-Path ([System.IO.Path]::GetTempPath()) "mt-run-script-$([guid]::NewGuid().ToString('N'))"
        New-Item -Path $script:Root -ItemType Directory -Force | Out-Null
        $script:TelemetryBefore = $env:MAESTER_DISABLE_TELEMETRY
        $env:MAESTER_DISABLE_TELEMETRY = '1'

        # The stand-in writes each address it is asked for to this file (a global function cannot see the test's variables).
        $script:CallsBefore = $env:MT_RUN_SCRIPT_GRAPH_CALLS
        $env:MT_RUN_SCRIPT_GRAPH_CALLS = Join-Path $script:Root 'graph-calls.txt'
        function global:Get-MgContext {
            [pscustomobject]@{
                Scopes = @('SecurityEvents.Read.All', 'Directory.Read.All'); Account = 'assessment@contoso.onmicrosoft.com'
                TenantId = '11111111-2222-3333-4444-555555555555'; Environment = 'Global'; AuthType = 'Delegated'; ClientId = '00000000-0000-0000-0000-000000000001'; AppName = 'Stand-in'
            }
        }
        function global:Get-MgEnvironment { [pscustomobject]@{ Name = 'Global'; GraphEndpoint = 'https://graph.microsoft.com' } }
        function global:Invoke-Item { }
        function global:Invoke-MgGraphRequest {
            [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Stand-in with the parameters callers pass.')]
            param($Method, $Uri, $Headers, $OutputType, $Body, $ContentType)
            Add-Content -LiteralPath $env:MT_RUN_SCRIPT_GRAPH_CALLS -Value "$Uri"
            $context = 'https://graph.microsoft.com/v1.0/$metadata#stand-in'
            if ("$Uri" -match 'security/secureScoreControlProfiles') {
                return [pscustomobject]@{ '@odata.context' = $context; value = @(
                        [pscustomobject]@{ id = 'AdminMFAV2'; maxScore = 10; title = 'Require MFA for administrators'; service = 'AzureAD'; controlCategory = 'Identity'; userImpact = 'Low'; implementationCost = 'Low'; actionType = 'Config'; rank = 1; threats = @('Account Breach'); remediation = '<p>Turn it on.</p>'; actionUrl = 'https://example.com/mfa' },
                        [pscustomobject]@{ id = 'BlockLegacyAuthentication'; maxScore = 8; title = 'Block legacy authentication'; service = 'AzureAD'; controlCategory = 'Identity'; threats = @('Password Cracking') },
                        [pscustomobject]@{ id = 'mdo_safelinks'; maxScore = 9; title = 'Create Safe Links policies'; service = 'MDO'; controlCategory = 'Apps'; threats = @('Phishing') }
                    )
                }
            }
            if ("$Uri" -match 'security/secureScores') {
                return [pscustomobject]@{ '@odata.context' = $context; value = @(
                        [pscustomobject]@{
                            createdDateTime = '2026-11-03T00:00:00Z'; currentScore = 12.38; maxScore = 27
                            controlScores = @(
                                [pscustomobject]@{ controlName = 'AdminMFAV2'; score = 5; controlCategory = 'Identity' },
                                [pscustomobject]@{ controlName = 'BlockLegacyAuthentication'; score = 7.38; controlCategory = 'Identity' },
                                [pscustomobject]@{ controlName = 'mdo_safelinks'; score = 0; controlCategory = 'Apps' }
                            )
                            averageComparativeScores = @([pscustomobject]@{ basis = 'AllTenants'; averageScore = 41.2 })
                        },
                        [pscustomobject]@{ createdDateTime = '2026-11-02T00:00:00Z'; currentScore = 10; maxScore = 27; controlScores = @(); averageComparativeScores = @() }
                    )
                }
            }
            if ("$Uri" -match '/organization') {
                return [pscustomobject]@{ '@odata.context' = $context; value = @([pscustomobject]@{ id = '11111111-2222-3333-4444-555555555555'; displayName = 'Contoso'; verifiedDomains = @([pscustomobject]@{ name = 'contoso.onmicrosoft.com'; isDefault = $true; isInitial = $true }) }) }
            }
            throw "Stand-in Microsoft Graph has no answer for $Uri"
        }

        Push-Location $script:Root
        try {
            $script:Output = & $script:RunScript -ScoreOnly -SkipConnect -SkipInstall -DisableTelemetry -Quiet -PreparedFor 'Contoso' -OutputRoot (Join-Path $script:Root 'Output') 3>&1 6>&1
        } finally {
            Pop-Location
        }
        $script:GraphCalls = @(Get-Content -LiteralPath $env:MT_RUN_SCRIPT_GRAPH_CALLS -ErrorAction SilentlyContinue)
        $script:RunFolder = Get-ChildItem -Path (Join-Path $script:Root 'Output') -Directory | Select-Object -First 1
    }

    AfterAll {
        Remove-Item -Path Function:\Get-MgContext, Function:\Get-MgEnvironment, Function:\Invoke-Item, Function:\Invoke-MgGraphRequest -ErrorAction SilentlyContinue
        $env:MT_RUN_SCRIPT_GRAPH_CALLS = $script:CallsBefore
        $env:MAESTER_DISABLE_TELEMETRY = $script:TelemetryBefore
        Remove-Item -Path $script:Root -Recurse -Force -ErrorAction SilentlyContinue
    }

    It 'reads Secure Score through Microsoft Graph and nothing else' {
        ($script:GraphCalls | Where-Object { $_ -match 'security/secureScores' }) | Should -Not -BeNullOrEmpty
        ($script:GraphCalls | Where-Object { $_ -match 'security/secureScoreControlProfiles' }) | Should -Not -BeNullOrEmpty
    }

    It 'writes one dated run folder with the results file and the HTML report' {
        $script:RunFolder.Name | Should -Match '^\d{8}-\d{6}$'
        $results = Get-ChildItem -Path $script:RunFolder.FullName -Filter 'TestResults-*.json' | Where-Object Name -NotMatch 'affected-objects'
        $results | Should -HaveCount 1
        (Get-ChildItem -Path $script:RunFolder.FullName -Filter 'TestResults-*.html') | Should -HaveCount 1

        $score = (Get-Content -LiteralPath $results.FullName -Raw | ConvertFrom-Json).MicrosoftScores.SecureScore
        $score.Status | Should -Be 'Available'
        $score.CurrentScore | Should -Be 12.38
        $score.MaxScore | Should -Be 27
        @($score.Actions).Count | Should -Be 3
    }

    It 'writes the three Secure Score Word documents and no findings document for a score-only run' {
        $names = (Get-ChildItem -Path $script:RunFolder.FullName -Filter '*.docx').Name
        $names | Should -Contain 'Secure Score - Executive summary.docx'
        $names | Should -Contain 'Secure Score - Technical action list.docx'
        $names | Should -Contain 'Secure Score - Implementation plan.docx'
    }

    It 'ends by saying where everything is' {
        ($script:Output | Out-String) | Should -Match 'Done in \d+s'
    }
}

# Not on the code coverage leg (Linux in the build-validation workflow). Every run of the script loads the Maester
# module again, and seven more loads inside the one long coverage process ended with the runner being shut down
# for memory (exit code 137), twice, at the same point. Windows and macOS run these tests file by file.
Describe 'Invoke-SecureScoreReport.ps1 sign-in order' -Skip:($env:PESTER_COVERAGE -eq 'true') {
    BeforeAll {
        # A full run signs in to several services, and the order matters on Windows: Microsoft Graph first and
        # alone, SharePoint Online second, the rest in one call, then a browser retry for Security & Compliance.
        # Here Connect-Maester and Invoke-Maester are global ALIASES to stand-ins (an alias is found before the
        # module's own command, also after the script loads the module), so no service is contacted and no test
        # runs. Each stand-in writes what it was called with to a file, one JSON line per call.
        $script:RunScript = (Resolve-Path "$PSScriptRoot/../../../Invoke-SecureScoreReport.ps1").ProviderPath
        $script:Root = Join-Path ([System.IO.Path]::GetTempPath()) "mt-sign-in-$([guid]::NewGuid().ToString('N'))"
        New-Item -Path $script:Root -ItemType Directory -Force | Out-Null
        $script:CallsBefore = $env:MT_RUN_SCRIPT_CALLS
        $script:AzureBefore = $env:MT_RUN_SCRIPT_AZURE_ACCOUNT

        function global:Get-MgContext {
            [pscustomobject]@{ Scopes = @('SecurityEvents.Read.All', 'Directory.Read.All'); Account = 'assessment@contoso.onmicrosoft.com'; TenantId = '11111111-2222-3333-4444-555555555555'; Environment = 'Global' }
        }
        function global:Get-MgEnvironment { [pscustomobject]@{ Name = 'Global'; GraphEndpoint = 'https://graph.microsoft.com' } }
        function global:Invoke-MgGraphRequest {
            [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Stand-in with the parameters callers pass.')]
            param($Method, $Uri, $Headers, $OutputType, $Body, $ContentType)
            if ("$Uri" -match 'domains') { return [pscustomobject]@{ value = @([pscustomobject]@{ id = 'contoso.com'; isInitial = $false }, [pscustomobject]@{ id = 'contoso.onmicrosoft.com'; isInitial = $true }) } }
            throw "Stand-in Microsoft Graph has no answer for $Uri"
        }
        function global:Get-AzContext { if ($env:MT_RUN_SCRIPT_AZURE_ACCOUNT) { [pscustomobject]@{ Account = [pscustomobject]@{ Id = $env:MT_RUN_SCRIPT_AZURE_ACCOUNT } } } else { throw 'No Azure session.' } }
        function global:Get-ConnectionInformation { @() }
        function global:Connect-IPPSSession {
            [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Stand-in with the parameters the script passes.')]
            param([switch] $DisableWAM, [switch] $ShowBanner)
            Add-Content -LiteralPath $env:MT_RUN_SCRIPT_CALLS -Value (@{ Command = 'Connect-IPPSSession'; DisableWAM = [bool]$DisableWAM } | ConvertTo-Json -Compress)
        }
        function global:Connect-MtRunScriptStandIn {
            [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Stand-in with the parameters the script passes.')]
            param([string[]] $Service, [switch] $IncludePreview, [string] $SharePointClientId, [string] $SharePointAdminUrl, [string] $GraphClientId, [string] $TenantId)
            Add-Content -LiteralPath $env:MT_RUN_SCRIPT_CALLS -Value (@{ Command = 'Connect-Maester'; Service = @($Service); IncludePreview = [bool]$IncludePreview; SharePointClientId = $SharePointClientId; SharePointAdminUrl = $SharePointAdminUrl; GraphClientId = $GraphClientId; TenantId = $TenantId } | ConvertTo-Json -Compress)
        }
        function global:Invoke-MtRunScriptStandIn {
            [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Stand-in with the parameters the script passes.')]
            param($Config, [string] $OutputFolder, [switch] $PassThru, [string[]] $TestId, [switch] $SkipGraphConnect, [switch] $DisableTelemetry)
            $scores = @($Config | Where-Object { $_ -is [hashtable] } | ForEach-Object { $_.GlobalSettings.MicrosoftScores })
            Add-Content -LiteralPath $env:MT_RUN_SCRIPT_CALLS -Value (@{ Command = 'Invoke-Maester'; TestId = @($TestId | Where-Object { $_ }); SkipGraphConnect = [bool]$SkipGraphConnect; DisableTelemetry = [bool]$DisableTelemetry; Scores = $scores } | ConvertTo-Json -Compress)
            $action = { param($Id, $Title, $Service, $Score, $Max) [pscustomobject]@{ Id = $Id; Title = $Title; Category = 'Identity'; Service = $Service; Status = 'ToAddress'; Score = $Score; MaxScore = $Max; UserImpact = 'Low'; ImplementationCost = 'Low'; Threats = @('Account Breach'); Remediation = ''; ActionUrl = 'https://example.com/action' } }
            [pscustomobject]@{
                TenantName = 'Contoso'; TenantId = '11111111-2222-3333-4444-555555555555'; ExecutedAt = '2026-11-03T10:00:00Z'
                MicrosoftScores = [pscustomobject]@{ SecureScore = [pscustomobject]@{
                        Status = 'Available'; CreatedAt = '2026-11-03T00:00:00Z'; CurrentScore = 5; MaxScore = 28; Percentage = 17.86
                        Comparative = @(); ComparativeCategories = @(); Categories = @(); Trend = @(); UnscoredActions = @()
                        Actions = @((& $action 'AdminMFAV2' 'Require MFA for administrators' 'AzureAD' 0 20), (& $action 'BlockLegacyAuthentication' 'Block legacy authentication' 'AzureAD' 5 8))
                    }
                }
                Tests = @()
            }
        }
        Set-Alias -Name Connect-Maester -Value Connect-MtRunScriptStandIn -Scope Global
        Set-Alias -Name Invoke-Maester -Value Invoke-MtRunScriptStandIn -Scope Global

        # Runs the script with the stand-ins and returns the calls it made and everything it wrote to the screen.
        function Invoke-RunScriptWithStandIn {
            param([hashtable] $Argument = @{}, [string] $AzureAccount = '')
            $folder = Join-Path $script:Root ([guid]::NewGuid().ToString('N'))
            New-Item -Path $folder -ItemType Directory -Force | Out-Null
            $env:MT_RUN_SCRIPT_CALLS = Join-Path $folder 'calls.jsonl'
            $env:MT_RUN_SCRIPT_AZURE_ACCOUNT = $AzureAccount
            Push-Location $folder
            try { $output = & $script:RunScript -SkipInstall -DisableTelemetry -NoComparison -Audience Executive -OutputRoot (Join-Path $folder 'Output') @Argument 3>&1 6>&1 } finally { Pop-Location }
            [pscustomobject]@{
                Calls  = @(Get-Content -LiteralPath $env:MT_RUN_SCRIPT_CALLS -ErrorAction SilentlyContinue | ForEach-Object { $_ | ConvertFrom-Json })
                Text   = ($output | Out-String)
                Folder = $folder
            }
        }
    }

    AfterAll {
        Remove-Item -Path Alias:\Connect-Maester, Alias:\Invoke-Maester -Force -ErrorAction SilentlyContinue
        Remove-Item -Path Function:\Get-MgContext, Function:\Get-MgEnvironment, Function:\Invoke-MgGraphRequest, Function:\Get-AzContext, Function:\Get-ConnectionInformation, Function:\Connect-IPPSSession, Function:\Connect-MtRunScriptStandIn, Function:\Invoke-MtRunScriptStandIn -ErrorAction SilentlyContinue
        $env:MT_RUN_SCRIPT_CALLS = $script:CallsBefore
        $env:MT_RUN_SCRIPT_AZURE_ACCOUNT = $script:AzureBefore
        Remove-Item -Path $script:Root -Recurse -Force -ErrorAction SilentlyContinue
    }

    Context 'A full run with a SharePoint client ID' {
        BeforeAll {
            $script:Full = Invoke-RunScriptWithStandIn -Argument @{ SharePointClientId = '00000000-0000-0000-0000-00000000aaaa' }
            $script:Connects = @($script:Full.Calls | Where-Object Command -EQ 'Connect-Maester')
        }

        It 'signs in to Microsoft Graph first and on its own, with the preview permissions' {
            @($script:Connects[0].Service) | Should -Be @('Graph')
            $script:Connects[0].IncludePreview | Should -BeTrue
        }

        It 'signs in to SharePoint Online second, with the admin address worked out from the initial domain' {
            @($script:Connects[1].Service) | Should -Be @('SharePointOnline')
            $script:Connects[1].SharePointClientId | Should -Be '00000000-0000-0000-0000-00000000aaaa'
            $script:Connects[1].SharePointAdminUrl | Should -Be 'https://contoso-admin.sharepoint.com'
        }

        It 'signs in to the remaining services in one call, after those two' {
            $script:Connects | Should -HaveCount 3
            @($script:Connects[2].Service) | Should -Be @('Azure', 'ExchangeOnline', 'SecurityCompliance', 'Teams', 'Dataverse')
        }

        It 'retries Security & Compliance through the browser when it did not connect' {
            $retry = @($script:Full.Calls | Where-Object Command -EQ 'Connect-IPPSSession')
            $retry | Should -HaveCount 1
            $retry[0].DisableWAM | Should -BeTrue
            $script:Full.Text | Should -Match 'Security & Compliance: connected through the browser'
        }

        It 'runs every test with Secure Score turned on and telemetry off, after signing in' {
            $run = @($script:Full.Calls | Where-Object Command -EQ 'Invoke-Maester')
            $run | Should -HaveCount 1
            @($run[0].Scores) | Should -Contain 'SecureScore'
            @($run[0].TestId).Count | Should -Be 0
            $run[0].SkipGraphConnect | Should -BeFalse
            $run[0].DisableTelemetry | Should -BeTrue
            $script:Full.Calls[-1].Command | Should -Be 'Invoke-Maester'
        }

        It 'writes the document that was asked for' {
            (Get-ChildItem -Path (Join-Path $script:Full.Folder 'Output') -Filter '*.docx' -Recurse).Name | Should -Be @('Secure Score - Executive summary.docx')
        }
    }

    Context 'Variations' {
        It 'leaves SharePoint Online out, and says so, when there is no client ID' {
            $run = Invoke-RunScriptWithStandIn
            $connects = @($run.Calls | Where-Object Command -EQ 'Connect-Maester')

            $connects | Should -HaveCount 2
            @($connects[0].Service) | Should -Be @('Graph')
            @($connects[1].Service) | Should -Not -Contain 'SharePointOnline'
            $run.Text | Should -Match 'SharePoint Online is left out: it needs -SharePointClientId'
        }

        It 'signs in only to the services named with -Service, Graph always first' {
            $run = Invoke-RunScriptWithStandIn -Argument @{ Service = 'Exchange' }
            $connects = @($run.Calls | Where-Object Command -EQ 'Connect-Maester')

            $connects | Should -HaveCount 2
            @($connects[0].Service) | Should -Be @('Graph')
            @($connects[1].Service) | Should -Be @('ExchangeOnline')
            @($run.Calls | Where-Object Command -EQ 'Connect-IPPSSession') | Should -HaveCount 0
        }

        It 'passes an own app registration and tenant to the Microsoft Graph sign-in' {
            $run = Invoke-RunScriptWithStandIn -Argument @{ Service = 'Graph'; GraphClientId = '00000000-0000-0000-0000-00000000bbbb'; TenantId = '11111111-2222-3333-4444-555555555555' }
            $connects = @($run.Calls | Where-Object Command -EQ 'Connect-Maester')

            $connects | Should -HaveCount 1
            $connects[0].GraphClientId | Should -Be '00000000-0000-0000-0000-00000000bbbb'
            $connects[0].TenantId | Should -Be '11111111-2222-3333-4444-555555555555'
        }

        It 'warns when the services are signed in with different accounts' {
            $run = Invoke-RunScriptWithStandIn -Argument @{ Service = 'Azure' } -AzureAccount 'admin@contoso.onmicrosoft.com'

            $run.Text | Should -Match 'signed in with different accounts'
            $run.Text | Should -Match 'Microsoft Graph: assessment@contoso\.onmicrosoft\.com'
        }

        It 'does not warn when every service uses the same account' {
            $run = Invoke-RunScriptWithStandIn -Argument @{ Service = 'Azure' } -AzureAccount 'assessment@contoso.onmicrosoft.com'

            $run.Text | Should -Not -Match 'signed in with different accounts'
        }
    }
}
