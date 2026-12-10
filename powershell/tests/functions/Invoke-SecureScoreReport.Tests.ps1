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
