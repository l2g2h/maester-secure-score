Describe 'Get-MtSecureScoreSummary' {
    BeforeAll {
        Import-Module $PSScriptRoot/../../Maester.psd1 -Force
        . "$PSScriptRoot/../helpers/Use-MtModuleFunction.ps1"
        Use-MtModuleFunction -Name Get-MtSecureScoreSummary

        function Get-FakeSnapshot {
            param([string] $Date, [double] $Current, [double] $Max, [object[]] $Controls = @(), [object[]] $Averages = @())
            [pscustomobject]@{
                createdDateTime          = $Date
                currentScore             = $Current
                maxScore                 = $Max
                controlScores            = @($Controls)
                averageComparativeScores = @($Averages)
            }
        }
        function Get-FakeControlScore {
            param([string] $Name, [double] $Score, [string] $Category)
            [pscustomobject]@{ controlName = $Name; score = $Score; controlCategory = $Category }
        }
    }

    BeforeEach {
        $script:Scopes = @('Directory.Read.All', 'SecurityEvents.Read.All')
        $script:Connected = $true
        # Microsoft Graph lists the snapshots newest first.
        $script:Snapshots = [pscustomobject]@{
            value = @(
                (Get-FakeSnapshot -Date '2026-11-03T00:00:00Z' -Current 150 -Max 300 -Controls @(
                        (Get-FakeControlScore -Name 'AdminMFAV2' -Score 10 -Category 'Identity'),
                        (Get-FakeControlScore -Name 'BlockLegacyAuthentication' -Score 4 -Category 'Identity'),
                        (Get-FakeControlScore -Name 'mdo_safelinks' -Score 9 -Category 'Apps'),
                        (Get-FakeControlScore -Name 'dlp_datalossprevention' -Score 0 -Category 'Data')
                    ) -Averages @(
                        [pscustomobject]@{ basis = 'AllTenants'; averageScore = 41.256 },
                        [pscustomobject]@{
                            basis = 'TotalSeats'; averageScore = 47.5
                            SeatSizeRangeLowerValue = '101'; SeatSizeRangeUpperValue = '250'
                            appsScore = 30.126; appsScoreMax = 90; dataScore = 1.5; dataScoreMax = 6
                            identityScore = 20; identityScoreMax = 40; infrastructureScore = 0; infrastructureScoreMax = 0
                        }
                    )),
                (Get-FakeSnapshot -Date '2026-11-02T00:00:00Z' -Current 120 -Max 300),
                (Get-FakeSnapshot -Date '2026-11-01T00:00:00Z' -Current 100 -Max 250)
            )
        }
        $script:Profiles = @(
            [pscustomobject]@{
                id = 'AdminMFAV2'; maxScore = 10; title = 'Require MFA for administrators'; service = 'AzureAD'; controlCategory = 'Identity'
                userImpact = 'Low'; implementationCost = 'Low'; actionType = 'Config'; rank = 1; threats = @('Account Breach')
                remediation = '<p>Turn it on.</p>'; remediationImpact = 'Admins register for MFA.'; actionUrl = 'https://example.com/mfa'
                controlStateUpdates = @([pscustomobject]@{ state = 'Default' }, [pscustomobject]@{ state = 'Reviewed' })
            },
            [pscustomobject]@{ id = 'BlockLegacyAuthentication'; maxScore = 8; title = 'Block legacy authentication'; service = 'AzureAD'; controlCategory = 'Identity' },
            [pscustomobject]@{ id = 'mdo_safelinks'; maxScore = 9; title = 'Create Safe Links policies'; service = 'MDO'; controlCategory = 'Apps' },
            [pscustomobject]@{ id = 'mda_okta_unscored'; maxScore = 5; title = 'Connect Okta'; service = 'MCAS'; controlCategory = 'Apps'; actionUrl = 'https://example.com/okta'; remediation = '<p>Connect it.</p>' },
            [pscustomobject]@{ id = 'old_retired'; maxScore = 3; title = 'Retired action'; service = 'MCAS'; controlCategory = 'Apps'; deprecated = $true }
        )

        Mock -ModuleName Maester Test-MtConnection { $script:Connected }
        Mock -ModuleName Maester Get-MgContext { [pscustomobject]@{ Scopes = $script:Scopes } }
        Mock -ModuleName Maester Invoke-MtGraphRequest { $script:Snapshots } -ParameterFilter { $RelativeUri -eq 'security/secureScores' }
        Mock -ModuleName Maester Invoke-MtGraphRequest { $script:Profiles } -ParameterFilter { $RelativeUri -eq 'security/secureScoreControlProfiles' }
    }

    Context 'Opt-in' {
        It 'returns nothing and makes no request when the session does not hold the permission' {
            $script:Scopes = @('Directory.Read.All', 'Policy.Read.All')

            Get-MtSecureScoreSummary | Should -BeNullOrEmpty

            Should -Invoke -ModuleName Maester Invoke-MtGraphRequest -Exactly 0
        }

        It 'returns nothing and makes no request when Microsoft Graph is not connected' {
            $script:Connected = $false

            Get-MtSecureScoreSummary | Should -BeNullOrEmpty

            Should -Invoke -ModuleName Maester Invoke-MtGraphRequest -Exactly 0
        }

        It 'reads when the session holds SecurityEvents.ReadWrite.All' {
            $script:Scopes = @('SecurityEvents.ReadWrite.All')

            (Get-MtSecureScoreSummary).Status | Should -Be 'Available'
        }

        It 'does not bypass the session cache and asks for one page of the requested days' {
            Get-MtSecureScoreSummary -Days 30 | Out-Null

            Should -Invoke -ModuleName Maester Invoke-MtGraphRequest -Exactly 1 -ParameterFilter {
                $RelativeUri -eq 'security/secureScores' -and $QueryParameters['$top'] -eq 30 -and $DisablePaging -and -not $DisableCache
            }
        }
    }

    Context 'Latest score' {
        It 'returns the newest snapshot as the current score' {
            $result = Get-MtSecureScoreSummary

            $result.Status | Should -Be 'Available'
            $result.CurrentScore | Should -Be 150
            $result.MaxScore | Should -Be 300
            $result.Percentage | Should -Be 50
            $result.CreatedAt | Should -Be '2026-11-03T00:00:00Z'
        }

        It 'gives no percentage when the maximum is zero' {
            $script:Snapshots = [pscustomobject]@{ value = @((Get-FakeSnapshot -Date '2026-11-03T00:00:00Z' -Current 0 -Max 0)) }

            $result = Get-MtSecureScoreSummary

            $result.Status | Should -Be 'Available'
            $result.Percentage | Should -BeNullOrEmpty
        }

        It 'formats a date that arrives as a DateTime in UTC' {
            $script:Snapshots = [pscustomobject]@{
                value = @([pscustomobject]@{
                        createdDateTime = [datetime]::new(2026, 11, 3, 0, 0, 0, [System.DateTimeKind]::Utc)
                        currentScore = 1; maxScore = 2; controlScores = @(); averageComparativeScores = @()
                    })
            }

            (Get-MtSecureScoreSummary).CreatedAt | Should -Be '2026-11-03T00:00:00Z'
        }
    }

    Context 'Trend' {
        It 'returns one point per snapshot, oldest first' {
            $trend = @((Get-MtSecureScoreSummary).Trend)

            $trend.Count | Should -Be 3
            $trend[0].Date | Should -Be '2026-11-01T00:00:00Z'
            $trend[0].Percentage | Should -Be 40
            $trend[2].Date | Should -Be '2026-11-03T00:00:00Z'
            $trend[2].CurrentScore | Should -Be 150
        }
    }

    Context 'Categories' {
        It 'sums the points of each category and takes the maximum from the control profiles' {
            $categories = @((Get-MtSecureScoreSummary).Categories)
            $identity = $categories | Where-Object Category -EQ 'Identity'

            $identity.Controls | Should -Be 2
            $identity.CurrentScore | Should -Be 14
            $identity.MaxScore | Should -Be 18
            $identity.Percentage | Should -Be 77.78
        }

        It 'gives a category no maximum when one of its controls has no profile' {
            $data = @((Get-MtSecureScoreSummary).Categories) | Where-Object Category -EQ 'Data'

            $data.CurrentScore | Should -Be 0
            $data.MaxScore | Should -BeNullOrEmpty
            $data.Percentage | Should -BeNullOrEmpty
        }

        It 'still returns the categories when the control profiles cannot be read' {
            Mock -ModuleName Maester Invoke-MtGraphRequest { throw 'profiles unavailable' } -ParameterFilter { $RelativeUri -eq 'security/secureScoreControlProfiles' }

            $result = Get-MtSecureScoreSummary

            $result.Status | Should -Be 'Available'
            @($result.Categories).Count | Should -Be 3
            @($result.Categories | Where-Object { $null -ne $_.MaxScore }).Count | Should -Be 0
        }
    }

    Context 'Comparison' {
        It 'returns the averages of the latest snapshot as percentages' {
            $comparative = @((Get-MtSecureScoreSummary).Comparative)

            $comparative.Count | Should -Be 2
            ($comparative | Where-Object Basis -EQ 'AllTenants').AveragePercentage | Should -Be 41.26
            ($comparative | Where-Object Basis -EQ 'TotalSeats').AveragePercentage | Should -Be 47.5
        }

        It 'returns the seat range of the similar-size comparison' {
            $similar = @((Get-MtSecureScoreSummary).Comparative) | Where-Object Basis -EQ 'TotalSeats'

            $similar.SeatSizeFrom | Should -Be 101
            $similar.SeatSizeTo | Should -Be 250
        }

        It 'returns the average of each category that has a maximum, as a flat list' {
            $categories = @((Get-MtSecureScoreSummary).ComparativeCategories | Where-Object Basis -EQ 'TotalSeats')

            $categories.Category | Should -Be @('Apps', 'Data', 'Identity')
            ($categories | Where-Object Category -EQ 'Apps').AverageScore | Should -Be 30.13
            ($categories | Where-Object Category -EQ 'Apps').MaxScore | Should -Be 90
        }

        It 'returns no seat range and no categories when Microsoft Graph gives only the documented properties' {
            $result = Get-MtSecureScoreSummary
            $all = @($result.Comparative) | Where-Object Basis -EQ 'AllTenants'

            $all.SeatSizeFrom | Should -BeNullOrEmpty
            $all.SeatSizeTo | Should -BeNullOrEmpty
            @($result.ComparativeCategories | Where-Object Basis -EQ 'AllTenants').Count | Should -Be 0
        }

        It 'takes the comparison from the newest snapshot that has one' {
            # The newest day has no averages yet; the day before has them.
            $script:Snapshots = [pscustomobject]@{
                value = @(
                    (Get-FakeSnapshot -Date '2026-11-04T00:00:00Z' -Current 152 -Max 300),
                    (Get-FakeSnapshot -Date '2026-11-03T00:00:00Z' -Current 150 -Max 300 -Averages @(
                            [pscustomobject]@{ basis = 'TotalSeats'; averageScore = 47.5; SeatSizeRangeLowerValue = '101'; SeatSizeRangeUpperValue = '250'; appsScore = 30; appsScoreMax = 90 }
                        ))
                )
            }

            $result = Get-MtSecureScoreSummary

            $result.CreatedAt | Should -Be '2026-11-04T00:00:00Z'
            $result.CurrentScore | Should -Be 152
            ($result.Comparative | Where-Object Basis -EQ 'TotalSeats').AveragePercentage | Should -Be 47.5
            $result.ComparativeAsOf | Should -Be '2026-11-03T00:00:00Z'
            @($result.ComparativeCategories).Count | Should -Be 1
        }

        It 'returns no comparison when no snapshot has one' {
            $script:Snapshots = [pscustomobject]@{ value = @((Get-FakeSnapshot -Date '2026-11-04T00:00:00Z' -Current 152 -Max 300)) }

            $result = Get-MtSecureScoreSummary

            @($result.Comparative).Count | Should -Be 0
            $result.ComparativeAsOf | Should -BeNullOrEmpty
        }

        It 'survives the depth the results file is written to' {
            # Invoke-Maester writes the results with ConvertTo-Json -Depth 5, with the summary two levels down.
            $results = [pscustomobject]@{ MicrosoftScores = [pscustomobject]@{ SecureScore = Get-MtSecureScoreSummary } }

            $read = ($results | ConvertTo-Json -Depth 5 -WarningAction SilentlyContinue | ConvertFrom-Json).MicrosoftScores.SecureScore

            ($read.ComparativeCategories | Where-Object { $_.Basis -eq 'TotalSeats' -and $_.Category -eq 'Apps' }).MaxScore | Should -Be 90
            ($read.Comparative | Where-Object Basis -EQ 'TotalSeats').SeatSizeTo | Should -Be 250
            ($read.Categories | Where-Object Category -EQ 'Identity').CurrentScore | Should -Be 14
            ($read.Actions | Where-Object Id -EQ 'AdminMFAV2').Threats | Should -Be 'Account Breach'
            @($read.Trend).Count | Should -Be 3
        }
    }

    Context 'Unavailable' {
        It 'reports NoData when the tenant has no snapshot' {
            $script:Snapshots = [pscustomobject]@{ value = @() }

            $result = Get-MtSecureScoreSummary

            $result.Status | Should -Be 'NoData'
            $result.Reason | Should -Not -BeNullOrEmpty
        }

        It 'reports NotAuthorized when Microsoft Graph refuses the request' {
            Mock -ModuleName Maester Invoke-MtGraphRequest { throw 'Response status code does not indicate success: Forbidden (Forbidden).' } -ParameterFilter { $RelativeUri -eq 'security/secureScores' }

            (Get-MtSecureScoreSummary).Status | Should -Be 'NotAuthorized'
        }

        It 'reports Error with the message for any other failure' {
            Mock -ModuleName Maester Invoke-MtGraphRequest { throw 'The service is temporarily unavailable.' } -ParameterFilter { $RelativeUri -eq 'security/secureScores' }

            $result = Get-MtSecureScoreSummary

            $result.Status | Should -Be 'Error'
            $result.Reason | Should -Match 'temporarily unavailable'
        }
    }

    Context 'Actions' {
        It 'returns one action per scored control with its points, status and profile details' {
            $actions = @((Get-MtSecureScoreSummary).Actions)

            $actions.Count | Should -Be 4
            $mfa = $actions | Where-Object Id -EQ 'AdminMFAV2'
            $mfa.Title | Should -Be 'Require MFA for administrators'
            $mfa.Service | Should -Be 'AzureAD'
            $mfa.Category | Should -Be 'Identity'
            $mfa.Score | Should -Be 10
            $mfa.MaxScore | Should -Be 10
            $mfa.Status | Should -Be 'Completed'
            $mfa.State | Should -Be 'Reviewed'
            $mfa.UserImpact | Should -Be 'Low'
            $mfa.Remediation | Should -Be '<p>Turn it on.</p>'
            $mfa.ActionUrl | Should -Be 'https://example.com/mfa'
            @($mfa.Threats) | Should -Be @('Account Breach')
        }

        It 'marks an action Partial with some of its points and ToAddress with none' {
            $actions = @((Get-MtSecureScoreSummary).Actions)

            ($actions | Where-Object Id -EQ 'BlockLegacyAuthentication').Status | Should -Be 'Partial'
            ($actions | Where-Object Id -EQ 'BlockLegacyAuthentication').Percentage | Should -Be 50
            ($actions | Where-Object Id -EQ 'dlp_datalossprevention').Status | Should -Be 'ToAddress'
        }

        It 'lists the action with the most points left first' {
            @((Get-MtSecureScoreSummary).Actions)[0].Id | Should -Be 'BlockLegacyAuthentication'
        }

        It 'keeps a scored control that has no profile, named by its id and without a maximum' {
            $action = @((Get-MtSecureScoreSummary).Actions) | Where-Object Id -EQ 'dlp_datalossprevention'

            $action.Title | Should -Be 'dlp_datalossprevention'
            $action.MaxScore | Should -BeNullOrEmpty
            $action.Remediation | Should -BeNullOrEmpty
        }

        It 'lists the actions the tenant is not scored on separately, without deprecated ones or remediation text' {
            $unscored = @((Get-MtSecureScoreSummary).UnscoredActions)

            $unscored.Count | Should -Be 1
            $unscored[0].Id | Should -Be 'mda_okta_unscored'
            $unscored[0].MaxScore | Should -Be 5
            $unscored[0].ActionUrl | Should -Be 'https://example.com/okta'
            $unscored[0].PSObject.Properties['Remediation'] | Should -BeNullOrEmpty
        }

        It 'returns the actions without details when the control profiles cannot be read' {
            Mock -ModuleName Maester Invoke-MtGraphRequest { throw 'profiles failed' } -ParameterFilter { $RelativeUri -eq 'security/secureScoreControlProfiles' }

            $result = Get-MtSecureScoreSummary

            @($result.Actions).Count | Should -Be 4
            @($result.UnscoredActions).Count | Should -Be 0
            (@($result.Actions) | Where-Object Id -EQ 'AdminMFAV2').MaxScore | Should -BeNullOrEmpty
        }
    }
}
