Describe 'Get-MtAzureSecureScoreSummary' {
    BeforeAll {
        Import-Module $PSScriptRoot/../../Maester.psd1 -Force
        . "$PSScriptRoot/../helpers/Use-MtModuleFunction.ps1"
        Use-MtModuleFunction -Name Get-MtAzureSecureScoreSummary
    }

    BeforeEach {
        $script:Connected = $true
        # Made-up subscriptions. Fabrikam Production carries most of the weight.
        $script:Rows = @(
            [pscustomobject]@{ subscriptionId = '00000000-0000-0000-0000-000000000001'; subscriptionName = 'Fabrikam Production'; current = 30; max = 60; weight = 300 },
            [pscustomobject]@{ subscriptionId = '00000000-0000-0000-0000-000000000002'; subscriptionName = 'Fabrikam Sandbox'; current = 10; max = 50; weight = 100 }
        )
        Mock -ModuleName Maester Test-MtConnection { $script:Connected }
        Mock -ModuleName Maester Invoke-MtAzureResourceGraphRequest { $script:Rows }
    }

    It 'Says not connected, and asks Azure nothing, without an Azure session' {
        $script:Connected = $false
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'NotConnected'
        $result.Reason | Should -Match 'Connect-Maester -Service Azure'
        Should -Invoke -ModuleName Maester Invoke-MtAzureResourceGraphRequest -Exactly 0
    }

    It 'Returns one row per subscription, lowest score first' {
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'Available'
        $result.SubscriptionCount | Should -Be 2
        $result.Subscriptions[0].Name | Should -Be 'Fabrikam Sandbox'
        $result.Subscriptions[0].Percentage | Should -Be 20
        $result.Subscriptions[1].Name | Should -Be 'Fabrikam Production'
        $result.Subscriptions[1].Percentage | Should -Be 50
        $result.Subscriptions[1].CurrentScore | Should -Be 30
        $result.Subscriptions[1].MaxScore | Should -Be 60
    }

    It 'Combines the subscriptions with their weights, not as an average of the rows' {
        # (30*300 + 10*100) / (60*300 + 50*100) = 10000 / 23000
        (Get-MtAzureSecureScoreSummary).Percentage | Should -Be 43.48
    }

    It 'Uses plain sums when no subscription has a weight' {
        foreach ($row in $script:Rows) { $row.weight = 0 }
        # (30 + 10) / (60 + 50)
        (Get-MtAzureSecureScoreSummary).Percentage | Should -Be 36.36
    }

    It 'Says no data when no subscription has a score' {
        $script:Rows = @()
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'NoData'
        $result.PSObject.Properties['Percentage'] | Should -BeNullOrEmpty
    }

    It 'Leaves the percentage empty for a subscription with no maximum' {
        $script:Rows = @([pscustomobject]@{ subscriptionId = '00000000-0000-0000-0000-000000000003'; subscriptionName = 'Fabrikam Empty'; current = 0; max = 0; weight = 0 })
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'Available'
        $result.Subscriptions[0].Percentage | Should -BeNullOrEmpty
        $result.Percentage | Should -BeNullOrEmpty
    }

    It 'Says not authorized when Azure Resource Graph refuses the query' {
        Mock -ModuleName Maester Invoke-MtAzureResourceGraphRequest { throw 'Error querying Azure Resource Graph. Status code: 403. Content: {}' }
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'NotAuthorized'
        $result.Reason | Should -Match '403'
    }

    It 'Says error, with the reason, for any other failure' {
        Mock -ModuleName Maester Invoke-MtAzureResourceGraphRequest { throw 'The request timed out.' }
        $result = Get-MtAzureSecureScoreSummary
        $result.Status | Should -Be 'Error'
        $result.Reason | Should -Be 'The request timed out.'
    }

    It 'Survives the depth the results file is written with' {
        $json = [pscustomobject]@{ MicrosoftScores = [pscustomobject]@{ AzureSecureScore = (Get-MtAzureSecureScoreSummary) } } | ConvertTo-Json -Depth 5
        $back = $json | ConvertFrom-Json
        $back.MicrosoftScores.AzureSecureScore.Subscriptions[0].Name | Should -Be 'Fabrikam Sandbox'
    }
}
