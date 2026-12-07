Describe 'Get-MtDefenderEndpointScoreSummary' {
    BeforeAll {
        # The Az module is not needed to load Maester; the command only has to exist so it can be mocked.
        if (-not (Get-Command -Name 'Invoke-AzRestMethod' -ErrorAction SilentlyContinue)) {
            function global:Invoke-AzRestMethod { param($Method, $Uri, $ResourceId, $Path, $Payload) }
        }
        Import-Module $PSScriptRoot/../../Maester.psd1 -Force
        . "$PSScriptRoot/../helpers/Use-MtModuleFunction.ps1"
        Use-MtModuleFunction -Name Get-MtDefenderEndpointScoreSummary
    }

    BeforeEach {
        $script:Connected = $true
        $script:Calls = [System.Collections.Generic.List[object]]::new()
        $script:Exposure = [pscustomobject]@{ StatusCode = 200; Content = '{"time":"2026-11-03T07:23:53Z","score":33.4915}' }
        $script:Devices = [pscustomobject]@{ StatusCode = 200; Content = '{"time":"2026-11-03T09:15:58Z","score":340}' }
        Mock -ModuleName Maester Test-MtConnection { $script:Connected }
        Mock -ModuleName Maester Invoke-AzRestMethod {
            $script:Calls.Add([pscustomobject]@{ Uri = $Uri; ResourceId = $ResourceId; Method = $Method })
            if ($Uri -like '*/api/exposureScore') { $script:Exposure } else { $script:Devices }
        }
    }

    It 'Says not connected, and asks the Defender API nothing, without an Azure session' {
        $script:Connected = $false
        $result = Get-MtDefenderEndpointScoreSummary
        $result.Status | Should -Be 'NotConnected'
        $script:Calls.Count | Should -Be 0
    }

    It 'Returns the exposure score with its band and the device score' {
        $result = Get-MtDefenderEndpointScoreSummary
        $result.Status | Should -Be 'Available'
        $result.ExposureScore | Should -Be 33.5
        $result.ExposureLevel | Should -Be 'Medium'
        $result.ExposureAsOf | Should -Be '2026-11-03T07:23:53Z'
        $result.DeviceScore | Should -Be 340
        $result.DeviceScoreAsOf | Should -Be '2026-11-03T09:15:58Z'
    }

    It 'Asks the Defender API for both scores with a token for the Defender resource' {
        Get-MtDefenderEndpointScoreSummary | Out-Null
        $script:Calls.Count | Should -Be 2
        [string]$script:Calls[0].Uri | Should -Be 'https://api.security.microsoft.com/api/exposureScore'
        [string]$script:Calls[1].Uri | Should -Be 'https://api.security.microsoft.com/api/configurationScore'
        # The real cmdlet takes the resource as a URI, which adds a trailing slash.
        $script:Calls | ForEach-Object { ([string]$_.ResourceId).TrimEnd('/') | Should -Be 'https://api.securitycenter.microsoft.com'; [string]$_.Method | Should -Be 'GET' }
    }

    It 'Names the band <Level> for an exposure score of <Score>' -ForEach @(
        @{ Score = 0; Level = 'Low' }, @{ Score = 29.9; Level = 'Low' }, @{ Score = 30; Level = 'Medium' },
        @{ Score = 69.9; Level = 'Medium' }, @{ Score = 70; Level = 'High' }, @{ Score = 100; Level = 'High' }
    ) {
        $script:Exposure = [pscustomobject]@{ StatusCode = 200; Content = "{`"time`":`"2026-11-03T07:23:53Z`",`"score`":$Score}" }
        (Get-MtDefenderEndpointScoreSummary).ExposureLevel | Should -Be $Level
    }

    It 'Says not authorized when the Defender API refuses both requests' {
        $script:Exposure = [pscustomobject]@{ StatusCode = 403; Content = '{"error":{"code":"Forbidden"}}' }
        $script:Devices = [pscustomobject]@{ StatusCode = 403; Content = '{"error":{"code":"Forbidden"}}' }
        $result = Get-MtDefenderEndpointScoreSummary
        $result.Status | Should -Be 'NotAuthorized'
        $result.Reason | Should -Match '403'
        $result.PSObject.Properties['ExposureScore'] | Should -BeNullOrEmpty
    }

    It 'Says error when the Defender API fails both requests for another reason' {
        $script:Exposure = [pscustomobject]@{ StatusCode = 500; Content = '' }
        $script:Devices = [pscustomobject]@{ StatusCode = 500; Content = '' }
        (Get-MtDefenderEndpointScoreSummary).Status | Should -Be 'Error'
    }

    It 'Keeps the score that was read when only the other request fails' {
        $script:Devices = [pscustomobject]@{ StatusCode = 404; Content = '' }
        $result = Get-MtDefenderEndpointScoreSummary
        $result.Status | Should -Be 'Available'
        $result.ExposureScore | Should -Be 33.5
        $result.DeviceScore | Should -BeNullOrEmpty
    }

    It 'Says error, with the reason, when the request itself throws' {
        Mock -ModuleName Maester Invoke-AzRestMethod { throw 'No token for the Defender API.' }
        $result = Get-MtDefenderEndpointScoreSummary
        $result.Status | Should -Be 'Error'
        $result.Reason | Should -Be 'No token for the Defender API.'
    }
}
