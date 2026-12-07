function Get-MtAzureSecureScoreSummary {
    <#
    .SYNOPSIS
        Returns the Microsoft Defender for Cloud secure score of the Azure subscriptions the session can see.

    .DESCRIPTION
        Reads the secure score of each subscription from Azure Resource Graph (the securityresources table,
        type microsoft.security/securescores) and returns one row per subscription and a combined figure.

        The combined percentage is weighted the way Microsoft describes for several subscriptions: each
        subscription's current and maximum points are multiplied by the weight Defender for Cloud gives it,
        and the sums are divided. See
        https://learn.microsoft.com/azure/defender-for-cloud/secure-score-security-controls

        Whether a run asks for the score at all is the caller's decision: a run includes it when the
        MicrosoftScores setting lists AzureSecureScore. The read needs an Azure session
        (Connect-Maester -Service Azure) and Reader on the subscriptions.

        The returned object always carries Status and Reason, so that a report can show "not connected"
        instead of a score of zero.

    .EXAMPLE
        Get-MtAzureSecureScoreSummary

        Returns the combined Azure secure score and the score of each subscription, or an object whose
        Status says why they could not be read.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param()

    if (-not (Test-MtConnection Azure)) {
        Write-Verbose 'Azure secure score is not read: there is no Azure session.'
        return [pscustomobject]@{ Status = 'NotConnected'; Reason = 'There is no Azure session. Connect with Connect-Maester -Service Azure.' }
    }

    $query = @"
securityresources
| where type == 'microsoft.security/securescores' and name == 'ascScore'
| project subscriptionId, current = todouble(properties.score.current), max = todouble(properties.score.max), weight = todouble(properties.weight)
| join kind=leftouter (resourcecontainers | where type == 'microsoft.resources/subscriptions' | project subscriptionId, subscriptionName = name) on subscriptionId
| project subscriptionId, subscriptionName, current, max, weight
"@
    try {
        Write-Verbose 'Reading the Azure secure score per subscription from Azure Resource Graph.'
        $rows = @(Invoke-MtAzureResourceGraphRequest -Query $query | Where-Object { $_ })
    } catch {
        Write-Verbose "Azure secure score could not be read: $($_.Exception.Message)"
        $status = if ($_.Exception.Message -match 'Status code: (401|403)') { 'NotAuthorized' } else { 'Error' }
        return [pscustomobject]@{ Status = $status; Reason = $_.Exception.Message }
    }
    if ($rows.Count -eq 0) {
        return [pscustomobject]@{ Status = 'NoData'; Reason = 'No subscription this account can read has a Defender for Cloud secure score.' }
    }

    $toNumber = { param($value) if ($null -eq $value -or "$value" -eq '') { 0.0 } else { [double]$value } }
    $subscriptions = foreach ($row in $rows) {
        $current = & $toNumber $row.current
        $max = & $toNumber $row.max
        [pscustomobject]@{
            SubscriptionId = [string]$row.subscriptionId
            Name           = [string]$row.subscriptionName
            CurrentScore   = [Math]::Round($current, 2)
            MaxScore       = [Math]::Round($max, 2)
            Percentage     = if ($max -gt 0) { [Math]::Round(($current / $max) * 100, 2) } else { $null }
            Weight         = & $toNumber $row.weight
        }
    }
    $subscriptions = @($subscriptions | Sort-Object -Property @{ Expression = { if ($null -eq $_.Percentage) { 101 } else { $_.Percentage } } }, Name)

    # Weighted as Microsoft describes for several subscriptions. Without weights, plain sums.
    $weighted = @($subscriptions | Where-Object { $_.Weight -gt 0 })
    $currentSum = 0.0; $maxSum = 0.0
    if ($weighted.Count -gt 0) {
        foreach ($s in $weighted) { $currentSum += $s.CurrentScore * $s.Weight; $maxSum += $s.MaxScore * $s.Weight }
    } else {
        foreach ($s in $subscriptions) { $currentSum += $s.CurrentScore; $maxSum += $s.MaxScore }
    }

    [pscustomobject]@{
        Status            = 'Available'
        Reason            = $null
        Percentage        = if ($maxSum -gt 0) { [Math]::Round(($currentSum / $maxSum) * 100, 2) } else { $null }
        SubscriptionCount = $subscriptions.Count
        Subscriptions     = $subscriptions
    }
}
