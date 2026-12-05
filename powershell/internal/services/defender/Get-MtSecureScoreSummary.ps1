function Get-MtSecureScoreSummary {
    <#
    .SYNOPSIS
        Returns the tenant's Microsoft Secure Score, its trend and its breakdown by category.

    .DESCRIPTION
        Reads the daily Microsoft Secure Score snapshots from Microsoft Graph and returns the figures the report
        shows beside Maester's own results: the latest score and its maximum, the score of each earlier day,
        the score per control category and the averages Microsoft publishes for comparison (all tenants, and
        tenants of a similar size), overall and per category. It also returns the improvement actions: the
        ones the tenant is scored on, each with its points, its state and Microsoft's remediation text, and
        the ones Microsoft publishes that the tenant is not scored on.

        It reads only when the Microsoft Graph session already holds SecurityEvents.Read.All (or
        SecurityEvents.ReadWrite.All), a permission that is not among the default scopes of Connect-Maester.
        Without it the function returns nothing and makes no request. Whether a run asks for the score at
        all is the caller's decision: a run includes it when the MicrosoftScores setting lists SecureScore.

        When the permission is held and the scores cannot be read, the returned object says why in Status and
        Reason, so that a report can show "not available" instead of a score of zero.

    .PARAMETER Days
        The number of daily snapshots to return, newest first as Microsoft Graph lists them. Microsoft keeps
        90 days.

    .EXAMPLE
        Get-MtSecureScoreSummary

        Returns the Secure Score summary with up to 90 days of history, or nothing when the session does not
        hold SecurityEvents.Read.All.

    .EXAMPLE
        Get-MtSecureScoreSummary -Days 30

        Returns the summary with the last 30 daily snapshots.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 90)]
        [int] $Days = 90
    )

    if (-not (Test-MtConnection Graph)) { return }

    $context = Get-MgContext
    $held = @(if ($context) { $context.Scopes })
    $accepted = @('SecurityEvents.Read.All', 'SecurityEvents.ReadWrite.All')
    if (-not @($held | Where-Object { $_ -in $accepted })) {
        Write-Verbose 'Microsoft Secure Score is not read: the Microsoft Graph session does not hold SecurityEvents.Read.All.'
        return
    }

    try {
        # One page only. Microsoft Graph lists the snapshots newest first, so $top is the number of days.
        $response = Invoke-MtGraphRequest -RelativeUri 'security/secureScores' -QueryParameters @{ '$top' = $Days } -DisablePaging
    } catch {
        $status = if ($_.Exception.Message -match '(?i)403|forbidden|authorization') { 'NotAuthorized' } else { 'Error' }
        return [pscustomobject]@{ Status = $status; Reason = $_.Exception.Message }
    }

    $snapshots = @(@($response.value) | Where-Object { $_ })
    if ($snapshots.Count -eq 0) {
        return [pscustomobject]@{ Status = 'NoData'; Reason = 'Microsoft Graph returned no Secure Score snapshot for this tenant.' }
    }

    $toPercent = {
        param($Score, $Max)
        if ($null -eq $Max -or [double]$Max -le 0) { return $null }
        return [math]::Round(([double]$Score / [double]$Max) * 100, 2)
    }
    $toDate = {
        param($Value)
        if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
        if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime.ToString('yyyy-MM-ddTHH:mm:ssZ') }
        return [string]$Value
    }

    $latest = $snapshots[0]

    # Oldest first, the order a trend is drawn in.
    $trend = @(for ($i = $snapshots.Count - 1; $i -ge 0; $i--) {
            $day = $snapshots[$i]
            [pscustomobject]@{
                Date         = & $toDate $day.createdDateTime
                CurrentScore = [math]::Round([double]$day.currentScore, 2)
                MaxScore     = [math]::Round([double]$day.maxScore, 2)
                Percentage   = & $toPercent $day.currentScore $day.maxScore
            }
        })

    # The maximum of each control comes from its profile. The snapshot holds only the points attained.
    # Same request as the Secure Score improvement actions check makes, so it is served from the session cache
    # when that check has run. If it fails, the categories carry no maximum and the actions no details.
    $maxByControl = @{}
    $profileById = @{}
    try {
        foreach ($controlProfile in @(Invoke-MtGraphRequest -RelativeUri 'security/secureScoreControlProfiles')) {
            if ($controlProfile -and $controlProfile.id) {
                $maxByControl[[string]$controlProfile.id] = $controlProfile.maxScore
                $profileById[[string]$controlProfile.id] = $controlProfile
            }
        }
    } catch {
        Write-Verbose "Secure Score control profiles could not be read: $($_.Exception.Message)"
    }

    $categories = @(@($latest.controlScores) | Where-Object { $_ } |
            Group-Object -Property { if ($_.controlCategory) { [string]$_.controlCategory } else { 'Other' } } |
            Sort-Object -Property Name |
            ForEach-Object {
                $score = 0.0
                $max = 0.0
                $known = 0
                foreach ($control in $_.Group) {
                    $score += [double]$control.score
                    $name = [string]$control.controlName
                    if ($maxByControl.ContainsKey($name) -and $null -ne $maxByControl[$name]) {
                        $max += [double]$maxByControl[$name]
                        $known++
                    }
                }
                # A maximum is given only when every control of the category has one; a partial sum would
                # overstate the percentage.
                $hasMax = $known -eq $_.Group.Count -and $max -gt 0
                [pscustomobject]@{
                    Category     = $_.Name
                    Controls     = $_.Group.Count
                    CurrentScore = [math]::Round($score, 2)
                    MaxScore     = if ($hasMax) { [math]::Round($max, 2) } else { $null }
                    Percentage   = if ($hasMax) { & $toPercent $score $max } else { $null }
                }
            })

    # The averages Microsoft publishes with the latest snapshot. averageScore is a percentage: the Defender
    # portal shows the TotalSeats value as "Organizations of a similar size", out of 100. The seat range and
    # the per-category averages are in the response but not in the averageComparativeScore reference, so each
    # is read only when present.
    $readProperty = {
        param($InputObject, [string] $Name)
        $property = $InputObject.PSObject.Properties[$Name]
        if ($property) { return $property.Value }
        return $null
    }
    $categoryNames = [ordered]@{ apps = 'Apps'; data = 'Data'; device = 'Device'; identity = 'Identity'; infrastructure = 'Infrastructure' }
    # The per-category averages are a flat list beside Comparative, not nested inside it: the results file is
    # written to a depth that a list inside a list item does not survive.
    $comparativeCategories = [System.Collections.Generic.List[object]]::new()
    # The newest snapshot can arrive before Microsoft has added its averages. The comparison then comes from
    # the newest snapshot that has them, and ComparativeAsOf says which day that is.
    $comparisonSource = $snapshots | Where-Object { @(@($_.averageComparativeScores) | Where-Object { $_ -and $_.basis }).Count -gt 0 } | Select-Object -First 1
    $comparativeAsOf = if ($comparisonSource) { & $toDate $comparisonSource.createdDateTime } else { $null }
    $comparative = @(@($(if ($comparisonSource) { $comparisonSource.averageComparativeScores })) | Where-Object { $_ -and $_.basis } | ForEach-Object {
            $entry = $_
            foreach ($key in $categoryNames.Keys) {
                $average = & $readProperty $entry "${key}Score"
                $max = & $readProperty $entry "${key}ScoreMax"
                # A category with no maximum has nothing to compare against.
                if ($null -ne $average -and $null -ne $max -and [double]$max -gt 0) {
                    $comparativeCategories.Add([pscustomobject]@{
                            Basis        = [string]$entry.basis
                            Category     = $categoryNames[$key]
                            AverageScore = [math]::Round([double]$average, 2)
                            MaxScore     = [math]::Round([double]$max, 2)
                        })
                }
            }
            $seatFrom = & $readProperty $entry 'SeatSizeRangeLowerValue'
            $seatTo = & $readProperty $entry 'SeatSizeRangeUpperValue'
            [pscustomobject]@{
                Basis             = [string]$entry.basis
                AveragePercentage = if ($null -ne $entry.averageScore) { [math]::Round([double]$entry.averageScore, 2) } else { $null }
                SeatSizeFrom      = if ($seatFrom -match '^\d+$') { [int]$seatFrom } else { $null }
                SeatSizeTo        = if ($seatTo -match '^\d+$') { [int]$seatTo } else { $null }
            }
        })

    # The improvement actions. A scored action is a control of the latest snapshot; its title, its maximum
    # and Microsoft's remediation text come from its profile. An action is Completed at its maximum, Partial
    # with some of its points and ToAddress with none. State is what an administrator recorded for it in the
    # portal (Default, Ignored, ThirdParty, Reviewed), read from the newest state update.
    $readState = {
        param($ControlProfile)
        if (-not $ControlProfile) { return $null }
        $updates = @(@(& $readProperty $ControlProfile 'controlStateUpdates') | Where-Object { $_ -and $_.state })
        if ($updates.Count -eq 0) { return $null }
        return [string]$updates[-1].state
    }
    $scoredIds = @{}
    $actions = @(@($latest.controlScores) | Where-Object { $_ -and $_.controlName } | ForEach-Object {
            $control = $_
            $id = [string]$control.controlName
            $scoredIds[$id] = $true
            $controlProfile = $profileById[$id]
            $score = [math]::Round([double]$control.score, 2)
            $max = if ($controlProfile -and $null -ne $controlProfile.maxScore) { [math]::Round([double]$controlProfile.maxScore, 2) } else { $null }
            $status = if ($null -ne $max -and $max -gt 0 -and $score -ge $max) { 'Completed' } elseif ($score -gt 0) { 'Partial' } else { 'ToAddress' }
            [pscustomobject]@{
                Id                   = $id
                Title                = if ($controlProfile -and $controlProfile.title) { [string]$controlProfile.title } else { $id }
                Category             = if ($control.controlCategory) { [string]$control.controlCategory } else { 'Other' }
                Service              = if ($controlProfile) { [string]$controlProfile.service } else { $null }
                Status               = $status
                State                = & $readState $controlProfile
                Score                = $score
                MaxScore             = $max
                Percentage           = & $toPercent $score $max
                ImplementationStatus = [string](& $readProperty $control 'implementationStatus')
                LastSynced           = & $readProperty $control 'lastSynced'
                UserImpact           = if ($controlProfile) { [string]$controlProfile.userImpact } else { $null }
                ImplementationCost   = if ($controlProfile) { [string]$controlProfile.implementationCost } else { $null }
                ActionType           = if ($controlProfile) { [string]$controlProfile.actionType } else { $null }
                Rank                 = if ($controlProfile) { $controlProfile.rank } else { $null }
                Threats              = @(if ($controlProfile) { @(& $readProperty $controlProfile 'threats') | Where-Object { $_ } })
                Remediation          = if ($controlProfile) { [string]$controlProfile.remediation } else { $null }
                RemediationImpact    = if ($controlProfile) { [string]$controlProfile.remediationImpact } else { $null }
                ActionUrl            = if ($controlProfile) { [string]$controlProfile.actionUrl } else { $null }
            }
        } | Sort-Object -Property @{ Expression = { if ($null -ne $_.MaxScore) { $_.MaxScore - $_.Score } else { 0 } }; Descending = $true }, Title)

    # The actions Microsoft publishes that the tenant is not scored on, usually because the product is not
    # licensed or not in use. Listed without the remediation text, to keep the results small.
    $unscoredActions = @($profileById.Values | Where-Object { -not $scoredIds.ContainsKey([string]$_.id) -and -not $_.deprecated } | ForEach-Object {
            [pscustomobject]@{
                Id                 = [string]$_.id
                Title              = if ($_.title) { [string]$_.title } else { [string]$_.id }
                Category           = if ($_.controlCategory) { [string]$_.controlCategory } else { 'Other' }
                Service            = [string]$_.service
                MaxScore           = if ($null -ne $_.maxScore) { [math]::Round([double]$_.maxScore, 2) } else { $null }
                UserImpact         = [string]$_.userImpact
                ImplementationCost = [string]$_.implementationCost
                ActionUrl          = [string]$_.actionUrl
            }
        } | Sort-Object -Property Service, Title)

    return [pscustomobject]@{
        Status                = 'Available'
        Reason                = $null
        CreatedAt             = & $toDate $latest.createdDateTime
        CurrentScore          = [math]::Round([double]$latest.currentScore, 2)
        MaxScore              = [math]::Round([double]$latest.maxScore, 2)
        Percentage            = & $toPercent $latest.currentScore $latest.maxScore
        Comparative           = $comparative
        ComparativeCategories = $comparativeCategories.ToArray()
        ComparativeAsOf       = $comparativeAsOf
        Categories            = $categories
        Trend                 = $trend
        Actions               = $actions
        UnscoredActions       = $unscoredActions
    }
}
