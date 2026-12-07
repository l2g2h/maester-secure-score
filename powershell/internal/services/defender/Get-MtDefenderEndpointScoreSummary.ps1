function Get-MtDefenderEndpointScoreSummary {
    <#
    .SYNOPSIS
        Returns the Defender for Endpoint exposure score and Microsoft Secure Score for Devices.

    .DESCRIPTION
        Reads the two organization-wide figures of Defender Vulnerability Management from the Defender API:
        the exposure score (GET /api/exposureScore, 0 to 100, lower is better) and Microsoft Secure Score for
        Devices (GET /api/configurationScore, in points, higher is better). See
        https://learn.microsoft.com/defender-endpoint/api/get-exposure-score and
        https://learn.microsoft.com/defender-endpoint/api/get-device-secure-score

        Microsoft Graph does not serve these figures. They are requested through the Azure session
        (Connect-Maester -Service Azure), which asks Microsoft Entra for a token for the Defender API. The
        signed-in account or application needs the Defender permission to read the score (Score.Read for an
        account, Score.Read.All for an application). Only the public cloud address is used.

        Whether a run asks for the scores at all is the caller's decision: a run includes them when the
        MicrosoftScores setting lists DefenderForEndpoint.

        The returned object always carries Status and Reason, so that a report can show "not connected"
        instead of a score of zero.

    .EXAMPLE
        Get-MtDefenderEndpointScoreSummary

        Returns the exposure score and the device score, or an object whose Status says why they could not
        be read.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param()

    if (-not (Test-MtConnection Azure)) {
        Write-Verbose 'Defender for Endpoint scores are not read: there is no Azure session to request a Defender token with.'
        return [pscustomobject]@{ Status = 'NotConnected'; Reason = 'There is no Azure session. Connect with Connect-Maester -Service Azure; the Defender API is reached through it.' }
    }

    $baseUri = 'https://api.security.microsoft.com'
    $resourceId = 'https://api.securitycenter.microsoft.com'
    $read = {
        param([string] $path)
        Write-Verbose "Reading $baseUri$path"
        $response = Invoke-AzRestMethod -Method GET -Uri "$baseUri$path" -ResourceId $resourceId -ErrorAction Stop
        if ($response.StatusCode -ge 200 -and $response.StatusCode -lt 300) {
            return [pscustomobject]@{ Ok = $true; StatusCode = $response.StatusCode; Body = ($response.Content | ConvertFrom-Json) }
        }
        return [pscustomobject]@{ Ok = $false; StatusCode = $response.StatusCode; Body = [string]$response.Content }
    }
    $toDate = {
        param($value)
        if ($null -eq $value -or "$value" -eq '') { return $null }
        if ($value -is [datetime]) { return $value.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
        [string]$value
    }

    try {
        $exposure = & $read '/api/exposureScore'
        $devices = & $read '/api/configurationScore'
    } catch {
        Write-Verbose "Defender for Endpoint scores could not be read: $($_.Exception.Message)"
        return [pscustomobject]@{ Status = 'Error'; Reason = $_.Exception.Message }
    }

    if (-not $exposure.Ok -and -not $devices.Ok) {
        $code = $exposure.StatusCode
        $status = if ($code -in 401, 403) { 'NotAuthorized' } else { 'Error' }
        $reason = if ($status -eq 'NotAuthorized') {
            "The Defender API answered $code. The account or application needs permission to read the Defender Vulnerability Management score, and the tenant needs Defender for Endpoint."
        } else {
            "The Defender API answered $code."
        }
        return [pscustomobject]@{ Status = $status; Reason = $reason }
    }

    $exposureScore = if ($exposure.Ok -and $null -ne $exposure.Body.score) { [Math]::Round([double]$exposure.Body.score, 1) } else { $null }
    # Microsoft's bands for the exposure score: 0-29 low, 30-69 medium, 70-100 high.
    $exposureLevel = if ($null -eq $exposureScore) { $null } elseif ($exposureScore -lt 30) { 'Low' } elseif ($exposureScore -lt 70) { 'Medium' } else { 'High' }

    [pscustomobject]@{
        Status          = 'Available'
        Reason          = $null
        ExposureScore   = $exposureScore
        ExposureLevel   = $exposureLevel
        ExposureAsOf    = if ($exposure.Ok) { & $toDate $exposure.Body.time } else { $null }
        DeviceScore     = if ($devices.Ok -and $null -ne $devices.Body.score) { [Math]::Round([double]$devices.Body.score, 1) } else { $null }
        DeviceScoreAsOf = if ($devices.Ok) { & $toDate $devices.Body.time } else { $null }
    }
}
