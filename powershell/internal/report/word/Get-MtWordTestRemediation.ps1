function Get-MtWordTestRemediation {
    <#
    .SYNOPSIS
        Returns the remediation steps a built-in Maester test documents, as lines of markdown.

    .DESCRIPTION
        Every built-in test has a guide, Test.<ID>.md, next to its script. Most guides have a section
        "Remediation action" with the steps to fix a finding. A report that names a Maester test (the Copilot
        readiness pack's rows say "See the remediation steps of Maester's test MT.1007") can print those steps
        instead of pointing at them.

        Returns the lines of that section, without the heading, or nothing when the test has no guide or the
        guide has no such section. The guides are looked up once per session.

    .PARAMETER Id
        The ID of the test, for example MT.1007 or CISA.MS.AAD.7.4.

    .EXAMPLE
        Get-MtWordTestRemediation -Id 'MT.1172'

        Returns the lines under "Remediation action" in Test.MT.1172.md.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory)]
        [string] $Id
    )

    if (-not $script:__MtWordTestGuides) {
        $script:__MtWordTestGuides = @{}
        $root = Get-MtMaesterTestFolderPath
        if ($root -and (Test-Path -LiteralPath $root -PathType Container)) {
            foreach ($file in Get-ChildItem -LiteralPath $root -Filter 'Test.*.md' -File -Recurse -ErrorAction SilentlyContinue) {
                $key = $file.BaseName -replace '^Test\.', ''
                if (-not $script:__MtWordTestGuides.ContainsKey($key)) { $script:__MtWordTestGuides[$key] = $file.FullName }
            }
        }
        Write-Verbose "Found $($script:__MtWordTestGuides.Count) test guides."
    }

    $path = $script:__MtWordTestGuides[$Id.Trim()]
    if (-not $path) { return }

    $lines = [System.Collections.Generic.List[string]]::new()
    $inside = $false
    foreach ($line in Get-Content -LiteralPath $path -Encoding utf8) {
        if ($line -match '^#{2,5}\s*Remediation action') { $inside = $true; continue }
        if (-not $inside) { continue }
        # The section ends at the next heading or at the marker where the test's result is put.
        if ($line -match '^#{1,6}\s' -or $line -match '^\s*<!--') { break }
        if (-not [string]::IsNullOrWhiteSpace($line)) { $lines.Add($line.TrimEnd()) }
    }
    $lines.ToArray()
}
