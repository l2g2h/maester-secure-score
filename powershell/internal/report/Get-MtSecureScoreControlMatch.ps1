function Get-MtSecureScoreControlMatch {
    <#
    .SYNOPSIS
        Finds the Maester checks of a run that test the same setting as a Microsoft Secure Score action.

    .DESCRIPTION
        A check says which Secure Score action it matches in its Control values, the place where Maester
        maps a check to a framework: one value of the form "<framework key>:<control ID>", where the control
        ID is Microsoft's ID of the improvement action (the ID of its secureScoreControlProfile).

        The framework key is set in ONE place, the variable $frameworkKey below. No check carries such a
        value yet; the mapping is being built in the Maester project, and the key it settles on goes here.
        Until then this returns an empty table and the reports look as they did before.

        Returns a table from control ID to the checks that match it. Checks that did not run, and the rows
        of the Secure Score check itself (MT.1264), are left out.

    .PARAMETER MaesterResults
        The results of a run, from Invoke-Maester -PassThru or a results file.

    .EXAMPLE
        $match = Get-MtSecureScoreControlMatch -MaesterResults $results
        $match['AdminMFAV2']

        Returns the checks of the run that test what the Secure Score action AdminMFAV2 scores.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        [AllowNull()]
        [object] $MaesterResults
    )

    # The one place that names how a check points at a Secure Score action.
    $frameworkKey = 'secure-score'

    $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }
    $match = @{}
    foreach ($test in @(& $read $MaesterResults 'Tests')) {
        if (-not $test) { continue }
        $id = [string](& $read $test 'Id')
        $result = [string](& $read $test 'Result')
        if (-not $id -or $result -in '', 'NotRun') { continue }
        if ($id -eq 'MT.1264' -or $id -like 'MT.1264.*' -or [string](& $read $test 'ParentId') -eq 'MT.1264') { continue }
        foreach ($control in @(& $read $test 'Control')) {
            $value = [string]$control
            if ($value -notlike "$frameworkKey`:*") { continue }
            $controlId = $value.Substring($frameworkKey.Length + 1).Trim()
            if (-not $controlId) { continue }
            if (-not $match.ContainsKey($controlId)) { $match[$controlId] = [System.Collections.Generic.List[object]]::new() }
            $match[$controlId].Add([pscustomobject]@{
                    Id     = $id
                    Title  = [string]$(if (& $read $test 'Title') { $test.Title } else { & $read $test 'Name' })
                    Result = $result
                })
        }
    }
    Write-Verbose "Found Maester checks for $($match.Count) Secure Score action(s)."
    return $match
}
