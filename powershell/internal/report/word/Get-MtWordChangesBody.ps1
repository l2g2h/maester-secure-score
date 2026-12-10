function Get-MtWordChangesBody {
    <#
    .SYNOPSIS
        Builds the Word section that says what changed between an earlier run and this one.

    .DESCRIPTION
        Returns WordprocessingML for a section "Changes since <date>", placed at the start of the technical
        action list. It compares two sets of results of the same tenant:

        - Microsoft Secure Score: the score then and now, each category then and now, the improvement
          actions that gained points (and those now complete), the actions that lost points, and the actions
          Microsoft added or removed.
        - Maester's own checks, when both runs ran them: the checks that did not pass before and pass now,
          and the checks that passed before and do not pass now. The rows of the Secure Score check (MT.1264)
          are left out, because the actions above cover them.

        Returns nothing when the earlier results hold nothing to compare. The caller checks that both runs
        are of the same tenant.

    .PARAMETER MaesterResults
        The results of this run.

    .PARAMETER Previous
        The results of the earlier run.

    .PARAMETER Relationship
        The list that collects the hyperlink relationships of the document.

    .EXAMPLE
        $relationships = [System.Collections.Generic.List[string]]::new()
        Get-MtWordChangesBody -MaesterResults $now -Previous $before -Relationship $relationships

        Returns the "Changes since" section for the technical action list.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [object] $MaesterResults,

        [Parameter(Mandatory)]
        [AllowNull()]
        [object] $Previous,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship
    )

    if (-not $Previous) { return '' }
    # Hyperlinks are added inside a script block below; this reference keeps the parameter visibly in use.
    $links = $Relationship

    $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }
    $cell = { param([string] $Text, [switch] $Bold, [string] $Color = '', [int] $Size = 19) Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Text -Bold:$Bold -Color $Color -Size $Size) }
    $number = { param($value) if ($null -eq $value -or "$value" -eq '') { '-' } else { ([Math]::Round([double]$value, 2)).ToString([cultureinfo]::InvariantCulture) } }
    $signed = { param([double] $value) $rounded = [Math]::Round($value, 2); if ($rounded -gt 0) { "+$($rounded.ToString([cultureinfo]::InvariantCulture))" } else { $rounded.ToString([cultureinfo]::InvariantCulture) } }
    $day = {
        param($value)
        if ($value -is [datetime]) { return $value.ToUniversalTime().ToString('yyyy-MM-dd') }
        if ([string]$value -match '^\d{4}-\d{2}-\d{2}') { return ([string]$value).Substring(0, 10) }
        ''
    }
    # The time of day of a run, used only when both runs are of the same day.
    $clock = {
        param($value)
        if ($value -is [datetime]) { return $value.ToUniversalTime().ToString('HH:mm') + ' UTC' }
        if ([string]$value -match '^\d{4}-\d{2}-\d{2}T(\d{2}:\d{2})') { return $Matches[1] }
        ''
    }
    $green = '2E7D32'; $red = 'C00000'
    $changeCell = { param([double] $value) & $cell (& $signed $value) -Bold -Color $(if ($value -gt 0) { $green } elseif ($value -lt 0) { $red } else { '' }) }

    $scoreOf = {
        param($results)
        $score = & $read (& $read $results 'MicrosoftScores') 'SecureScore'
        if ($score -and [string](& $read $score 'Status') -eq 'Available') { $score }
    }
    $now = & $scoreOf $MaesterResults
    $before = & $scoreOf $Previous

    $beforeDay = & $day (& $read $Previous 'ExecutedAt')
    if (-not $beforeDay -and $before) { $beforeDay = & $day (& $read $before 'CreatedAt') }
    $nowDay = & $day (& $read $MaesterResults 'ExecutedAt')
    if (-not $nowDay -and $now) { $nowDay = & $day (& $read $now 'CreatedAt') }

    # Two runs of the same day are told apart by their time.
    if ($beforeDay -and $beforeDay -eq $nowDay) {
        $beforeClock = & $clock (& $read $Previous 'ExecutedAt'); $nowClock = & $clock (& $read $MaesterResults 'ExecutedAt')
        if ($beforeClock -and $nowClock -and $beforeClock -ne $nowClock) { $beforeDay = "$beforeDay $beforeClock"; $nowDay = "$nowDay $nowClock" }
    }

    $xml = [System.Text.StringBuilder]::new()
    $any = $false

    # ---- Secure Score
    if ($now -and $before) {
        $any = $true
        $nowPercent = [double](& $read $now 'Percentage'); $beforePercent = [double](& $read $before 'Percentage')
        $move = $nowPercent - $beforePercent
        $direction = if ([Math]::Round($move, 2) -gt 0) { 'up' } elseif ([Math]::Round($move, 2) -lt 0) { 'down' } else { 'unchanged' }
        $sentence = "Microsoft Secure Score was $(& $number $beforePercent)% ($(& $number (& $read $before 'CurrentScore')) of $(& $number (& $read $before 'MaxScore')) points) and is now $(& $number $nowPercent)% ($(& $number (& $read $now 'CurrentScore')) of $(& $number (& $read $now 'MaxScore')) points)"
        $sentence += if ($direction -eq 'unchanged') { ': unchanged.' } else { ": $direction $(& $number ([Math]::Abs($move))) percentage points." }
        [void]$xml.Append((Get-MtWordParagraph -Text 'Microsoft Secure Score' -Style Heading2))
        [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $sentence -Size 22)))

        # Categories then and now.
        $beforeCategory = @{}
        foreach ($category in @(& $read $before 'Categories')) { if ($category) { $beforeCategory[[string]$category.Category] = $category } }
        $categoryRows = [System.Collections.Generic.List[object]]::new()
        foreach ($category in @(& $read $now 'Categories')) {
            if (-not $category) { continue }
            $earlier = $beforeCategory[[string]$category.Category]
            if (-not $earlier -or $null -eq $category.Percentage -or $null -eq $earlier.Percentage) { continue }
            $categoryRows.Add(@((& $cell ([string]$category.Category) -Bold), (& $cell "$(& $number $earlier.Percentage)%"), (& $cell "$(& $number $category.Percentage)%"), (& $changeCell ([double]$category.Percentage - [double]$earlier.Percentage))))
        }
        if ($categoryRows.Count -gt 0) {
            [void]$xml.Append((Get-MtWordTable -Header 'Category', 'Before', 'Now', 'Change (points of %)' -Row $categoryRows.ToArray() -Width 5200, 2900, 2900, 2960))
        }

        # Actions: matched by Microsoft's control ID.
        $beforeAction = @{}
        foreach ($action in @(& $read $before 'Actions')) { if ($action -and $action.Id) { $beforeAction[[string]$action.Id] = $action } }
        $nowIds = @{}
        $gained = [System.Collections.Generic.List[object]]::new(); $lost = [System.Collections.Generic.List[object]]::new(); $added = 0
        foreach ($action in @(& $read $now 'Actions')) {
            if (-not $action -or -not $action.Id) { continue }
            $nowIds[[string]$action.Id] = $true
            $earlier = $beforeAction[[string]$action.Id]
            if (-not $earlier) { $added++; continue }
            $delta = [Math]::Round(([double]$action.Score - [double]$earlier.Score), 2)
            if ($delta -gt 0) { $gained.Add([pscustomobject]@{ Action = $action; Earlier = $earlier; Delta = $delta }) }
            elseif ($delta -lt 0) { $lost.Add([pscustomobject]@{ Action = $action; Earlier = $earlier; Delta = $delta }) }
        }
        $removed = @($beforeAction.Keys | Where-Object { -not $nowIds.ContainsKey($_) }).Count
        $actionRow = {
            param($entry)
            $action = $entry.Action
            $title = if ([string]$action.ActionUrl -match '^https?://') { Get-MtWordParagraph -Runs (Get-MtWordLink -Url ([string]$action.ActionUrl) -Text ([string]$action.Title) -Relationship $links -Size 19) } else { & $cell ([string]$action.Title) }
            $state = if ([string]$action.Status -eq 'Completed') { 'Now complete' } elseif ($entry.Delta -gt 0) { 'Improved, still open' } elseif ([string]$entry.Earlier.Status -eq 'Completed') { 'Was complete, now open' } else { 'Lost points' }
            , @($title, (& $cell (Get-MtSecureScoreProductArea ([string]$action.Service)).Product), (& $cell "$(& $number $entry.Earlier.Score) of $(& $number $entry.Earlier.MaxScore)"), (& $cell "$(& $number $action.Score) of $(& $number $action.MaxScore)"), (& $changeCell $entry.Delta), (& $cell $state))
        }
        # The leading comma keeps a single row from being unrolled into its cells on the way out of the script block.
        $toRows = { param($entries) $rows = [System.Collections.Generic.List[object]]::new(); foreach ($entry in $entries) { $rows.Add((& $actionRow $entry)) }; , $rows.ToArray() }

        [void]$xml.Append((Get-MtWordParagraph -Text ''))
        [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Actions that gained points: $($gained.Count)" -Bold) -KeepNext))
        if ($gained.Count -gt 0) {
            [void]$xml.Append((Get-MtWordTable -Header 'Action', 'Product', 'Points before', 'Points now', 'Change', 'State' -Row (& $toRows @($gained | Sort-Object -Property Delta -Descending)) -Width 5400, 2300, 1600, 1600, 1100, 1960))
        } else {
            [void]$xml.Append((Get-MtWordParagraph -Text 'No action earned more points than in the earlier run.'))
        }
        [void]$xml.Append((Get-MtWordParagraph -Text ''))
        [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Actions that lost points: $($lost.Count)" -Bold) -KeepNext))
        if ($lost.Count -gt 0) {
            [void]$xml.Append((Get-MtWordTable -Header 'Action', 'Product', 'Points before', 'Points now', 'Change', 'State' -Row (& $toRows @($lost | Sort-Object -Property Delta)) -Width 5400, 2300, 1600, 1600, 1100, 1960))
        } else {
            [void]$xml.Append((Get-MtWordParagraph -Text 'No action earned fewer points than in the earlier run.'))
        }
        if ($added -gt 0 -or $removed -gt 0) {
            [void]$xml.Append((Get-MtWordParagraph -Text "Microsoft's list of scored actions for the tenant also changed: $added new, $removed no longer listed. That moves the maximum score, so the percentage can change without any setting changing." -Style Note))
        }
    } elseif ($now -and -not $before) {
        [void]$xml.Append((Get-MtWordParagraph -Text 'Microsoft Secure Score' -Style Heading2))
        [void]$xml.Append((Get-MtWordParagraph -Text 'The earlier run holds no Microsoft Secure Score, so the score is not compared.'))
        $any = $true
    }

    # ---- Maester's own checks
    $checksOf = {
        param($results)
        $table = @{}
        foreach ($test in @(& $read $results 'Tests')) {
            if (-not $test) { continue }
            $id = [string](& $read $test 'Id'); $result = [string](& $read $test 'Result')
            if (-not $id -or $result -in '', 'NotRun', 'Skipped', 'Error') { continue }
            # A pack's test that could not run says so in the first words of its result; it is not compared either.
            $package = & $read $test 'Package'
            if ($package -and (& $read $package 'Id') -and $result -eq 'Investigate' -and ([string](& $read (& $read $test 'ResultDetail') 'TestResult')) -match '^\W*(To verify: )?this test could not run') { continue }
            if ($id -eq 'MT.1264' -or $id -like 'MT.1264.*' -or [string](& $read $test 'ParentId') -eq 'MT.1264') { continue }
            $table[$id] = $test
        }
        $table
    }
    $nowChecks = & $checksOf $MaesterResults
    $beforeChecks = & $checksOf $Previous
    if ($nowChecks.Count -gt 0 -or $beforeChecks.Count -gt 0) {
        $any = $true
        [void]$xml.Append((Get-MtWordParagraph -Text 'Maester checks' -Style Heading2))
        if ($nowChecks.Count -eq 0 -or $beforeChecks.Count -eq 0) {
            $which = if ($nowChecks.Count -eq 0) { 'This run' } else { 'The earlier run' }
            [void]$xml.Append((Get-MtWordParagraph -Text "$which ran only the Secure Score check, so Maester's own checks are not compared."))
        } else {
            $fixed = [System.Collections.Generic.List[object]]::new(); $broken = [System.Collections.Generic.List[object]]::new()
            foreach ($id in ($nowChecks.Keys | Sort-Object)) {
                if (-not $beforeChecks.ContainsKey($id)) { continue }
                $was = [string]$beforeChecks[$id].Result; $is = [string]$nowChecks[$id].Result
                if ($was -ne 'Passed' -and $is -eq 'Passed') { $fixed.Add($id) }
                elseif ($was -eq 'Passed' -and $is -ne 'Passed') { $broken.Add($id) }
            }
            $checkRows = {
                param($ids)
                $rows = [System.Collections.Generic.List[object]]::new()
                foreach ($id in $ids) {
                    $test = $nowChecks[$id]
                    $help = [string](& $read $test 'HelpUrl')
                    $idCell = if ($help -match '^https?://') { Get-MtWordParagraph -Runs (Get-MtWordLink -Url $help -Text $id -Relationship $links -Size 19) } else { & $cell $id }
                    $title = [string]$(if (& $read $test 'Title') { $test.Title } else { & $read $test 'Name' })
                    $rows.Add(@($idCell, (& $cell $title), (& $cell ([string](& $read $test 'Severity'))), (& $cell ([string]$beforeChecks[$id].Result)), (& $cell ([string]$test.Result) -Bold)))
                }
                , $rows.ToArray()
            }
            $both = @($nowChecks.Keys | Where-Object { $beforeChecks.ContainsKey($_) }).Count
            $fixedText = if ($fixed.Count -eq 1) { '1 check that did not pass before passes now' } else { "$($fixed.Count) checks that did not pass before pass now" }
            $brokenText = if ($broken.Count -eq 1) { '1 check that passed before does not pass now' } else { "$($broken.Count) checks that passed before do not pass now" }
            $bothText = if ($both -eq 1) { '1 check ran in both runs' } else { "$both checks ran in both runs" }
            [void]$xml.Append((Get-MtWordParagraph -Text "$bothText. $fixedText; $brokenText. A check that was skipped or could not be assessed in either run is not compared."))
            [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Pass now: $($fixed.Count)" -Bold) -KeepNext))
            if ($fixed.Count -gt 0) { [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Severity', 'Before', 'Now' -Row (& $checkRows $fixed) -Width 2000, 7260, 1500, 1600, 1600)) }
            [void]$xml.Append((Get-MtWordParagraph -Text ''))
            [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "No longer pass: $($broken.Count)" -Bold) -KeepNext))
            if ($broken.Count -gt 0) { [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Severity', 'Before', 'Now' -Row (& $checkRows $broken) -Width 2000, 7260, 1500, 1600, 1600)) }
        }
    }

    if (-not $any) { return '' }

    $heading = if ($beforeDay) { "Changes since $beforeDay" } else { 'Changes since the earlier run' }
    $intro = if ($beforeDay -and $nowDay) { "This section compares the run of $nowDay with the run of $beforeDay." } else { 'This section compares this run with an earlier run of the same tenant.' }
    $head = (Get-MtWordParagraph -Text $heading -Style Heading1) + (Get-MtWordParagraph -Text $intro)
    return $head + $xml.ToString() + (Get-MtWordParagraph -PageBreak)
}
