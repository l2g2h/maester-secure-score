function Get-MtWordFindingsBody {
    <#
    .SYNOPSIS
        Builds the Word content for Maester's own findings: the failed checks and the checks to investigate.

    .DESCRIPTION
        Returns WordprocessingML for one of two uses.

        -Section Document is the body of the "Maester findings" document: a cover, the counts per benchmark,
        the findings of highest severity, and then every failed check and every check to investigate, grouped
        by the benchmark the check belongs to (Maester, CIS, CISA, EIDSCA, ORCA and so on) with the highest
        severity first.

        -Section Summary is a short section for the executive summary: the counts per benchmark and the few
        findings of highest severity.

        The rows of the Secure Score check (MT.1264) are left out, because the Secure Score documents cover
        them. Checks that passed, were skipped or did not run are counted, not listed. When the results hold
        no check that ran, nothing is returned.

    .PARAMETER MaesterResults
        The results of a run, from Invoke-Maester -PassThru or a results file.

    .PARAMETER Section
        Document for the whole document, Summary for the short section.

    .PARAMETER Relationship
        The list that collects the hyperlink relationships of the document.

    .PARAMETER PreparedBy
        Who prepared the report, for the cover.

    .PARAMETER PreparedFor
        The organization the report is for, for the cover.

    .PARAMETER CoverImageSize
        The size of the cover picture, from Get-MtWordImageSize, when there is one.

    .PARAMETER CoverImageWidthInches
        The width of the cover picture on the page.

    .PARAMETER SecureScore
        The Microsoft Secure Score of the run, when it holds one. Together with -ControlMatch it decides
        which checks are reported with a Secure Score action and not listed again here.

    .PARAMETER ControlMatch
        For each Secure Score control ID, the Maester checks that test the same setting, from
        Get-MtSecureScoreControlMatch.

    .EXAMPLE
        $relationships = [System.Collections.Generic.List[string]]::new()
        Get-MtWordFindingsBody -MaesterResults $results -Section Document -Relationship $relationships

        Returns the body of the Maester findings document.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [object] $MaesterResults,

        [Parameter(Mandatory)]
        [ValidateSet('Document', 'Summary')]
        [string] $Section,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship,

        [string] $PreparedBy = '',

        [string] $PreparedFor = '',

        [object] $CoverImageSize,

        [double] $CoverImageWidthInches = 6.5,

        # The Secure Score of the run and the checks that match its actions. With both, a check that tests
        # what a Secure Score action scores is reported once, with the action.
        [object] $SecureScore,

        [hashtable] $ControlMatch = @{}
    )

    $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }
    $cell = { param([string] $Text, [switch] $Bold, [string] $Color = '', [int] $Size = 19) Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Text -Bold:$Bold -Color $Color -Size $Size) }
    $dot = [string][char]0x25CF
    # Hyperlinks are added inside a script block below; this reference keeps the parameter visibly in use.
    $links = $Relationship

    # The benchmark a check belongs to. A check of an installed pack is listed under the pack.
    $benchmarkName = @{
        Maester = 'Maester'
        CIS     = 'CIS benchmarks'
        CISA    = 'CISA SCuBA baselines'
        EIDSCA  = 'Entra ID Security Config Analyzer (EIDSCA)'
        ORCA    = 'Office 365 Recommended Configuration Analyzer (ORCA)'
        ASD     = 'ASD Essential Eight and ISM'
        DISA    = 'DISA STIG'
        AD      = 'Active Directory'
        XSPM    = 'Exposure management (XSPM)'
    }
    $benchmarkOrder = @('Maester', 'CIS', 'CISA', 'EIDSCA', 'ORCA', 'ASD', 'DISA', 'AD', 'XSPM')
    $severityRank = @{ Critical = 0; High = 1; Medium = 2; Low = 3; Info = 4 }
    $severityColor = @{ Critical = '7B0000'; High = 'C00000'; Medium = 'C55A11'; Low = '7F6000'; Info = '595959' }

    # Markdown to one plain paragraph: enough to say what was found; the HTML report has the full detail.
    $plain = {
        param([string] $Text, [int] $Limit = 320)
        if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
        $t = $Text -replace '(?s)```.*?```', ' ' -replace '<[^>]+>', ' '
        $t = ($t -split "`n" | Where-Object { $_ -notmatch '^\s*\|' }) -join ' '
        $t = $t -replace '!\[[^\]]*\]\([^)]*\)', '' -replace '\[([^\]]+)\]\([^)]*\)', '$1'
        $t = $t -replace '[*_`#>]', '' -replace '\s+', ' '
        $t = (Hide-MtWordLocalPath -Text $t).Trim()
        if ($t.Length -gt $Limit) { $t = $t.Substring(0, $Limit).TrimEnd() + '...' }
        $t
    }

    $rows = foreach ($test in @(& $read $MaesterResults 'Tests')) {
        if (-not $test) { continue }
        $id = [string](& $read $test 'Id')
        if ([string](& $read $test 'ParentId') -eq 'MT.1264' -or $id -eq 'MT.1264' -or $id -like 'MT.1264.*') { continue }
        $package = & $read $test 'Package'
        $suite = [string](& $read $test 'Suite')
        $group = if ($package -and (& $read $package 'Id')) { [string]$(if (& $read $package 'Name') { $package.Name } else { $package.Id }) } elseif ($suite) { $suite } else { 'Other' }
        $severity = [string](& $read $test 'Severity')
        $detail = & $read $test 'ResultDetail'
        $result = [string](& $read $test 'Result')
        $found = & $plain ([string](& $read $detail 'TestResult'))
        $isPack = [bool]($package -and (& $read $package 'Id'))
        # A pack reports a test that could not run as Investigate, with a text that says so in its first words
        # (the Copilot readiness and Configuration Manager migration packs both do). That is not something a
        # person has to judge in the tenant: it is listed as not assessed, with the pack's own reason.
        $couldNotRun = $isPack -and $result -eq 'Investigate' -and $found -match '^(To verify: )?this test could not run'
        if ($couldNotRun) { $result = 'Error' }
        [pscustomobject]@{
            Id        = $id
            Title     = [string]$(if (& $read $test 'Title') { $test.Title } else { & $read $test 'Name' })
            Result    = $result
            Severity  = if ($severityRank.ContainsKey($severity)) { $severity } else { '' }
            Rank      = if ($severityRank.ContainsKey($severity)) { $severityRank[$severity] } else { 5 }
            Group     = $group
            IsPack    = $isPack
            HelpUrl   = [string](& $read $test 'HelpUrl')
            Found     = $found
            Reason    = [string](& $read $test 'ReasonDetail')
            OwnReason = if ($couldNotRun) { $found } else { '' }
        }
    }
    $rows = @($rows)
    $ran = @($rows | Where-Object { $_.Result -notin 'NotRun', '' })
    if ($ran.Count -eq 0) { return '' }

    # A check that tests what a Secure Score action of this run scores is reported with that action, in the
    # Secure Score documents. It stays in the counts here and is named in a short list of its own, so nothing
    # is lost and nothing is listed as a finding twice.
    $actionOfCheck = @{}
    if ($SecureScore -and [string](& $read $SecureScore 'Status') -eq 'Available' -and $ControlMatch.Count -gt 0) {
        foreach ($action in @(& $read $SecureScore 'Actions')) {
            $controlId = [string](& $read $action 'Id')
            if (-not $controlId -or -not $ControlMatch.ContainsKey($controlId)) { continue }
            foreach ($check in @($ControlMatch[$controlId])) { if (-not $actionOfCheck.ContainsKey($check.Id)) { $actionOfCheck[$check.Id] = $action } }
        }
    }

    $allFindings = @($rows | Where-Object { $_.Result -in 'Failed', 'Investigate' } | Sort-Object -Property Rank, Id)

    # A check that ended in an error read nothing, most often because the sign-in account may not read the
    # setting. It says nothing about the setting, so it is not a finding: it is listed as not assessed, with why.
    $notAssessed = @($rows | Where-Object { $_.Result -eq 'Error' } | Sort-Object -Property Group, Id)
    $whyNotAssessed = {
        param([string] $reason)
        if ($reason -match '(?i)forbidden|\b403\b|insufficient privileges|not authorized|unauthorized|access is denied|access denied|Authorization_RequestDenied') { 'The sign-in account is not allowed to read this setting.' }
        elseif ($reason -match '(?i)is not recognized as a name of a cmdlet') { 'A command this check needs was not available in this session, usually because the sign-in account lacks the role for it or the service was not connected.' }
        else { 'The check stopped with an error before it could read the setting.' }
    }
    $withAction = @($allFindings | Where-Object { $actionOfCheck.ContainsKey($_.Id) })
    $findings = @($allFindings | Where-Object { -not $actionOfCheck.ContainsKey($_.Id) })
    $overlapNote = if ($withAction.Count -eq 1) { '1 of these findings tests a setting that Microsoft Secure Score also scores. It is reported with that action in the Secure Score documents and not repeated as a finding here.' } elseif ($withAction.Count -gt 1) { "$($withAction.Count) of these findings test settings that Microsoft Secure Score also scores. They are reported with those actions in the Secure Score documents and not repeated as findings here." } else { '' }
    $count = { param($set, [string] $result) @($set | Where-Object { $_.Result -eq $result }).Count }

    # Benchmarks in a fixed order, then anything else by name. Only those with a check that ran.
    $groups = @($ran | Group-Object -Property Group | ForEach-Object { $_.Name })
    $ordered = @($benchmarkOrder | Where-Object { $_ -in $groups }) + @($groups | Where-Object { $_ -notin $benchmarkOrder } | Sort-Object)
    $display = { param([string] $name) if ($benchmarkName.ContainsKey($name)) { $benchmarkName[$name] } else { $name } }

    # Rows are collected in lists: a single row built with the comma operator would be unrolled into its cells.
    $summaryRows = [System.Collections.Generic.List[object]]::new()
    foreach ($name in $ordered) {
        $set = @($rows | Where-Object { $_.Group -eq $name })
        $summaryRows.Add(@((& $cell (& $display $name) -Bold), [string](& $count $set 'Failed'), [string](& $count $set 'Investigate'), [string](& $count $set 'Passed'), [string](& $count $set 'Skipped'), [string](& $count $set 'Error')))
    }
    $severityCell = { param($row) if ($row.Severity) { Get-MtWordParagraph -Runs ((Get-MtWordRun -Text $dot -Color $severityColor[$row.Severity] -Size 24) + (Get-MtWordRun -Text " $($row.Severity)" -Size 19)) } else { & $cell 'Not rated' } }
    $idCell = { param($row) if ($row.HelpUrl -match '^https?://') { Get-MtWordParagraph -Runs (Get-MtWordLink -Url $row.HelpUrl -Text $row.Id -Relationship $links -Size 19) } else { & $cell $row.Id } }
    $resultLabel = @{ Failed = 'Failed'; Investigate = 'Investigate' }

    $failed = & $count $rows 'Failed'
    $investigate = & $count $rows 'Investigate'
    $errors = & $count $rows 'Error'
    $passed = & $count $rows 'Passed'
    $headline = "Maester ran $($ran.Count) $(if ($ran.Count -eq 1) { 'check' } else { 'checks' }) in this run: $failed failed, $investigate to investigate, $passed passed."
    if ($errors -gt 0) { $headline += " $errors could not be assessed and $(if ($errors -eq 1) { 'is' } else { 'are' }) listed under `"Not assessed`"." }
    $top = @($findings | Where-Object { $_.Result -eq 'Failed' } | Select-Object -First $(if ($Section -eq 'Summary') { 5 } else { 10 }))

    $xml = [System.Text.StringBuilder]::new()

    if ($Section -eq 'Summary') {
        [void]$xml.Append((Get-MtWordParagraph -Text 'Maester findings' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text "Beside Microsoft's score, this run checked the tenant's settings against Maester's own checks and the benchmarks it carries. $headline"))
        [void]$xml.Append((Get-MtWordTable -Header 'Benchmark', 'Failed', 'Investigate', 'Passed', 'Skipped', 'Not assessed' -Row $summaryRows.ToArray() -Width 3660, 1140, 1140, 1140, 1140, 1140))
        if ($overlapNote) { [void]$xml.Append((Get-MtWordParagraph -Text $overlapNote -Style Note)) }
        if ($top.Count -gt 0) {
            [void]$xml.Append((Get-MtWordParagraph -Text ''))
            [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text 'Failed checks of the highest severity' -Bold) -KeepNext))
            $topRows = [System.Collections.Generic.List[object]]::new()
            foreach ($row in $top) { $topRows.Add(@((& $cell $row.Title), (& $severityCell $row), (& $cell (& $display $row.Group)))) }
            [void]$xml.Append((Get-MtWordTable -Header 'Check', 'Severity', 'Benchmark' -Row $topRows.ToArray() -Width 5460, 1500, 2400))
        }
        [void]$xml.Append((Get-MtWordParagraph -Text 'The "Maester findings" document lists every failed check and every check to investigate. Severity is the rating each check carries in Maester. A skipped check could not run, usually because a service was not connected or a licence is absent. A check that is not assessed could not read the setting, usually because the sign-in account is not allowed to; it says nothing about the setting.' -Style Note))
        return $xml.ToString()
    }

    # ---- Cover
    if ($CoverImageSize -and $CoverImageSize.Width -gt 0 -and $CoverImageSize.Height -gt 0) {
        $cx = [long]($CoverImageWidthInches * 914400)
        $cy = [long]($cx * $CoverImageSize.Height / $CoverImageSize.Width)
        $a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        $pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
        [void]$xml.Append("<w:p><w:pPr><w:spacing w:after=`"300`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"1`" name=`"Cover picture`" descr=`"Cover picture`"/><a:graphic xmlns:a=`"$a`"><a:graphicData uri=`"$pic`"><pic:pic xmlns:pic=`"$pic`"><pic:nvPicPr><pic:cNvPr id=`"1`" name=`"Cover picture`"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=`"rIdCover`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")
    }
    [void]$xml.Append((Get-MtWordParagraph -Text 'Maester findings' -Style Title))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Failed checks and checks to investigate' -Style Subtitle))
    $prepared = if ($PreparedBy -and $PreparedFor) { "Prepared by $PreparedBy for $PreparedFor" } elseif ($PreparedBy) { "Prepared by $PreparedBy" } elseif ($PreparedFor) { "Prepared for $PreparedFor" } else { '' }
    if ($prepared) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $prepared -Size 24))) }
    $executed = & $read $MaesterResults 'ExecutedAt'
    $runDate = if ($executed -is [datetime]) { $executed.ToUniversalTime().ToString('yyyy-MM-dd') } elseif ([string]$executed -match '^\d{4}-\d{2}-\d{2}') { ([string]$executed).Substring(0, 10) } else { '' }
    if ($runDate) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Maester run of $runDate" -Size 22 -Color '595959'))) }
    [void]$xml.Append((Get-MtWordParagraph -PageBreak))

    # ---- At a glance
    [void]$xml.Append((Get-MtWordParagraph -Text 'At a glance' -Style Heading1))
    [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $headline -Size 24)))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Maester checks the settings of the tenant against its own checks and against the published benchmarks it carries. The table counts the checks of each benchmark by result.'))
    [void]$xml.Append((Get-MtWordTable -Header 'Benchmark', 'Failed', 'Investigate', 'Passed', 'Skipped', 'Not assessed' -Row $summaryRows.ToArray() -Width 5960, 1600, 1600, 1600, 1600, 1600))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Failed: the setting does not meet the check. Investigate: the check found something a person has to judge. Skipped: the check could not run, usually because a service was not connected or a licence is absent. Not assessed: the check could not read the setting, usually because the sign-in account is not allowed to; it says nothing about the setting. Checks that were not part of this run are not counted.' -Style Note))
    [void]$xml.Append((Get-MtWordParagraph -Text 'The Microsoft Secure Score actions are not in this document; the Secure Score documents cover them.' -Style Note))
    if ($overlapNote) { [void]$xml.Append((Get-MtWordParagraph -Text $overlapNote -Style Note)) }

    if ($top.Count -gt 0) {
        [void]$xml.Append((Get-MtWordParagraph -Text 'Failed checks of the highest severity' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text 'Across all benchmarks, highest severity first. Severity is the rating each check carries in Maester.'))
        $topRows = [System.Collections.Generic.List[object]]::new()
        foreach ($row in $top) { $topRows.Add(@((& $idCell $row), (& $cell $row.Title), (& $severityCell $row), (& $cell (& $display $row.Group)))) }
        [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Severity', 'Benchmark' -Row $topRows.ToArray() -Width 2000, 7260, 1500, 3200))
    }

    # ---- One section per benchmark
    foreach ($name in $ordered) {
        $set = @($findings | Where-Object { $_.Group -eq $name })
        if ($set.Count -eq 0) { continue }
        $all = @($rows | Where-Object { $_.Group -eq $name })
        [void]$xml.Append((Get-MtWordParagraph -Text (& $display $name) -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "$(& $count $all 'Failed') failed, $(& $count $all 'Investigate') to investigate, $(& $count $all 'Passed') passed, $(& $count $all 'Skipped') skipped$(if ((& $count $all 'Error') -gt 0) { ", $(& $count $all 'Error') not assessed" })." -Color '595959') -KeepNext))
        $tableRows = [System.Collections.Generic.List[object]]::new()
        foreach ($row in $set) {
            $tableRows.Add(@((& $idCell $row), (& $cell $row.Title), (& $severityCell $row), (& $cell $resultLabel[$row.Result]), (& $cell $(if ($row.Found) { $row.Found } else { 'See the report for the detail.' }) -Size 18)))
        }
        [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Severity', 'Result', 'What was found' -Row $tableRows.ToArray() -Width 1900, 4200, 1400, 1300, 5160))
    }

    if ($withAction.Count -gt 0) {
        [void]$xml.Append((Get-MtWordParagraph -Text 'Reported with a Secure Score action' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text 'These checks did not pass and test a setting that a Microsoft Secure Score action also scores. The action, its points and Microsoft''s steps are in the Secure Score documents; the checks are named here so the list is complete.'))
        $actionRows = [System.Collections.Generic.List[object]]::new()
        foreach ($row in $withAction) {
            $action = $actionOfCheck[$row.Id]
            $actionRows.Add(@((& $idCell $row), (& $cell $row.Title), (& $cell $resultLabel[$row.Result]), (& $cell (& $display $row.Group)), (& $cell ([string](& $read $action 'Title')))))
        }
        [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Result', 'Benchmark', 'Secure Score action' -Row $actionRows.ToArray() -Width 1900, 4500, 1300, 2500, 3760))
    }

    if ($notAssessed.Count -gt 0) {
        [void]$xml.Append((Get-MtWordParagraph -Text 'Not assessed' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text 'These checks could not read the setting they test, so they neither passed nor failed. To have them assessed, run again with an account that may read the setting, or with the service connected. A check of an installed pack that reported it could not run is listed here with the pack''s own reason.'))
        $notRows = [System.Collections.Generic.List[object]]::new()
        foreach ($row in $notAssessed) { $notRows.Add(@((& $idCell $row), (& $cell $row.Title), (& $cell (& $display $row.Group)), (& $cell $(if ($row.OwnReason) { $row.OwnReason } else { & $whyNotAssessed $row.Reason }) -Size 18))) }
        [void]$xml.Append((Get-MtWordTable -Header 'ID', 'Check', 'Benchmark', 'Why' -Row $notRows.ToArray() -Width 1900, 4700, 2500, 4860))
    }

    [void]$xml.Append((Get-MtWordParagraph -Text 'About this list' -Style Heading1))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Each ID links to the page that explains the check and how to fix it. "What was found" is the start of the result text; Maester''s HTML report of the same run has the full text, the affected objects and the remediation steps.' -Bullet))
    [void]$xml.Append((Get-MtWordParagraph -Text 'A check can belong to one benchmark and also map to requirements of others. It is listed once, under the benchmark it is published in.' -Bullet))
    [void]$xml.Append((Get-MtWordParagraph -Text 'These checks cover the settings they test. They are not a complete security assessment.' -Bullet))

    return $xml.ToString()
}
