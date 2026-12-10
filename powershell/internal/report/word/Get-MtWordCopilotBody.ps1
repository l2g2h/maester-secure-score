function Get-MtWordCopilotBody {
    <#
    .SYNOPSIS
        Builds the Word content for the results of the Copilot readiness pack.

    .DESCRIPTION
        Returns WordprocessingML for the "Copilot readiness" document from the rows the Copilot readiness
        pack's run script writes to results.json: Id, Title, Area, Severity, Result, ReasonDetail, Detail, Tag.

        The document has a cover, the counts per area, the rows that need action with the highest severity
        first, and then one table per area with every row: what was checked, its status and what was found.
        The six areas of the pack come first, in the pack's order; any other area follows.

        An action plan follows the areas: the rows that need action, then the rows a person has to look at,
        each with what to do. A row that could not be assessed, or that waits for an exported report or a
        Copilot licence (its text starts "To verify: this test reads" or "To verify: nothing to assess
        yet"), is a gap in the assessment and is left out of the plan. An appendix lists every row by ID.

        When any row carries a Recommendation (the pack writes one from its version 0.6.0), the area tables
        get a fourth column with it as plain text, for the rows that need action, need review or were not
        assessed.

        Status wording for a reader who is not technical: Failed is "Action needed", Investigate is "Needs
        review", Passed is "Meets requirement", Skipped is "Not assessed", Error is "Could not run". A row
        tagged Information is shown as "For information". An Investigate row whose text starts "To verify:
        this test could not run" (the pack's wording for a service that was not connected or a missing
        licence) is shown as "Not assessed", with its reason.

    .PARAMETER Row
        The rows of the pack's results file.

    .PARAMETER Relationship
        The list that collects the hyperlink relationships of the document. This document adds none.

    .PARAMETER PreparedBy
        Who prepared the report, for the cover.

    .PARAMETER PreparedFor
        The organization the report is for, for the cover.

    .PARAMETER RunDate
        The day of the run, for the cover.

    .PARAMETER CoverImageSize
        The size of the cover picture, from Get-MtWordImageSize, when there is one.

    .PARAMETER CoverImageWidthInches
        The width of the cover picture on the page.

    .EXAMPLE
        $rows = Get-Content ./Output/20260115-093000/results.json -Raw | ConvertFrom-Json
        $relationships = [System.Collections.Generic.List[string]]::new()
        Get-MtWordCopilotBody -Row $rows -Relationship $relationships -PreparedFor 'Fabrikam'

        Returns the body of the Copilot readiness document.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]] $Row,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship,

        [string] $PreparedBy = '',

        [string] $PreparedFor = '',

        [string] $RunDate = '',

        [object] $CoverImageSize,

        [double] $CoverImageWidthInches = 6.5
    )

    Write-Verbose "Building the Copilot readiness document from $($Row.Count) rows; $($Relationship.Count) links so far."

    $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }
    $cell = { param([string] $Text, [switch] $Bold, [string] $Color = '', [int] $Size = 19) Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Text -Bold:$Bold -Color $Color -Size $Size) }
    $dot = [string][char]0x25CF

    $areaOrder = @('Licensing and prerequisites', 'Identity and access', 'Device, app, and network readiness', 'Data security and governance', 'Copilot administration and agents', 'Adoption and operating model')
    $severityRank = @{ Critical = 0; High = 1; Medium = 2; Low = 3; Info = 4 }
    # Status: the word a reader sees, the dot's colour, and the order rows are listed in.
    $status = @{
        Failed      = @{ Label = 'Action needed'; Color = 'C00000'; Order = 0 }
        Investigate = @{ Label = 'Needs review'; Color = 'C55A11'; Order = 1 }
        Error       = @{ Label = 'Could not run'; Color = '7F7F7F'; Order = 2 }
        Passed      = @{ Label = 'Meets requirement'; Color = '2E7D32'; Order = 3 }
        Skipped     = @{ Label = 'Not assessed'; Color = '7F7F7F'; Order = 4 }
        Information = @{ Label = 'For information'; Color = ''; Order = 5 }
    }

    # Markdown to plain text: the finding in a table cell. The pack's own output has the full text.
    $plain = {
        param([string] $Text, [int] $Limit = 600)
        if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
        $t = $Text -replace '(?s)```.*?```', ' ' -replace '<[^>]+>', ' '
        $t = ($t -split "`n" | Where-Object { $_ -notmatch '^\s*\|' }) -join ' '
        $t = $t -replace '!\[[^\]]*\]\([^)]*\)', '' -replace '\[([^\]]+)\]\([^)]*\)', '$1'
        $t = $t -replace '[*_`#>]', '' -replace '\s+', ' '
        # A folder on the PC the assessment ran from says nothing to the reader and names its user.
        $t = (Hide-MtWordLocalPath -Text $t).Trim()
        if ($t.Length -gt $Limit) { $t = $t.Substring(0, $Limit).TrimEnd() + '...' }
        $t
    }

    $items = foreach ($entry in $Row) {
        if (-not $entry) { continue }
        $result = [string](& $read $entry 'Result')
        if (-not $result -or $result -eq 'NotRun') { continue }
        $isInformation = ([string](& $read $entry 'Tag')) -match '(^|;\s*)Information(\s*;|$)' -and $result -eq 'Passed'
        $key = if ($isInformation) { 'Information' } elseif ($status.ContainsKey($result)) { $result } else { 'Error' }
        $severity = [string](& $read $entry 'Severity')
        $found = & $plain ([string](& $read $entry 'Detail'))
        if (-not $found) { $found = & $plain ([string](& $read $entry 'ReasonDetail')) }
        # The pack reports a test that could not run as Investigate; for a reader that is "not assessed".
        if ($key -eq 'Investigate' -and $found -match '^To verify: this test could not run') { $key = 'Skipped' }
        $area = [string](& $read $entry 'Area')
        $tag = [string](& $read $entry 'Tag')
        # A review row is a gap in the assessment, not something to do in the tenant, when the pack could not
        # judge the point: an export was missing, or there is no Copilot licence to assess yet.
        $isGap = $key -eq 'Investigate' -and $found -match '^To verify: (this test reads|nothing to assess yet)'
        [pscustomobject]@{
            Id       = [string](& $read $entry 'Id')
            Title    = [string](& $read $entry 'Title')
            Area     = if ($area) { $area } else { 'Other' }
            Severity = if ($severityRank.ContainsKey($severity)) { $severity } else { '' }
            Rank     = if ($severityRank.ContainsKey($severity)) { $severityRank[$severity] } else { 5 }
            Status   = $key
            IsGap    = $isGap
            How      = if ($tag -match '(^|;\s*)Manual(\s*;|$)') { 'By hand' } elseif ($tag -match '(^|;\s*)Evidence(\s*;|$)') { 'From an export' } else { 'Automatic' }
            Order    = $status[$key].Order
            Found    = $found
            Advice   = if ($key -in 'Passed', 'Information') { '' } else { & $plain ([string](& $read $entry 'Recommendation')) }
            RawAdvice = [string](& $read $entry 'Recommendation')
        }
    }
    $items = @($items)
    if ($items.Count -eq 0) { return '' }

    $statusCell = {
        param($item)
        $entry = $status[$item.Status]
        if ($entry.Color) { Get-MtWordParagraph -Runs ((Get-MtWordRun -Text $dot -Color $entry.Color -Size 24) + (Get-MtWordRun -Text " $($entry.Label)" -Size 19)) } else { & $cell $entry.Label }
    }
    $count = { param($set, [string] $key) @($set | Where-Object { $_.Status -eq $key }).Count }
    # The pack's rows carry a recommendation from its version 0.6.0 on; older results have none.
    $hasAdvice = @($items | Where-Object { $_.Advice }).Count -gt 0
    $areas = @($areaOrder | Where-Object { $_ -in $items.Area }) + @($items.Area | Sort-Object -Unique | Where-Object { $_ -notin $areaOrder })

    $xml = [System.Text.StringBuilder]::new()

    # ---- Cover
    if ($CoverImageSize -and $CoverImageSize.Width -gt 0 -and $CoverImageSize.Height -gt 0) {
        $cx = [long]($CoverImageWidthInches * 914400)
        $cy = [long]($cx * $CoverImageSize.Height / $CoverImageSize.Width)
        $a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        $pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
        [void]$xml.Append("<w:p><w:pPr><w:spacing w:after=`"300`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"1`" name=`"Cover picture`" descr=`"Cover picture`"/><a:graphic xmlns:a=`"$a`"><a:graphicData uri=`"$pic`"><pic:pic xmlns:pic=`"$pic`"><pic:nvPicPr><pic:cNvPr id=`"1`" name=`"Cover picture`"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=`"rIdCover`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")
    }
    [void]$xml.Append((Get-MtWordParagraph -Text 'Microsoft 365 Copilot readiness' -Style Title))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Assessment results' -Style Subtitle))
    $prepared = if ($PreparedBy -and $PreparedFor) { "Prepared by $PreparedBy for $PreparedFor" } elseif ($PreparedBy) { "Prepared by $PreparedBy" } elseif ($PreparedFor) { "Prepared for $PreparedFor" } else { '' }
    if ($prepared) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $prepared -Size 24))) }
    if ($RunDate) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Assessment run of $RunDate" -Size 22 -Color '595959'))) }
    [void]$xml.Append((Get-MtWordParagraph -PageBreak))

    # ---- At a glance
    $action = & $count $items 'Failed'; $review = & $count $items 'Investigate'; $meets = & $count $items 'Passed'; $notAssessed = & $count $items 'Skipped'
    [void]$xml.Append((Get-MtWordParagraph -Text 'At a glance' -Style Heading1))
    [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "The assessment looked at $($items.Count) points: $action need action, $review need a person to review them, $meets meet the requirement and $notAssessed could not be assessed in this run." -Size 24)))
    $summary = [System.Collections.Generic.List[object]]::new()
    foreach ($area in $areas) {
        $set = @($items | Where-Object { $_.Area -eq $area })
        $summary.Add(@((& $cell $area -Bold), [string](& $count $set 'Failed'), [string](& $count $set 'Investigate'), [string](& $count $set 'Passed'), [string](& $count $set 'Skipped')))
    }
    [void]$xml.Append((Get-MtWordTable -Header 'Area', 'Action needed', 'Needs review', 'Meets requirement', 'Not assessed' -Row $summary.ToArray() -Width 3760, 1400, 1400, 1400, 1400))
    [void]$xml.Append((Get-MtWordParagraph -Runs ((Get-MtWordRun -Text $dot -Color $status.Failed.Color -Size 24) + (Get-MtWordRun -Text ' Action needed: the setting or state does not meet what Copilot readiness asks for.   ') + (Get-MtWordRun -Text $dot -Color $status.Investigate.Color -Size 24) + (Get-MtWordRun -Text ' Needs review: a person has to look, or an export was missing.   ') + (Get-MtWordRun -Text $dot -Color $status.Passed.Color -Size 24) + (Get-MtWordRun -Text ' Meets requirement.   ') + (Get-MtWordRun -Text $dot -Color $status.Skipped.Color -Size 24) + (Get-MtWordRun -Text ' Not assessed: the check could not run here, for the reason given.'))))

    # ---- What needs action first
    $first = @($items | Where-Object { $_.Status -eq 'Failed' } | Sort-Object -Property Rank, Id)
    if ($first.Count -gt 0) {
        [void]$xml.Append((Get-MtWordParagraph -Text 'What needs action' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text 'Highest severity first. The area sections that follow say what was found for each; the action plan after them lists what to do.'))
        $firstRows = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $first) { $firstRows.Add(@((& $cell $item.Title), (& $cell $(if ($item.Severity) { $item.Severity } else { 'Not rated' })), (& $cell $item.Area))) }
        [void]$xml.Append((Get-MtWordTable -Header 'What was checked', 'Severity', 'Area' -Row $firstRows.ToArray() -Width 5060, 1300, 3000))
    }

    # ---- One section per area
    foreach ($area in $areas) {
        $set = @($items | Where-Object { $_.Area -eq $area } | Sort-Object -Property Order, Rank, Id)
        [void]$xml.Append((Get-MtWordParagraph -Text $area -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "$(& $count $set 'Failed') need action, $(& $count $set 'Investigate') need review, $(& $count $set 'Passed') meet the requirement, $(& $count $set 'Skipped') not assessed." -Color '595959') -KeepNext))
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $set) {
            $found = if ($item.Found) { $item.Found } else { 'No detail was recorded.' }
            if ($hasAdvice) {
                $rows.Add(@((& $cell $item.Title -Size 19), (& $statusCell $item), (& $cell $found -Size 18), (& $cell $item.Advice -Size 18)))
            } else {
                $rows.Add(@((& $cell $item.Title), (& $statusCell $item), (& $cell $found -Size 18)))
            }
        }
        if ($hasAdvice) {
            [void]$xml.Append((Get-MtWordTable -Header 'What was checked', 'Status', 'What was found', 'Recommendation' -Row $rows.ToArray() -Width 1900, 1500, 2980, 2980))
        } else {
            [void]$xml.Append((Get-MtWordTable -Header 'What was checked', 'Status', 'What was found' -Row $rows.ToArray() -Width 2900, 1900, 4560))
        }
    }

    # ---- Action plan: what to do in the tenant, then what a person has to look at. Gaps in the assessment
    # itself (a missing export, no Copilot licence yet, a test that could not run) are not actions and are left out.
    $toDo = @($items | Where-Object { $_.Status -eq 'Failed' } | Sort-Object -Property Rank, Id)
    $toReview = @($items | Where-Object { $_.Status -eq 'Investigate' -and -not $_.IsGap } | Sort-Object -Property Rank, Id)
    if (($toDo.Count + $toReview.Count) -gt 0) {
        [void]$xml.Append((Get-MtWordParagraph -PageBreak))
        [void]$xml.Append((Get-MtWordParagraph -Text 'Action plan' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text 'The points that need action, highest severity first, then the points a person has to look at. A point that could not be assessed, or that waits for an exported report or a Copilot licence, is not listed here: its row in the area sections says what is missing.'))
        $number = 0
        $planRow = {
            param($item, [int] $position)
            $what = if ($item.Advice) { $item.Advice } else { 'See "What was found" for this point in its area section.' }
            $whatCell = & $cell $what -Size 18
            # The pack points to the Maester test it runs ("See the remediation steps of Maester's test MT.1007.").
            # That test's guide ships with this module, so the plan prints the steps instead of pointing at them.
            if ($item.RawAdvice -match "See the remediation steps of Maester's test ([A-Za-z0-9.]+?)\.(\s|$)") {
                $testId = $Matches[1]
                $steps = @(Get-MtWordTestRemediation -Id $testId | Select-Object -First 12)
                if ($steps.Count -gt 0) {
                    $lead = (& $plain ($item.RawAdvice -replace "See the remediation steps of Maester's test [A-Za-z0-9.]+?\.(\s|$)", '')).Trim()
                    $whatCell = ''
                    if ($lead) { $whatCell += & $cell $lead -Size 18 }
                    $whatCell += Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Steps, from Maester's test $($testId):" -Size 18 -Bold)
                    foreach ($step in $steps) {
                        # A click path is written "A > B > C"; the plain-text step keeps the separators as hyphens.
                        $text = & $plain ($step -replace '\s+>\s+', ' - ') 400
                        if ($text) { $whatCell += & $cell $text -Size 18 }
                    }
                }
            }
            @((& $cell ([string]$position) -Size 19), (& $cell $item.Title -Size 19), $whatCell, (& $cell $(if ($item.Severity) { $item.Severity } else { 'Not rated' }) -Size 19), (& $cell $item.Area -Size 18))
        }
        foreach ($group in @(@{ Title = 'To do'; Set = $toDo }, @{ Title = 'To review'; Set = $toReview })) {
            if ($group.Set.Count -eq 0) { continue }
            [void]$xml.Append((Get-MtWordParagraph -Text $group.Title -Style Heading2))
            $planRows = [System.Collections.Generic.List[object]]::new()
            foreach ($item in $group.Set) {
                $number++
                $planRows.Add((& $planRow $item $number))
            }
            [void]$xml.Append((Get-MtWordTable -Header 'No.', 'What was checked', 'What to do', 'Severity', 'Area' -Row $planRows.ToArray() -Width 560, 2100, 3900, 1000, 1800))
        }
    }

    # ---- Appendix: every point of the assessment, in the pack's order.
    [void]$xml.Append((Get-MtWordParagraph -PageBreak))
    [void]$xml.Append((Get-MtWordParagraph -Text 'Appendix: every point checked' -Style Heading1))
    [void]$xml.Append((Get-MtWordParagraph -Text 'All points of this run by their ID in the Copilot readiness pack, with how each is checked: automatically from the tenant''s settings, from a report exported from a Microsoft admin center, or by hand.'))
    $referenceRows = [System.Collections.Generic.List[object]]::new()
    foreach ($item in @($items | Sort-Object -Property Id)) {
        $referenceRows.Add(@((& $cell $item.Id -Size 16), (& $cell $item.Title -Size 18), (& $cell $item.Area -Size 17), (& $cell $(if ($item.Severity) { $item.Severity } else { '' }) -Size 18), (& $cell $item.How -Size 18), (& $cell $status[$item.Status].Label -Size 18)))
    }
    [void]$xml.Append((Get-MtWordTable -Header 'ID', 'What was checked', 'Area', 'Severity', 'How', 'Status' -Row $referenceRows.ToArray() -Width 1850, 2410, 1700, 1050, 1050, 1300))

    [void]$xml.Append((Get-MtWordParagraph -Text 'About this assessment' -Style Heading1))
    if ($hasAdvice) { [void]$xml.Append((Get-MtWordParagraph -Text '"Recommendation" is the start of the pack''s remediation guidance for a point that needs action, needs review or was not assessed, as plain text. A point that meets the requirement has none.' -Bullet)) }
    [void]$xml.Append((Get-MtWordParagraph -Text '"What was found" is the start of each result as plain text. The results file of the same run has the full text, including the steps to export a missing report and the links to Microsoft''s guidance.' -Bullet))
    [void]$xml.Append((Get-MtWordParagraph -Text 'The assessment reads settings and exported reports. It does not change anything in the tenant.' -Bullet))
    [void]$xml.Append((Get-MtWordParagraph -Text 'A point that could not be assessed is not a pass. Its row says what was missing.' -Bullet))

    return $xml.ToString()
}
