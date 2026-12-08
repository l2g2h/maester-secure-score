function Get-MtWordSecureScoreBody {
    <#
    .SYNOPSIS
        Builds the body of a Microsoft Secure Score Word report for one audience.

    .DESCRIPTION
        Turns the Secure Score summary of a Maester run (MicrosoftScores.SecureScore in the results) into the
        content of a Word document. There are three audiences, and each gets its own document:

        Executive       The score, the comparison with similar organizations, the score per category, the
                        candidate projects by product area and the ten actions worth the most. No remediation
                        steps and no links.
        Technical       Every scored action by product area, with its status, points, Microsoft's current-state
                        text and a link to where it is changed.
        Implementation  Everything needed to carry the work out: per open action Microsoft's remediation steps,
                        its ratings for user impact and implementation cost, a link, and empty fields for an
                        owner, a date and notes; per product area a count-based estimate and a pointer to
                        Microsoft's licensing description.

        Grouping by product area, the status colours and the project names are this report's convention. The
        figures, the action titles, the ratings and the remediation texts are Microsoft's.

    .PARAMETER SecureScore
        The Secure Score summary: MicrosoftScores.SecureScore of a Maester result with Status 'Available'.

    .PARAMETER Audience
        Executive, Technical or Implementation.

    .PARAMETER Relationship
        The list the relationships of the document's hyperlinks are added to.

    .PARAMETER PreparedBy
        Who prepared the report, shown on the cover.

    .PARAMETER PreparedFor
        The organization the report is for, shown on the cover.

    .PARAMETER CoverImageSize
        Width and Height in pixels of the cover picture, from Get-MtWordImageSize. Leave out for a cover
        without a picture.

    .PARAMETER CoverImageWidthInches
        The width the cover picture is shown at.

    .PARAMETER ControlMatch
        For each Secure Score control ID, the Maester checks of the run that test the same setting, from
        Get-MtSecureScoreControlMatch. The technical list and the implementation plan name them beside the
        action, so the finding is reported once, with the action.

    .PARAMETER ExtraSection
        Content from another source, as WordprocessingML. In the executive summary it is placed before "About
        these numbers" (the summary of Maester's own findings); in the technical action list it is placed
        first (what changed since an earlier run). The implementation plan does not use it.

    .EXAMPLE
        $relationships = [System.Collections.Generic.List[string]]::new()
        Get-MtWordSecureScoreBody -SecureScore $results.MicrosoftScores.SecureScore -Audience Executive -Relationship $relationships

        Returns the body of the executive summary.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [object] $SecureScore,

        [Parameter(Mandatory)]
        [ValidateSet('Executive', 'Technical', 'Implementation')]
        [string] $Audience,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship,

        [string] $PreparedBy = '',

        [string] $PreparedFor = '',

        [object] $CoverImageSize,

        [double] $CoverImageWidthInches = 6.5,

        # A section from another source; see the parameter's help for where each audience places it.
        [string] $ExtraSection = '',

        # Control ID to the Maester checks that test the same setting, from Get-MtSecureScoreControlMatch.
        [hashtable] $ControlMatch = @{}
    )

    # The Maester checks of an action, as one line: "MT.1001 Failed, CIS.M365.1.1.3 Passed".
    # Read here, outside the script block, so the analyzer sees the parameter in use.
    $checksByControl = $ControlMatch
    $checksOf = {
        param($action)
        $id = [string]$action.Id
        if (-not $id -or -not $checksByControl.ContainsKey($id)) { return '' }
        (@($checksByControl[$id]) | ForEach-Object { "$($_.Id) $($_.Result)" }) -join ', '
    }

    $invariant = [cultureinfo]::InvariantCulture
    $number = { param($Value, [int] $Digits = 2) if ($null -eq $Value) { '' } else { ([math]::Round([double]$Value, $Digits)).ToString($invariant) } }
    $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }
    $stated = { param($Value) if ([string]::IsNullOrWhiteSpace([string]$Value)) { 'Not stated' } else { [string]$Value } }
    $note = { param([string] $Text) Get-MtWordParagraph -Text $Text -Style Note }
    $cell = { param([string] $Text, [switch] $Bold, [string] $Color = '', [int] $Size = 19) Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Text -Bold:$Bold -Color $Color -Size $Size) }

    $statusLabel = @{ Completed = 'Completed'; Partial = 'Partly done'; ToAddress = 'To address' }
    $statusColor = @{ Completed = '2E7D32'; Partial = 'E0A100'; ToAddress = 'C62828' }
    $statusOrder = @{ ToAddress = 0; Partial = 1; Completed = 2 }
    $dot = [string][char]0x25CF + ' '
    $statusRuns = { param([string] $Status) (Get-MtWordRun -Text $dot -Color $statusColor[$Status] -Size 24) + (Get-MtWordRun -Text $statusLabel[$Status] -Size 19) }

    # ---- Figures every audience uses
    $maxScore = [double]$SecureScore.MaxScore
    $percentage = $SecureScore.Percentage
    # A date read back from a results file is a DateTime; one from the run itself is text.
    $toUtc = {
        param($Value)
        if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
        if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime }
        $parsed = [datetime]::MinValue
        $style = [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal
        if ([datetime]::TryParse([string]$Value, $invariant, $style, [ref]$parsed)) { return $parsed }
        return $null
    }
    $createdAt = & $toUtc $SecureScore.CreatedAt
    $asOf = if ($createdAt) { $createdAt.ToString('yyyy-MM-dd', $invariant) } else { [string]$SecureScore.CreatedAt }

    $actions = @(@($SecureScore.Actions) | Where-Object { $_ } | ForEach-Object {
            $gap = if ($null -ne $_.MaxScore) { [math]::Max(0, [double]$_.MaxScore - [double]$_.Score) } else { 0 }
            $product = Get-MtSecureScoreProductArea -Service ([string]$_.Service)
            [pscustomobject]@{
                Action = $_
                Title  = [string]$_.Title
                Status = if ($statusLabel.ContainsKey([string]$_.Status)) { [string]$_.Status } else { 'ToAddress' }
                Gap    = $gap
                Area   = $product.Area
            }
        })
    $openActions = @($actions | Where-Object { $_.Status -ne 'Completed' })
    $totalGap = ($openActions | Measure-Object -Property Gap -Sum).Sum
    $gainOf = { param($Points) if ($maxScore -gt 0) { & $number (([double]$Points / $maxScore) * 100) 1 } else { '0' } }

    $areas = @($actions | Group-Object -Property Area | ForEach-Object {
            $group = @($_.Group)
            $open = @($group | Where-Object { $_.Status -ne 'Completed' } | Sort-Object -Property @{ Expression = 'Gap'; Descending = $true }, Title)
            $score = ($group | ForEach-Object { [double]$_.Action.Score } | Measure-Object -Sum).Sum
            $max = ($group | Where-Object { $null -ne $_.Action.MaxScore } | ForEach-Object { [double]$_.Action.MaxScore } | Measure-Object -Sum).Sum
            $product = Get-MtSecureScoreProductArea -Service ([string]$group[0].Action.Service)
            [pscustomobject]@{
                Area             = $_.Name
                Product          = $product.Product
                LicenseReference = $product.LicenseReference
                Total            = $group.Count
                Open             = $open
                Completed        = @($group | Where-Object { $_.Status -eq 'Completed' } | Sort-Object -Property Title)
                Gap              = ($open | Measure-Object -Property Gap -Sum).Sum
                Percentage       = if ($max -gt 0) { [math]::Round(($score / $max) * 100, 1) } else { $null }
                All              = @($group | Sort-Object -Property @{ Expression = { $statusOrder[$_.Status] } }, @{ Expression = 'Gap'; Descending = $true }, Title)
            }
        } | Sort-Object -Property @{ Expression = 'Gap'; Descending = $true }, Area)

    $comparative = @(@($SecureScore.Comparative) | Where-Object { $_ })
    $similar = $comparative | Where-Object { $_.Basis -eq 'TotalSeats' } | Select-Object -First 1
    $allTenants = $comparative | Where-Object { $_.Basis -eq 'AllTenants' } | Select-Object -First 1
    $seatRange = if ($similar -and $null -ne $similar.SeatSizeFrom -and $null -ne $similar.SeatSizeTo) { " ($($similar.SeatSizeFrom) to $($similar.SeatSizeTo) seats)" } else { '' }

    $unscored = @(@(& $read $SecureScore 'UnscoredActions') | Where-Object { $_ })
    $unscoredSection = {
        if ($unscored.Count -eq 0) { return '' }
        $rows = @($unscored | Group-Object -Property { (Get-MtSecureScoreProductArea -Service ([string]$_.Service)).Product } | Sort-Object -Property Count -Descending | ForEach-Object {
                $points = ($_.Group | Where-Object { $null -ne $_.MaxScore } | ForEach-Object { [double]$_.MaxScore } | Measure-Object -Sum).Sum
                , @($_.Name, [string]$_.Count, (& $number $points))
            })
        $text = "Microsoft publishes $($unscored.Count) further improvement actions that are not part of this tenant's score. They are counted here by product. They do not change the score above."
        (Get-MtWordParagraph -Text 'Actions that are not part of this score' -Style Heading1) + (Get-MtWordParagraph -Text $text) + (Get-MtWordTable -Header 'Product', 'Actions', 'Points they carry' -Row $rows -Width 5200, 1800, 2360)
    }

    $xml = [System.Text.StringBuilder]::new()

    # ---- Cover
    $subtitle = @{ Executive = 'Executive summary'; Technical = 'Technical action list'; Implementation = 'Implementation plan' }[$Audience]
    if ($CoverImageSize -and $CoverImageSize.Width -gt 0 -and $CoverImageSize.Height -gt 0) {
        $cx = [long]($CoverImageWidthInches * 914400)
        $cy = [long]($cx * $CoverImageSize.Height / $CoverImageSize.Width)
        $a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        $pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
        [void]$xml.Append("<w:p><w:pPr><w:spacing w:after=`"300`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"1`" name=`"Cover picture`" descr=`"Cover picture`"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=`"$a`" noChangeAspect=`"1`"/></wp:cNvGraphicFramePr><a:graphic xmlns:a=`"$a`"><a:graphicData uri=`"$pic`"><pic:pic xmlns:pic=`"$pic`"><pic:nvPicPr><pic:cNvPr id=`"1`" name=`"cover`"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=`"rIdCover`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")
    }
    [void]$xml.Append((Get-MtWordParagraph -Text 'Microsoft Secure Score' -Style Title))
    [void]$xml.Append((Get-MtWordParagraph -Text $subtitle -Style Subtitle))
    $prepared = if ($PreparedBy -and $PreparedFor) { "Prepared by $PreparedBy for $PreparedFor" } elseif ($PreparedBy) { "Prepared by $PreparedBy" } elseif ($PreparedFor) { "Prepared for $PreparedFor" } else { '' }
    if ($prepared) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $prepared -Size 24))) }
    [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Secure Score data as of $asOf" -Size 22 -Color '595959')))
    [void]$xml.Append((Get-MtWordParagraph -PageBreak))

    if ($Audience -eq 'Executive') {
        # ---- At a glance
        [void]$xml.Append((Get-MtWordParagraph -Text 'At a glance' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Runs ((Get-MtWordRun -Text "Your Microsoft Secure Score is $(& $number $percentage)% " -Bold -Size 26) + (Get-MtWordRun -Text "($(& $number $SecureScore.CurrentScore) of $(& $number $maxScore) points)." -Size 26))))
        if ($similar -and $null -ne $similar.AveragePercentage) {
            $difference = [double]$similar.AveragePercentage - [double]$percentage
            $position = if ($difference -gt 0) { "You are $(& $number $difference) points behind them." } elseif ($difference -lt 0) { "You are $(& $number (-$difference)) points ahead of them." } else { 'You are level with them.' }
            [void]$xml.Append((Get-MtWordParagraph -Text "Organizations of a similar size$seatRange average $(& $number $similar.AveragePercentage)%. $position" -Bullet))
        }
        if ($allTenants -and $null -ne $allTenants.AveragePercentage) {
            [void]$xml.Append((Get-MtWordParagraph -Text "Across all Microsoft 365 tenants the average is $(& $number $allTenants.AveragePercentage)%." -Bullet))
        }
        [void]$xml.Append((Get-MtWordParagraph -Text "$($openActions.Count) of your $($actions.Count) scored actions are still open. Completing all of them is worth $(& $number $totalGap) points." -Bullet))

        # ---- Categories against similar organizations
        $peerByCategory = @{}
        foreach ($entry in @(& $read $SecureScore 'ComparativeCategories')) {
            if ($entry -and $entry.Basis -eq 'TotalSeats' -and [double]$entry.MaxScore -gt 0) { $peerByCategory[[string]$entry.Category] = [math]::Round(([double]$entry.AverageScore / [double]$entry.MaxScore) * 100, 1) }
        }
        $categoryRows = [System.Collections.Generic.List[object]]::new()
        $widest = $null
        foreach ($category in @($SecureScore.Categories)) {
            if (-not $category) { continue }
            $own = $category.Percentage
            $peer = if ($peerByCategory.ContainsKey([string]$category.Category)) { $peerByCategory[[string]$category.Category] } else { $null }
            $points = if ($null -ne $category.MaxScore) { "$(& $number $category.CurrentScore) of $(& $number $category.MaxScore)" } else { & $number $category.CurrentScore }
            $differenceCell = ''
            if ($null -ne $own -and $null -ne $peer) {
                $delta = [math]::Round([double]$own - [double]$peer, 1)
                $color = if ($delta -ge 0) { $statusColor.Completed } elseif ($delta -gt -10) { $statusColor.Partial } else { $statusColor.ToAddress }
                $sign = if ($delta -gt 0) { '+' } else { '' }
                $differenceCell = Get-MtWordParagraph -Runs ((Get-MtWordRun -Text $dot -Color $color -Size 24) + (Get-MtWordRun -Text "$sign$(& $number $delta 1)" -Size 19))
                if ($delta -lt 0 -and (-not $widest -or $delta -lt $widest.Delta)) { $widest = [pscustomobject]@{ Category = [string]$category.Category; Own = $own; Peer = $peer; Delta = $delta } }
            }
            $categoryRows.Add(@([string]$category.Category, $points, $(if ($null -ne $own) { "$(& $number $own 1)%" } else { 'Not available' }), $(if ($null -ne $peer) { "$(& $number $peer 1)%" } else { 'Not reported' }), $differenceCell))
        }
        if ($widest) {
            [void]$xml.Append((Get-MtWordParagraph -Text "The widest gap to similar organizations is in $($widest.Category): you are at $(& $number $widest.Own 1)%, they average $(& $number $widest.Peer 1)%." -Bullet))
        }

        $comparisonAt = & $toUtc (& $read $SecureScore 'ComparativeAsOf')
        $comparisonDay = if ($comparisonAt -and $comparisonAt.ToString('yyyy-MM-dd', $invariant) -ne $asOf) { ", as of $($comparisonAt.ToString('yyyy-MM-dd', $invariant))" } else { '' }
        $measureRows = [System.Collections.Generic.List[object]]::new()
        $measureRows.Add(@('Your organization', "$(& $number $percentage)%", "$(& $number $SecureScore.CurrentScore) of $(& $number $maxScore) points on $asOf"))
        if ($similar -and $null -ne $similar.AveragePercentage) { $measureRows.Add(@("Similar size$seatRange", "$(& $number $similar.AveragePercentage)%", "Average reported by Microsoft for tenants in the same seat range$comparisonDay")) }
        if ($allTenants -and $null -ne $allTenants.AveragePercentage) { $measureRows.Add(@('All tenants', "$(& $number $allTenants.AveragePercentage)%", 'Average reported by Microsoft across all tenants')) }
        [void]$xml.Append((Get-MtWordParagraph -Text ''))
        [void]$xml.Append((Get-MtWordTable -Header 'Measure', 'Score', 'What it means' -Row $measureRows.ToArray() -Width 3600, 1700, 4060))

        # ---- Trend
        $trend = @(@($SecureScore.Trend) | Where-Object { $_ -and $_.Date })
        if ($trend.Count -ge 2) {
            $dated = @($trend | ForEach-Object {
                    $when = & $toUtc $_.Date
                    if ($when) { [pscustomobject]@{ When = $when; Point = $_ } }
                } | Sort-Object -Property When)
            if ($dated.Count -ge 2) {
                $latest = $dated[-1]
                $picks = [System.Collections.Generic.List[object]]::new()
                $picks.Add($dated[0])
                $monthAgo = $dated | Where-Object { ($latest.When - $_.When).TotalDays -ge 29 } | Select-Object -Last 1
                if ($monthAgo -and $monthAgo.When -ne $dated[0].When) { $picks.Add($monthAgo) }
                $picks.Add($latest)
                $trendRows = @($picks | ForEach-Object {
                        $days = [int][math]::Round(($latest.When - $_.When).TotalDays)
                        $label = if ($days -eq 0) { 'Latest' } elseif ($days -eq 1) { '1 day earlier' } else { "$days days earlier" }
                        $change = if ($days -eq 0 -or $null -eq $_.Point.Percentage -or $null -eq $latest.Point.Percentage) { '' } else {
                            $moved = [math]::Round([double]$latest.Point.Percentage - [double]$_.Point.Percentage, 2)
                            if ($moved -gt 0) { "Up $(& $number $moved) since then" } elseif ($moved -lt 0) { "Down $(& $number (-$moved)) since then" } else { 'No change since then' }
                        }
                        , @($label, $_.When.ToString('yyyy-MM-dd', $invariant), "$(& $number $_.Point.Percentage)%", "$(& $number $_.Point.CurrentScore) of $(& $number $_.Point.MaxScore)", $change)
                    })
                [void]$xml.Append((Get-MtWordParagraph -Text 'How the score has moved' -Style Heading1))
                [void]$xml.Append((Get-MtWordParagraph -Text "Microsoft keeps a daily Secure Score for up to 90 days. This run holds $($dated.Count) days."))
                [void]$xml.Append((Get-MtWordTable -Header 'When', 'Date', 'Score', 'Points', 'Change' -Row $trendRows -Width 1900, 1500, 1300, 2200, 2460))
                [void]$xml.Append((& $note 'The maximum can change when Microsoft adds or retires actions, so the percentage can move without a change in the tenant.'))
            }
        }

        if ($categoryRows.Count -gt 0) {
            [void]$xml.Append((Get-MtWordParagraph -Text 'Where you stand by category' -Style Heading1))
            if ($peerByCategory.Count -gt 0) {
                [void]$xml.Append((Get-MtWordParagraph -Text 'Secure Score groups its actions into categories. The table compares your share of the available points in each category with the average for organizations of a similar size.'))
                [void]$xml.Append((Get-MtWordTable -Header 'Category', 'Your points', 'Your score', 'Similar size', 'Difference' -Row $categoryRows.ToArray() -Width 2300, 2000, 1700, 1900, 1460))
                [void]$xml.Append((& $note "The per-category averages come from Microsoft's Secure Score data. Microsoft publishes them with the score but does not describe them in its reference documentation, so treat them as indicative."))
                [void]$xml.Append((& $note "Green: at or ahead of similar organizations. Yellow: within 10 points behind. Red: more than 10 points behind. These colours are this report's convention, not a Microsoft rating."))
            } else {
                # Microsoft gave no averages per category for this run: show the tenant's own figures only.
                [void]$xml.Append((Get-MtWordParagraph -Text 'Secure Score groups its actions into categories. The table shows your share of the available points in each. Microsoft gave no averages for similar organizations with this score, so there is no comparison.'))
                $ownRows = @($categoryRows | ForEach-Object { , @($_[0], $_[1], $_[2]) })
                [void]$xml.Append((Get-MtWordTable -Header 'Category', 'Your points', 'Your score' -Row $ownRows -Width 3600, 3000, 2760))
            }
        }

        # ---- Projects
        $projectRows = @($areas | Where-Object { $_.Open.Count -gt 0 } | ForEach-Object {
                $name = (& $cell $_.Area -Bold) + $(if ($null -ne $_.Percentage) { & $cell "Currently $(& $number $_.Percentage 1)% of this area's points" -Color '595959' -Size 17 } else { '' })
                # Why the area matters: the threats Microsoft lists for its open actions, most frequent first,
                # and a public incident of that kind when one is recorded for the product.
                $threats = @($_.Open | ForEach-Object { @($_.Action.Threats) } | Where-Object { $_ } | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } |
                        Group-Object | Sort-Object -Property @{ Expression = 'Count'; Descending = $true }, Name | Select-Object -First 5 | ForEach-Object { $_.Name })
                $why = ''
                if ($threats.Count -gt 0) {
                    $why += Get-MtWordParagraph -Runs ((Get-MtWordRun -Text 'Microsoft lists these threats for the open actions: ' -Size 18 -Bold) + (Get-MtWordRun -Text "$($threats -join ', ')." -Size 18))
                }
                $riskNote = Get-MtSecureScoreRiskNote -Product $_.Product
                if ($riskNote) {
                    $why += Get-MtWordParagraph -Runs ((Get-MtWordRun -Text 'Example: ' -Size 18 -Bold) + (Get-MtWordRun -Text "$($riskNote.Text) " -Size 18) + (Get-MtWordLink -Url $riskNote.SourceUrl -Text "Source: $($riskNote.SourceTitle)" -Relationship $Relationship -Size 18))
                }
                if (-not $why) { $why = Get-MtWordParagraph -Runs (Get-MtWordRun -Text 'Microsoft lists no threats for these actions.' -Size 18 -Color '595959') }
                , @($name, "$($_.Open.Count) of $($_.Total)", "+$(& $gainOf $_.Gap)% ($(& $number $_.Gap) pts)", $why)
            })
        if ($projectRows.Count -gt 0) {
            [void]$xml.Append((Get-MtWordParagraph -Text 'Suggested projects' -Style Heading1))
            [void]$xml.Append((Get-MtWordParagraph -Text 'The open actions fall into the product areas below. Each row is a candidate project, ordered by how much of the score it would recover. The gain is the share of the maximum score those actions are worth.'))
            [void]$xml.Append((Get-MtWordTable -Header 'Project', 'Open actions', 'Score gain', 'Why it matters' -Row $projectRows -Width 2500, 1100, 1400, 4360))
            [void]$xml.Append((& $note 'The threats are the labels Microsoft attaches to each action. The examples are public incidents of the kind these settings guard against, each with its source. They are not findings in this tenant, and no single setting would have stopped them.'))
            [void]$xml.Append((& $note "Grouping by product area is this report's convention. Microsoft assigns each action to a product; the project names are ours."))
        }

        # ---- Top ten
        $top = @($openActions | Where-Object { $_.Gap -gt 0 } | Sort-Object -Property @{ Expression = 'Gap'; Descending = $true }, Title | Select-Object -First 10)
        if ($top.Count -gt 0) {
            $topRows = @($top | ForEach-Object {
                    , @((& $cell $_.Title), ($_.Area -replace ' \(.*\)$', ''), "+$(& $gainOf $_.Gap)%", (& $stated $_.Action.UserImpact))
                })
            $heading = if ($top.Count -eq 10) { 'Ten actions worth the most' } else { 'The actions worth the most' }
            [void]$xml.Append((Get-MtWordParagraph -Text $heading -Style Heading1))
            [void]$xml.Append((Get-MtWordTable -Header 'Action', 'Project', 'Gain', 'User impact' -Row $topRows -Width 4300, 2400, 1200, 1460))
            [void]$xml.Append((& $note "User impact is Microsoft's own rating for each action. `"Not stated`" means Microsoft gives none."))
        }

        if ($ExtraSection) { [void]$xml.Append($ExtraSection) }

        # ---- About
        [void]$xml.Append((Get-MtWordParagraph -Text 'About these numbers' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text "Microsoft Secure Score measures how many of Microsoft's recommended security settings are in place. It covers the settings Microsoft scores; it is not a complete security assessment." -Bullet))
        [void]$xml.Append((Get-MtWordParagraph -Text 'The score changes as Microsoft adds and retires actions, so the maximum can move without any change in your tenant.' -Bullet))
        [void]$xml.Append((Get-MtWordParagraph -Text "All figures are from Microsoft Graph for $asOf. The technical action list has every scored action with its status and a link to where it is changed. The implementation plan adds Microsoft's steps for each open action." -Bullet))
    }

    if ($Audience -eq 'Technical') {
        # What changed since an earlier run, when the caller compared two runs.
        if ($ExtraSection) { [void]$xml.Append($ExtraSection) }
        [void]$xml.Append((Get-MtWordParagraph -Text 'How to read this list' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text "Every action Microsoft scores for this tenant is listed below, grouped by product area. There are $($actions.Count) actions; $($openActions.Count) are open. The score is $(& $number $percentage)% ($(& $number $SecureScore.CurrentScore) of $(& $number $maxScore) points) on $asOf."))
        [void]$xml.Append((Get-MtWordParagraph -Runs ((& $statusRuns 'ToAddress') + (Get-MtWordRun -Text '   no points earned yet.      ') + (& $statusRuns 'Partial') + (Get-MtWordRun -Text '   some points earned.      ') + (& $statusRuns 'Completed') + (Get-MtWordRun -Text '   all points earned.'))))
        [void]$xml.Append((Get-MtWordParagraph -Text "Within each area, open actions come first, largest gain first. `"Current state`" is Microsoft's own status text for the tenant. `"Open`" links to the page Microsoft gives for making the change."))

        foreach ($area in $areas) {
            [void]$xml.Append((Get-MtWordParagraph -Text $area.Area -Style Heading2))
            [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "$($area.Open.Count) of $($area.Total) actions open. $(& $number $area.Gap) points available (+$(& $gainOf $area.Gap)% of the maximum score)." -Color '404040') -KeepNext))
            $rows = @($area.All | ForEach-Object {
                    $action = $_.Action
                    $points = if ($null -ne $action.MaxScore) { "$(& $number $action.Score) of $(& $number $action.MaxScore)" } else { & $number $action.Score }
                    $state = ConvertFrom-MtWordHtml -Html ([string]$action.ImplementationStatus) -Relationship $Relationship -Size 19
                    if (-not $state) { $state = & $cell 'Not stated' }
                    $where = if ([string]$action.ActionUrl -match '^https?://') { Get-MtWordParagraph -Runs (Get-MtWordLink -Url ([string]$action.ActionUrl) -Text 'Open' -Relationship $Relationship -Size 19) } else { '' }
                    $checks = & $checksOf $action
                    $title = if ($checks) { (& $cell $_.Title) + (Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Maester: $checks" -Size 17 -Color '595959')) } else { & $cell $_.Title }
                    , @($title, (Get-MtWordParagraph -Runs (& $statusRuns $_.Status)), $points, $state, (& $stated $action.UserImpact), $where)
                })
            [void]$xml.Append((Get-MtWordTable -Header 'Action', 'Status', 'Points', 'Current state', 'User impact', 'Where' -Row $rows -Width 3900, 1500, 1200, 3800, 1300, 1260))
        }
        [void]$xml.Append((& $unscoredSection))
    }

    if ($Audience -eq 'Implementation') {
        [void]$xml.Append((Get-MtWordParagraph -Text 'How to use this plan' -Style Heading1))
        [void]$xml.Append((Get-MtWordParagraph -Text "This plan lists the $($openActions.Count) open Secure Score actions of $($actions.Count) scored, grouped by product area, largest gain first. Completing all of them is worth $(& $number $totalGap) points (+$(& $gainOf $totalGap)% of the maximum score). The score is $(& $number $percentage)% on $asOf."))
        [void]$xml.Append((Get-MtWordParagraph -Text "The steps, the ratings for user impact and implementation cost, and the description of what changes for users are Microsoft's own texts for each action. Test a change before it reaches all users; Microsoft's text describes the setting, not your environment." -Bullet))
        [void]$xml.Append((Get-MtWordParagraph -Text 'Owner, target date and notes are left empty for the team that carries out the work.' -Bullet))
        [void]$xml.Append((Get-MtWordParagraph -Text "The estimate for each area counts Microsoft's implementation-cost ratings. It is a count, not a time estimate." -Bullet))

        foreach ($area in $areas) {
            if ($area.Open.Count -eq 0) { continue }
            [void]$xml.Append((Get-MtWordParagraph -Text $area.Area -Style Heading1))
            [void]$xml.Append((Get-MtWordParagraph -Text "$($area.Open.Count) of $($area.Total) actions open. $(& $number $area.Gap) points available (+$(& $gainOf $area.Gap)% of the maximum score)."))

            $costs = @($area.Open | Group-Object -Property { & $stated $_.Action.ImplementationCost } | Sort-Object -Property Count -Descending | ForEach-Object { "$($_.Count) rated $($_.Name.ToLowerInvariant())" })
            [void]$xml.Append((Get-MtWordParagraph -Runs ((Get-MtWordRun -Text 'Estimate: ' -Bold) + (Get-MtWordRun -Text "$($area.Open.Count) open actions. Microsoft's implementation cost: $($costs -join ', ')."))))
            [void]$xml.Append((Get-MtWordParagraph -Runs ((Get-MtWordRun -Text 'Licence: ' -Bold) + (Get-MtWordRun -Text "these actions are for $($area.Product). Some may need a plan the tenant does not hold. Check before planning: ") + (Get-MtWordLink -Url $area.LicenseReference -Text "Microsoft's licensing description" -Relationship $Relationship))))

            foreach ($item in $area.Open) {
                $action = $item.Action
                [void]$xml.Append((Get-MtWordParagraph -Text $item.Title -Style Heading3))
                $points = if ($null -ne $action.MaxScore) { "$(& $number $action.Score) of $(& $number $action.MaxScore) points. Completing it adds $(& $number $item.Gap) (+$(& $gainOf $item.Gap)% of the maximum score)." } else { "$(& $number $action.Score) points." }
                $state = ConvertFrom-MtWordHtml -Html ([string]$action.ImplementationStatus) -Relationship $Relationship -Size 19
                $impact = ConvertFrom-MtWordHtml -Html ([string]$action.RemediationImpact) -Relationship $Relationship -Size 19
                $steps = ConvertFrom-MtWordHtml -Html ([string]$action.Remediation) -Relationship $Relationship -Size 19
                $where = if ([string]$action.ActionUrl -match '^https?://') { Get-MtWordParagraph -Runs (Get-MtWordLink -Url ([string]$action.ActionUrl) -Text 'Open the page Microsoft gives for this action' -Relationship $Relationship -Size 19) } else { & $cell 'Not stated' }
                $empty = '<w:p/>'
                $rows = @(
                    , @('Status', (Get-MtWordParagraph -Runs (& $statusRuns $item.Status)))
                    , @('Points', $points)
                    , @('User impact', (& $stated $action.UserImpact))
                    , @('Implementation cost', (& $stated $action.ImplementationCost))
                    , @('Current state', $(if ($state) { $state } else { & $cell 'Not stated' }))
                    , @('What changes for users', $(if ($impact) { $impact } else { & $cell 'Not stated' }))
                    , @("Microsoft's steps", $(if ($steps) { $steps } else { & $cell 'Not stated' }))
                    , @('Where', $where)
                    , @('Owner', $empty)
                    , @('Target date', $empty)
                    , @('Notes', ($empty * 3))
                )
                # Only when this run maps checks to actions: the Maester checks that test the same setting.
                $checks = & $checksOf $action
                if ($checks) {
                    $withChecks = [System.Collections.Generic.List[object]]::new()
                    foreach ($row in $rows) {
                        $withChecks.Add($row)
                        if ($row[0] -eq 'Where') { $withChecks.Add(@('Maester checks', (& $cell $checks))) }
                    }
                    $rows = $withChecks.ToArray()
                }
                [void]$xml.Append((Get-MtWordTable -Row $rows -Width 2200, 7160 -FirstColumnFill 'F2F2F2'))
            }

            if ($area.Completed.Count -gt 0) {
                [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text "Already completed in this area ($($area.Completed.Count))" -Bold) -KeepNext))
                foreach ($done in $area.Completed) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $done.Title -Size 19) -Bullet)) }
            }
        }
        [void]$xml.Append((& $unscoredSection))
    }

    return $xml.ToString()
}
