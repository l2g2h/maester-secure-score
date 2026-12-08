function Export-MtWordReport {
    <#
    .SYNOPSIS
        Writes Word reports of the Microsoft Secure Score and of Maester's findings from the results of a run.

    .DESCRIPTION
        Reads the Microsoft Secure Score that a Maester run added to its results and writes it as Word
        documents (.docx), one per audience:

        Executive       The score, the comparison with similar organizations, the score per category, the
                        candidate projects by product area and the actions worth the most. No remediation
                        steps and no links.
        Technical       Every scored action by product area, with its status, points, Microsoft's current-state
                        text and a link to where it is changed.
        Implementation  Per open action Microsoft's remediation steps, its ratings for user impact and
                        implementation cost, a link, and empty fields for an owner, a date and notes.

        Findings        Maester's own results: every failed check and every check to investigate, grouped by
                        benchmark (Maester, CIS, CISA, EIDSCA, ORCA and so on) with the highest severity first,
                        and the counts of the rest. The Secure Score check's rows are left out; the three
                        documents above cover them.

        Without -Audience all four are written. No installation of Word is needed.

        A Maester check can name the Secure Score action that scores the same setting (a Control value that
        points at the action's control ID). Such a check is then reported once: the action's row in the
        technical list and the implementation plan names the check and its result, and the findings
        document names it in a short list at the end and does not repeat it as a finding. No check carries
        such a value until the mapping exists in Maester, and until then the documents are unchanged.

        The Findings document is written only when the run included checks other than the Secure Score
        check. When it is, the executive summary also gets a short section with the counts per benchmark
        and the failed checks of the highest severity. The three Secure Score documents are written only
        when the results hold the score.

        The run must have included the score: add "MicrosoftScores": [ "SecureScore" ] to GlobalSettings in
        maester-config.json and sign in with SecurityEvents.Read.All before Invoke-Maester.

        The name on the cover, the cover picture and the heading colour come from a branding file, from the
        parameters, or both; a parameter wins over the file. With neither, the cover has no picture and no
        name. The branding file is JSON:

            {
              "PreparedBy": "Contoso Consulting",
              "CoverImage": "cover.png",
              "CoverImageWidthInches": 6.5,
              "AccentColor": "1F3864"
            }

        A relative CoverImage is read from the folder of the branding file. Keep the branding file outside
        any shared repository.

        Links to Microsoft's portals are written without the tenant ID, so a document passed on to others
        does not carry it.

    .PARAMETER Path
        The JSON results file of a Maester run, for example ./test-results/TestResults-2026-01-15-093000.json.

    .PARAMETER MaesterResults
        The results object of a Maester run, as Invoke-Maester -PassThru or Import-MtMaesterResult returns it.

    .PARAMETER OutputFolder
        The folder the documents are written to. By default the folder of the results file, or the current
        folder when the results are passed as an object.

    .PARAMETER Audience
        Which documents to write: Executive, Technical, Implementation, Findings. By default all four.

    .PARAMETER BrandingFile
        A JSON file with PreparedBy, CoverImage, CoverImageWidthInches and AccentColor.

    .PARAMETER PreparedBy
        Who prepared the report, shown on the cover. Overrides the branding file.

    .PARAMETER PreparedFor
        The organization the report is for, shown on the cover. By default the tenant name in the results.

    .PARAMETER CoverImage
        A PNG or JPEG picture for the cover. Overrides the branding file.

    .PARAMETER PreviousPath
        The results file of an earlier run of the same tenant. With it, the technical action list starts
        with a section "Changes since <date>": the Secure Score then and now, per category, the actions that
        gained or lost points, and Maester's own checks that pass now or no longer pass. Results of a
        different tenant are refused with a warning and the documents are written without the section.

    .PARAMETER CopilotResultsPath
        The results.json that the Copilot readiness pack's run script writes. With it the command also
        writes "Copilot readiness.docx": the counts per area, the points that need action, and one table per
        area with what was checked, its status, what was found and, when the pack's rows carry one, the
        recommendation. It can be given on its own, without
        results of a Maester run, to write only that document.

    .PARAMETER AccentColor
        Colour of the title and the headings as six hexadecimal digits, for example 1F3864. Overrides the
        branding file.

    .EXAMPLE
        Export-MtWordReport -Path ./test-results/TestResults-2026-01-15-093000.json

        Writes the executive summary, the technical action list, the implementation plan and the Maester
        findings next to the results file.

    .EXAMPLE
        Export-MtWordReport -Path ./results.json -Audience Executive -PreparedBy 'Contoso Consulting' -PreparedFor 'Fabrikam'

        Writes only the executive summary, with both names on the cover.

    .EXAMPLE
        Invoke-Maester -PassThru | Export-MtWordReport -OutputFolder ./reports -BrandingFile ~/maester-branding.json

        Runs Maester and writes the documents to ./reports with the cover picture and name from the
        branding file.

    .EXAMPLE
        Export-MtWordReport -CopilotResultsPath ./Output/20260115-093000/results.json -PreparedFor 'Fabrikam'

        Writes "Copilot readiness.docx" next to the results file of the Copilot readiness pack.

    .EXAMPLE
        Export-MtWordReport -Path ./run-march/results.json -PreviousPath ./run-january/results.json

        Writes the documents for the March run; the technical action list starts with what changed since
        the January run.

    .LINK
        https://maester.dev/docs/commands/Export-MtWordReport
    #>
    [CmdletBinding(DefaultParameterSetName = 'Path')]
    [OutputType([System.IO.FileInfo])]
    param(
        # Not mandatory for the binder: -CopilotResultsPath can be given on its own. Checked in the body.
        [Parameter(Position = 0, ParameterSetName = 'Path')]
        [Alias('FullName')]
        [string] $Path,

        [Parameter(Mandatory, ValueFromPipeline, ParameterSetName = 'Results')]
        [psobject] $MaesterResults,

        [Parameter()]
        [string] $OutputFolder,

        [Parameter()]
        [ValidateSet('Executive', 'Technical', 'Implementation', 'Findings')]
        [string[]] $Audience = @('Executive', 'Technical', 'Implementation', 'Findings'),

        [Parameter()]
        [string] $BrandingFile,

        [Parameter()]
        [string] $PreparedBy,

        [Parameter()]
        [string] $PreparedFor,

        [Parameter()]
        [string] $CoverImage,

        [Parameter()]
        [string] $AccentColor,

        [Parameter()]
        [string] $PreviousPath,

        [Parameter()]
        [string] $CopilotResultsPath
    )

    process {
        # The Copilot readiness pack's results can be given alone; then there are no results of a Maester run.
        $copilotOnly = $PSCmdlet.ParameterSetName -eq 'Path' -and -not $Path -and [bool]$CopilotResultsPath
        if ($PSCmdlet.ParameterSetName -eq 'Path' -and -not $Path -and -not $copilotOnly) {
            throw 'Give the results file of a Maester run with -Path, pipe the results of Invoke-Maester -PassThru, or give -CopilotResultsPath.'
        }
        if ($PSCmdlet.ParameterSetName -eq 'Path' -and $Path) {
            if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "The results file was not found: $Path" }
            $resolvedPath = (Resolve-Path -LiteralPath $Path).ProviderPath
            Write-Verbose "Reading the results from $resolvedPath"
            $MaesterResults = Get-Content -LiteralPath $resolvedPath -Raw | ConvertFrom-Json
            if (-not $OutputFolder) { $OutputFolder = Split-Path -Path $resolvedPath -Parent }
        }
        $copilotFile = $null
        if ($CopilotResultsPath) {
            if (-not (Test-Path -LiteralPath $CopilotResultsPath -PathType Leaf)) { throw "The Copilot readiness results file was not found: $CopilotResultsPath" }
            $copilotFile = Get-Item -LiteralPath $CopilotResultsPath
            if (-not $OutputFolder -and $copilotOnly) { $OutputFolder = $copilotFile.DirectoryName }
        }
        if (-not $OutputFolder) { $OutputFolder = (Get-Location).ProviderPath }

        $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }

        # The Secure Score documents need the score; the findings document needs checks that ran. A run can
        # hold either or both, and the command fails only when it can write nothing that was asked for.
        $secureScore = & $read (& $read $MaesterResults 'MicrosoftScores') 'SecureScore'
        $scoreProblem = if (-not $secureScore) {
            'These results hold no Microsoft Secure Score. Add "MicrosoftScores": [ "SecureScore" ] to GlobalSettings in maester-config.json, sign in with SecurityEvents.Read.All and run Invoke-Maester again.'
        } elseif ([string](& $read $secureScore 'Status') -ne 'Available') {
            "The Microsoft Secure Score could not be read in this run ($(& $read $secureScore 'Status')): $(& $read $secureScore 'Reason')"
        }
        $scoreAudience = @($Audience | Where-Object { $_ -ne 'Findings' })
        # An earlier run to compare with. It must be of the same tenant; anything else is refused, not guessed.
        $previousResults = $null
        if ($PreviousPath) {
            $previousFile = Resolve-Path -LiteralPath $PreviousPath -ErrorAction SilentlyContinue
            if (-not $previousFile) {
                Write-Warning "The earlier results file '$PreviousPath' was not found. The documents are written without the comparison."
            } else {
                Write-Verbose "Reading the earlier results from $previousFile"
                $candidate = $null
                try { $candidate = Get-Content -LiteralPath $previousFile -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop } catch { Write-Verbose "The earlier results could not be read: $($_.Exception.Message)" }
                $tenantNow = [string](& $read $MaesterResults 'TenantId'); $tenantBefore = [string](& $read $candidate 'TenantId')
                if (-not $candidate) {
                    Write-Warning "The earlier results file '$PreviousPath' could not be read as a results file. The documents are written without the comparison."
                } elseif ($tenantNow -and $tenantBefore -and $tenantNow -ne $tenantBefore) {
                    Write-Warning 'The earlier results are of a different tenant. The documents are written without the comparison.'
                } else {
                    $previousResults = $candidate
                }
            }
        }

        # The Maester checks that test what a Secure Score action scores, so such a finding is reported once.
        $controlMatch = Get-MtSecureScoreControlMatch -MaesterResults $MaesterResults
        $scoreForFindings = if (-not $scoreProblem) { $secureScore } else { $null }
        $findingsProbe = [System.Collections.Generic.List[string]]::new()
        $hasFindings = if ($MaesterResults) { [bool](Get-MtWordFindingsBody -MaesterResults $MaesterResults -Section Summary -Relationship $findingsProbe) } else { $false }
        $writeFindings = ('Findings' -in $Audience) -and $hasFindings
        if ($scoreProblem) {
            if (-not $writeFindings -and -not $copilotFile) { throw $scoreProblem }
            if ($scoreAudience.Count -gt 0 -and -not $copilotOnly) { Write-Warning "The Secure Score documents are not written. $scoreProblem" }
            $scoreAudience = @()
        }
        if ('Findings' -in $Audience -and -not $hasFindings -and -not $copilotOnly) {
            Write-Verbose 'The Maester findings document is not written: the results hold no check that ran besides the Secure Score check.'
        }

        # Branding: the file first, then the parameters over it.
        $branding = $null
        $brandingFolder = $null
        if ($BrandingFile) {
            if (-not (Test-Path -LiteralPath $BrandingFile -PathType Leaf)) { throw "The branding file was not found: $BrandingFile" }
            $brandingPath = (Resolve-Path -LiteralPath $BrandingFile).ProviderPath
            $brandingFolder = Split-Path -Path $brandingPath -Parent
            $branding = Get-Content -LiteralPath $brandingPath -Raw | ConvertFrom-Json
        }
        if (-not $PSBoundParameters.ContainsKey('PreparedBy')) { $PreparedBy = [string](& $read $branding 'PreparedBy') }
        if (-not $PSBoundParameters.ContainsKey('AccentColor')) { $AccentColor = [string](& $read $branding 'AccentColor') }
        if ($AccentColor -notmatch '^[0-9A-Fa-f]{6}$') { $AccentColor = '1F3864' }
        $imageWidth = 6.5
        $configuredWidth = & $read $branding 'CoverImageWidthInches'
        if ($configuredWidth -and [double]$configuredWidth -gt 0 -and [double]$configuredWidth -le 9) { $imageWidth = [double]$configuredWidth }

        $imagePath = $null
        if ($PSBoundParameters.ContainsKey('CoverImage')) {
            $imagePath = $CoverImage
        } elseif (& $read $branding 'CoverImage') {
            $imagePath = [string]$branding.CoverImage
            if (-not [System.IO.Path]::IsPathRooted($imagePath)) { $imagePath = Join-Path -Path $brandingFolder -ChildPath $imagePath }
        }
        $imageBytes = $null
        $imageSize = $null
        if ($imagePath) {
            if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) { throw "The cover picture was not found: $imagePath" }
            $imageBytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $imagePath).ProviderPath)
            $imageSize = Get-MtWordImageSize -Bytes $imageBytes
            if ($imageSize.Width -le 0) {
                Write-Warning "The cover picture is not a PNG or JPEG and is left out: $imagePath"
                $imageBytes = $null
                $imageSize = $null
            }
        }

        if (-not $PSBoundParameters.ContainsKey('PreparedFor')) {
            $tenantName = [string](& $read $MaesterResults 'TenantName')
            $PreparedFor = if ($tenantName -and $tenantName -notmatch 'not connected') { $tenantName } else { '' }
        }

        $documents = [ordered]@{
            Executive      = @{ File = 'Secure Score - Executive summary.docx'; Footer = 'Microsoft Secure Score: executive summary'; Landscape = $false }
            Technical      = @{ File = 'Secure Score - Technical action list.docx'; Footer = 'Microsoft Secure Score: technical action list'; Landscape = $true }
            Implementation = @{ File = 'Secure Score - Implementation plan.docx'; Footer = 'Microsoft Secure Score: implementation plan'; Landscape = $false }
        }

        foreach ($name in $documents.Keys) {
            if ($name -notin $scoreAudience) { continue }
            $relationships = [System.Collections.Generic.List[string]]::new()
            # The executive summary gets a short section on Maester's findings when the run has any.
            $extra = if ($name -eq 'Executive' -and $hasFindings) {
                Get-MtWordFindingsBody -MaesterResults $MaesterResults -Section Summary -Relationship $relationships -SecureScore $scoreForFindings -ControlMatch $controlMatch
            } elseif ($name -eq 'Technical' -and $previousResults) {
                # What changed since the earlier run opens the technical action list.
                Get-MtWordChangesBody -MaesterResults $MaesterResults -Previous $previousResults -Relationship $relationships
            } else { '' }
            $body = Get-MtWordSecureScoreBody -SecureScore $secureScore -Audience $name -Relationship $relationships -PreparedBy $PreparedBy -PreparedFor $PreparedFor -CoverImageSize $imageSize -CoverImageWidthInches $imageWidth -ExtraSection $extra -ControlMatch $controlMatch
            $target = Join-Path -Path $OutputFolder -ChildPath $documents[$name].File
            $written = Export-MtWordDocument -Path $target -Body $body -Relationship $relationships -CoverImage $imageBytes -CoverImageExtension $(if ($imageSize) { $imageSize.Extension } else { '' }) -AccentColor $AccentColor -FooterText $documents[$name].Footer -Landscape:$documents[$name].Landscape
            Write-Verbose "Wrote the $name document to $written"
            Get-Item -LiteralPath $written
        }

        if ($writeFindings) {
            $relationships = [System.Collections.Generic.List[string]]::new()
            $body = Get-MtWordFindingsBody -MaesterResults $MaesterResults -Section Document -Relationship $relationships -PreparedBy $PreparedBy -PreparedFor $PreparedFor -CoverImageSize $imageSize -CoverImageWidthInches $imageWidth -SecureScore $scoreForFindings -ControlMatch $controlMatch
            $target = Join-Path -Path $OutputFolder -ChildPath 'Maester findings.docx'
            $written = Export-MtWordDocument -Path $target -Body $body -Relationship $relationships -CoverImage $imageBytes -CoverImageExtension $(if ($imageSize) { $imageSize.Extension } else { '' }) -AccentColor $AccentColor -FooterText 'Maester findings' -Landscape
            Write-Verbose "Wrote the Findings document to $written"
            Get-Item -LiteralPath $written
        }

        if ($copilotFile) {
            Write-Verbose "Reading the Copilot readiness results from $($copilotFile.FullName)"
            $copilotRows = @(Get-Content -LiteralPath $copilotFile.FullName -Raw | ConvertFrom-Json)
            # The pack writes each run to a folder named for its date and time; otherwise use the file's date.
            $runDate = if ($copilotFile.Directory.Name -match '^(\d{4})(\d{2})(\d{2})-\d{6}$') { "$($Matches[1])-$($Matches[2])-$($Matches[3])" } else { $copilotFile.LastWriteTime.ToString('yyyy-MM-dd') }
            $relationships = [System.Collections.Generic.List[string]]::new()
            $body = Get-MtWordCopilotBody -Row $copilotRows -Relationship $relationships -PreparedBy $PreparedBy -PreparedFor $PreparedFor -RunDate $runDate -CoverImageSize $imageSize -CoverImageWidthInches $imageWidth
            if (-not $body) {
                Write-Warning "The Copilot readiness results file holds no result rows. 'Copilot readiness.docx' is not written."
            } else {
                $target = Join-Path -Path $OutputFolder -ChildPath 'Copilot readiness.docx'
                $written = Export-MtWordDocument -Path $target -Body $body -Relationship $relationships -CoverImage $imageBytes -CoverImageExtension $(if ($imageSize) { $imageSize.Extension } else { '' }) -AccentColor $AccentColor -FooterText 'Microsoft 365 Copilot readiness'
                Write-Verbose "Wrote the Copilot readiness document to $written"
                Get-Item -LiteralPath $written
            }
        }
    }
}
