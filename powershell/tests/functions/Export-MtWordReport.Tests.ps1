Describe 'Export-MtWordReport' {
    BeforeAll {
        Import-Module $PSScriptRoot/../../Maester.psd1 -Force
        . "$PSScriptRoot/../helpers/Use-MtModuleFunction.ps1"
        Use-MtModuleFunction -Name ConvertFrom-MtWordHtml, Get-MtWordLink, Get-MtSecureScoreProductArea, Get-MtWordImageSize

        # Made-up figures. The tenant ID in the links is a fixed fake value.
        $script:FakeTenantId = '11111111-2222-3333-4444-555555555555'

        function Get-FakeAction {
            param([string] $Id, [string] $Title, [string] $Service, [string] $Category, [double] $Score, [double] $Max, [string] $Status, [string] $Cost = 'Low')
            [pscustomobject]@{
                Id                   = $Id
                Title                = $Title
                Category             = $Category
                Service              = $Service
                Status               = $Status
                State                = 'Default'
                Score                = $Score
                MaxScore             = $Max
                Percentage           = if ($Max -gt 0) { [math]::Round($Score / $Max * 100, 2) } else { $null }
                ImplementationStatus = "<p>State of $Id &amp; more</p><ul><li>Policy A</li></ul>"
                LastSynced           = '2026-11-03T00:00:00Z'
                UserImpact           = 'Low'
                ImplementationCost   = $Cost
                ActionType           = 'Config'
                Rank                 = 1
                Threats              = @('Account Breach')
                Remediation          = "<ol><li>Open the <a href=`"https://example.com/portal?tid=$($script:FakeTenantId)&view=1`">portal page</a>.</li><li>Turn on $Id.</li></ol>"
                RemediationImpact    = "Users notice $Id."
                ActionUrl            = "https://example.com/action/$Id`?tid=$($script:FakeTenantId)"
            }
        }

        function Get-FakeResult {
            [pscustomobject]@{
                TenantName      = 'Fixture Tenant'
                MicrosoftScores = [pscustomobject]@{
                    SecureScore = [pscustomobject]@{
                        Status          = 'Available'
                        Reason          = $null
                        CreatedAt       = '2026-11-03T00:00:00Z'
                        CurrentScore    = 30
                        MaxScore        = 60
                        Percentage      = 50
                        Comparative     = @(
                            [pscustomobject]@{ Basis = 'AllTenants'; AveragePercentage = 41.5; SeatSizeFrom = $null; SeatSizeTo = $null },
                            [pscustomobject]@{ Basis = 'TotalSeats'; AveragePercentage = 62.5; SeatSizeFrom = 101; SeatSizeTo = 250 }
                        )
                        ComparativeCategories = @(
                            [pscustomobject]@{ Basis = 'TotalSeats'; Category = 'Identity'; AverageScore = 24; MaxScore = 30 },
                            [pscustomobject]@{ Basis = 'TotalSeats'; Category = 'Apps'; AverageScore = 6; MaxScore = 30 }
                        )
                        Categories      = @(
                            [pscustomobject]@{ Category = 'Apps'; Controls = 2; CurrentScore = 20; MaxScore = 30; Percentage = 66.67 },
                            [pscustomobject]@{ Category = 'Identity'; Controls = 2; CurrentScore = 10; MaxScore = 30; Percentage = 33.33 }
                        )
                        Trend           = @(
                            [pscustomobject]@{ Date = '2026-09-20T00:00:00Z'; CurrentScore = 18; MaxScore = 60; Percentage = 30 },
                            [pscustomobject]@{ Date = '2026-10-04T00:00:00Z'; CurrentScore = 24; MaxScore = 60; Percentage = 40 },
                            [pscustomobject]@{ Date = '2026-11-03T00:00:00Z'; CurrentScore = 30; MaxScore = 60; Percentage = 50 }
                        )
                        Actions         = @(
                            (Get-FakeAction -Id 'FixMfa' -Title 'Require MFA for administrators' -Service 'AzureAD' -Category 'Identity' -Score 0 -Max 20 -Status 'ToAddress' -Cost 'Moderate'),
                            (Get-FakeAction -Id 'FixLegacy' -Title 'Block legacy authentication' -Service 'AzureAD' -Category 'Identity' -Score 10 -Max 10 -Status 'Completed'),
                            (Get-FakeAction -Id 'FixLinks' -Title 'Create Safe Links policies' -Service 'MDO' -Category 'Apps' -Score 5 -Max 15 -Status 'Partial'),
                            (Get-FakeAction -Id 'FixAttach' -Title 'Turn on Safe Attachments' -Service 'MDO' -Category 'Apps' -Score 15 -Max 15 -Status 'Completed')
                        )
                        UnscoredActions = @(
                            [pscustomobject]@{ Id = 'DeviceThing'; Title = 'Onboard devices'; Category = 'Device'; Service = 'MDATP'; MaxScore = 9; UserImpact = 'Low'; ImplementationCost = 'Low'; ActionUrl = 'https://example.com/devices' }
                        )
                    }
                }
            }
        }

        # Checks of a run besides the Secure Score check, for the findings document.
        function Get-FakeCheck {
            param([string] $Id, [string] $Title, [string] $Suite, [string] $Severity, [string] $Result, [string] $Found = '', [object] $Package = $null, [string] $ParentId = '')
            [pscustomobject]@{
                Id = $Id; Title = $Title; Suite = $Suite; Severity = $Severity; Result = $Result; ParentId = $ParentId; Package = $Package
                HelpUrl = "https://maester.dev/docs/tests/$Id"
                ResultDetail = [pscustomobject]@{ TestResult = $Found }
            }
        }
        function Get-FakeResultWithChecks {
            $result = Get-FakeResult
            $checks = @(
                (Get-FakeCheck -Id 'MT.1264.AdminMFAV2' -Title 'Secure Score row' -Suite 'Maester' -Severity 'High' -Result 'Failed' -ParentId 'MT.1264'),
                (Get-FakeCheck -Id 'MT.1001' -Title 'Device compliance policy exists' -Suite 'Maester' -Severity 'High' -Result 'Failed' -Found "No policy requires **device compliance**.`n`n| Name | State |`n|---|---|`n| Alpha | off |"),
                (Get-FakeCheck -Id 'MT.1016' -Title 'Guests cannot enumerate <groups> & users' -Suite 'Maester' -Severity 'Critical' -Result 'Failed' -Found "See [the setting](https://entra.microsoft.com/x?tid=$script:FakeTenantId)."),
                (Get-FakeCheck -Id 'MT.1024' -Title 'Recommendations are addressed' -Suite 'Maester' -Severity 'Low' -Result 'Investigate' -Found 'Review the open recommendations.'),
                (Get-FakeCheck -Id 'MT.1003' -Title 'A policy covers all apps' -Suite 'Maester' -Severity 'Medium' -Result 'Passed'),
                (Get-FakeCheck -Id 'MT.1099' -Title 'A check that did not run' -Suite 'Maester' -Severity 'Medium' -Result 'NotRun'),
                (Get-FakeCheck -Id 'CIS.M365.1.1.3' -Title 'Between two and four global admins' -Suite 'CIS' -Severity 'High' -Result 'Failed' -Found 'Seven were found.'),
                (Get-FakeCheck -Id 'CIS.M365.2.1.1' -Title 'Safe Links is enabled' -Suite 'CIS' -Severity 'Medium' -Result 'Skipped'),
                (Get-FakeCheck -Id 'ORCA.100' -Title 'Bulk complaint level' -Suite 'ORCA' -Severity 'Medium' -Result 'Passed'),
                (Get-FakeCheck -Id 'CNT.1' -Title 'Break-glass accounts are excluded' -Suite 'CNT' -Severity 'High' -Result 'Failed' -Found 'One policy does not exclude them.' -Package ([pscustomobject]@{ Id = 'contoso.baseline'; Name = 'Contoso baseline' }))
            )
            $result | Add-Member -NotePropertyName Tests -NotePropertyValue $checks
            $result | Add-Member -NotePropertyName ExecutedAt -NotePropertyValue '2026-11-03T10:00:00Z'
            $result
        }

        function Get-DocxPart {
            param([string] $Path, [string] $Part)
            $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
            try {
                $entry = $zip.GetEntry($Part)
                if (-not $entry) { return $null }
                $reader = [System.IO.StreamReader]::new($entry.Open())
                try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
            } finally {
                $zip.Dispose()
            }
        }
    }

    BeforeEach {
        $script:Folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        New-Item -Path $script:Folder -ItemType Directory | Out-Null
    }

    Context 'Documents written' {
        It 'writes the three documents when no audience is named' {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder)

            $files.Name | Should -Be @('Secure Score - Executive summary.docx', 'Secure Score - Technical action list.docx', 'Secure Score - Implementation plan.docx')
            $files | ForEach-Object { $_.Length | Should -BeGreaterThan 0 }
        }

        It 'writes only the audience that is named' {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical)

            $files.Name | Should -Be @('Secure Score - Technical action list.docx')
            (Get-ChildItem -Path $script:Folder).Count | Should -Be 1
        }

        It 'reads a results file and writes next to it by default' {
            $resultsPath = Join-Path $script:Folder 'TestResults.json'
            Get-FakeResult | ConvertTo-Json -Depth 10 | Set-Content -Path $resultsPath

            $files = @(Export-MtWordReport -Path $resultsPath -Audience Executive)

            $files[0].DirectoryName | Should -Be (Get-Item $script:Folder).FullName
            (Get-DocxPart -Path $files[0].FullName -Part 'word/document.xml') | Should -Match 'Secure Score data as of 2026-11-03'
        }

        It 'writes parts that are well-formed XML' {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder)

            foreach ($file in $files) {
                foreach ($part in '[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/footer1.xml', 'word/_rels/document.xml.rels') {
                    { [xml](Get-DocxPart -Path $file.FullName -Part $part) } | Should -Not -Throw -Because "$part of $($file.Name)"
                }
            }
        }

        It 'writes the technical list in landscape and the others in portrait' {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder)

            (Get-DocxPart -Path ($files | Where-Object Name -Match 'Technical').FullName -Part 'word/document.xml') | Should -Match 'w:orient="landscape"'
            (Get-DocxPart -Path ($files | Where-Object Name -Match 'Executive').FullName -Part 'word/document.xml') | Should -Not -Match 'w:orient="landscape"'
        }
    }

    Context 'What each audience gets' {
        BeforeEach {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder)
            $script:Executive = Get-DocxPart -Path ($files | Where-Object Name -Match 'Executive').FullName -Part 'word/document.xml'
            $script:ExecutiveRels = Get-DocxPart -Path ($files | Where-Object Name -Match 'Executive').FullName -Part 'word/_rels/document.xml.rels'
            $script:Technical = Get-DocxPart -Path ($files | Where-Object Name -Match 'Technical').FullName -Part 'word/document.xml'
            $script:TechnicalRels = Get-DocxPart -Path ($files | Where-Object Name -Match 'Technical').FullName -Part 'word/_rels/document.xml.rels'
            $script:Implementation = Get-DocxPart -Path ($files | Where-Object Name -Match 'Implementation').FullName -Part 'word/document.xml'
            $script:ImplementationRels = Get-DocxPart -Path ($files | Where-Object Name -Match 'Implementation').FullName -Part 'word/_rels/document.xml.rels'
        }

        It 'gives the executive summary the score, the comparison and the projects' {
            $script:Executive | Should -Match 'Your Microsoft Secure Score is 50% '
            $script:Executive | Should -Match '\(30 of 60 points\)'
            $script:Executive | Should -Match 'similar size \(101 to 250 seats\) average 62\.5%\. You are 12\.5 points behind them'
            $script:Executive | Should -Match '2 of your 4 scored actions are still open\. Completing all of them is worth 30 points'
            $script:Executive | Should -Match 'Identity and sign-in \(Microsoft Entra ID\)'
            $script:Executive | Should -Match 'Require MFA for administrators'
        }

        It 'compares each category with similar-size organizations, also from a results file' {
            $script:Executive | Should -Match 'The widest gap to similar organizations is in Identity: you are at 33\.3%, they average 80%'

            $resultsPath = Join-Path $script:Folder 'FromFile.json'
            Get-FakeResult | ConvertTo-Json -Depth 5 -WarningAction SilentlyContinue | Set-Content -Path $resultsPath
            $file = @(Export-MtWordReport -Path $resultsPath -Audience Executive -OutputFolder (Join-Path $script:Folder 'from-file'))[0]

            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Match 'they average 80%'
        }

        It 'shows the trend when the run holds more than one day' {
            $script:Executive | Should -Match 'How the score has moved'
            $script:Executive | Should -Match '44 days earlier'
            $script:Executive | Should -Match 'Up 20 since then'
        }

        It 'keeps remediation steps and links out of the executive summary' {
            $script:Executive | Should -Not -Match 'Turn on FixMfa'
            # The only links are the sources of the "Why it matters" examples: none leads to a remediation page.
            $script:ExecutiveRels | Should -Not -Match 'example\.com'
            foreach ($target in [regex]::Matches($script:ExecutiveRels, 'Target="([^"]+)" TargetMode="External"')) {
                $target.Groups[1].Value | Should -Match '^https://(www\.microsoft\.com/security/blog|www\.cisa\.gov)/'
            }
        }

        It 'lists every scored action with a link in the technical list, without remediation steps' {
            foreach ($title in 'Require MFA for administrators', 'Block legacy authentication', 'Create Safe Links policies', 'Turn on Safe Attachments') {
                $script:Technical | Should -Match ([regex]::Escape($title))
            }
            $script:Technical | Should -Match 'State of FixMfa &amp; more'
            $script:Technical | Should -Not -Match 'Turn on FixMfa'
            $script:TechnicalRels | Should -Match 'https://example.com/action/FixMfa'
        }

        It 'gives the implementation plan the steps, the ratings and empty fields for the open actions only' {
            $script:Implementation | Should -Match 'Turn on FixMfa'
            $script:Implementation | Should -Match 'Users notice FixMfa'
            $script:Implementation | Should -Match 'Owner'
            $script:Implementation | Should -Match 'Target date'
            $script:Implementation | Should -Match '1 rated moderate'
            $script:Implementation | Should -Not -Match 'Turn on FixLegacy'
            $script:Implementation | Should -Match 'Already completed in this area \(1\)'
            $script:ImplementationRels | Should -Match 'learn\.microsoft\.com/entra/fundamentals/licensing'
        }

        It 'counts the actions that are not part of the score by product' {
            $script:Technical | Should -Match 'Microsoft publishes 1 further improvement actions'
            $script:Technical | Should -Match 'Microsoft Defender for Endpoint'
            $script:Executive | Should -Not -Match 'Microsoft Defender for Endpoint'
        }

        It 'never writes the tenant ID of a link into a document' {
            foreach ($part in $script:Technical, $script:TechnicalRels, $script:Implementation, $script:ImplementationRels, $script:Executive, $script:ExecutiveRels) {
                $part | Should -Not -Match $script:FakeTenantId
            }
            $script:ImplementationRels | Should -Match 'https://example.com/portal\?view=1'
        }
    }

    Context 'Branding' {
        It 'uses the tenant name of the results and no picture when nothing is given' {
            $file = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive)[0]

            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Match 'Prepared for Fixture Tenant'
            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Not -Match 'rIdCover'
        }

        It 'reads the name and the colour from the branding file' {
            $brandingPath = Join-Path $script:Folder 'branding.json'
            '{ "PreparedBy": "Fixture Consulting", "AccentColor": "aa0000" }' | Set-Content -Path $brandingPath

            $file = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive -BrandingFile $brandingPath)[0]

            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Match 'Prepared by Fixture Consulting for Fixture Tenant'
            (Get-DocxPart -Path $file.FullName -Part 'word/styles.xml') | Should -Match 'w:color w:val="AA0000"'
        }

        It 'lets a parameter win over the branding file' {
            $brandingPath = Join-Path $script:Folder 'branding.json'
            '{ "PreparedBy": "Fixture Consulting" }' | Set-Content -Path $brandingPath

            $file = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive -BrandingFile $brandingPath -PreparedBy 'Someone Else' -PreparedFor 'Other Org')[0]

            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Match 'Prepared by Someone Else for Other Org'
        }

        It 'puts a PNG cover picture named in the branding file into the document' {
            # A 1x1 PNG.
            $png = [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')
            [System.IO.File]::WriteAllBytes((Join-Path $script:Folder 'cover.png'), $png)
            $brandingPath = Join-Path $script:Folder 'branding.json'
            '{ "CoverImage": "cover.png" }' | Set-Content -Path $brandingPath

            $file = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive -BrandingFile $brandingPath)[0]

            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Match 'r:embed="rIdCover"'
            (Get-DocxPart -Path $file.FullName -Part 'word/_rels/document.xml.rels') | Should -Match 'Target="media/cover.png"'
        }
    }

    Context 'Why a project matters, in the executive summary' {
        It 'gives Microsoft''s threat labels and a sourced example in place of the action names' {
            $file = Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $links = Get-DocxPart -Path $file.FullName -Part 'word/_rels/document.xml.rels'

            $text | Should -Match '>Why it matters</w:t>'
            $text | Should -Not -Match 'Largest actions in this area'
            $text | Should -Match 'Microsoft lists these threats for the open actions: '
            $text | Should -Match 'Account Breach\.'
            $text | Should -Match 'Source: Microsoft, January 2024'
            $links | Should -Match 'midnight-blizzard-guidance-for-responders'
            $text | Should -Match 'They are not findings in this tenant'
            $text | Should -Not -Match 'Grouping by product area is this report'
        }

        It 'has a source address and a review date for every recorded note' {
            InModuleScope Maester {
                foreach ($product in 'Microsoft Defender for Office 365', 'Microsoft Entra ID', 'Exchange Online', 'Microsoft Purview', 'Microsoft Teams', 'SharePoint and OneDrive') {
                    $note = Get-MtSecureScoreRiskNote -Product $product
                    $note.Text | Should -Not -BeNullOrEmpty
                    $note.SourceUrl | Should -Match '^https://(www\.microsoft\.com|www\.cisa\.gov)/'
                    $note.Reviewed | Should -Match '^\d{4}-\d{2}-\d{2}$'
                }
                Get-MtSecureScoreRiskNote -Product 'Something else' | Should -BeNullOrEmpty
            }
        }
    }

    Context 'Maester findings' {
        It 'adds a fourth document when the run holds checks besides the Secure Score check' {
            $files = @(Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder)

            $files.Name | Should -Be @('Secure Score - Executive summary.docx', 'Secure Score - Technical action list.docx', 'Secure Score - Implementation plan.docx', 'Maester findings.docx')
        }

        It 'writes no findings document for a run of the Secure Score check alone' {
            $result = Get-FakeResult
            $result | Add-Member -NotePropertyName Tests -NotePropertyValue @((Get-FakeCheck -Id 'MT.1264.AdminMFAV2' -Title 'Secure Score row' -Suite 'Maester' -Severity 'High' -Result 'Failed' -ParentId 'MT.1264'), (Get-FakeCheck -Id 'MT.1099' -Title 'Not run' -Suite 'Maester' -Severity 'Low' -Result 'NotRun'))

            $files = @($result | Export-MtWordReport -OutputFolder $script:Folder)

            $files.Name | Should -Not -Contain 'Maester findings.docx'
            $files.Count | Should -Be 3
        }

        It 'lists failed checks and checks to investigate by benchmark, and only counts the rest' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'Device compliance policy exists'
            $text | Should -Match 'Recommendations are addressed'
            $text | Should -Match 'Between two and four global admins'
            $text | Should -Match 'CIS benchmarks'
            $text | Should -Match 'Contoso baseline'
            $text | Should -Not -Match 'A policy covers all apps'
            $text | Should -Not -Match 'Safe Links is enabled'
            $text | Should -Not -Match 'A check that did not run'
            # ORCA ran and has no finding: it is in the counts and has no section of its own.
            ([regex]::Matches($text, 'Office 365 Recommended Configuration Analyzer')).Count | Should -Be 1
        }

        It 'leaves the Secure Score rows to the Secure Score documents' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Not -Match 'Secure Score row'
        }

        It 'puts the highest severity first inside a benchmark' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $section = $text.Substring($text.LastIndexOf('>Maester</w:t>'))

            $section.IndexOf('Guests cannot enumerate') | Should -BeLessThan $section.IndexOf('Device compliance policy exists')
            $section.IndexOf('Device compliance policy exists') | Should -BeLessThan $section.IndexOf('Recommendations are addressed')
        }

        It 'writes result text as plain text, without tables, markup or the tenant ID' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $links = Get-DocxPart -Path $file.FullName -Part 'word/_rels/document.xml.rels'

            $text | Should -Match 'No policy requires device compliance\.'
            $text | Should -Not -Match 'Alpha'
            $text | Should -Match 'See the setting\.'
            $text | Should -Match 'Guests cannot enumerate &lt;groups&gt; &amp; users'
            "$text$links" | Should -Not -Match $script:FakeTenantId
            $links | Should -Match 'https://maester.dev/docs/tests/MT.1001'
            { [xml]$text } | Should -Not -Throw
        }

        It 'gives the executive summary a short section with the counts and the top failed checks' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'Maester findings'
            $text | Should -Match 'Guests cannot enumerate'
            $text | Should -Match '4 failed, 1 to investigate, 2 passed'
            $text.IndexOf('Maester findings') | Should -BeLessThan $text.IndexOf('About these numbers')
        }

        It 'leaves the executive summary as it was for a run without other checks' {
            $file = Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Not -Match 'Maester findings'
        }

        It 'writes the findings alone, with a warning, when the results hold no score' {
            $result = Get-FakeResultWithChecks
            $result.PSObject.Properties.Remove('MicrosoftScores')

            $files = @($result | Export-MtWordReport -OutputFolder $script:Folder -WarningVariable warnings -WarningAction SilentlyContinue)

            $files.Name | Should -Be @('Maester findings.docx')
            $warnings | Should -Match 'Secure Score documents are not written'
        }

        It 'writes the findings document in landscape' {
            $file = Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Match 'w:orient="landscape"'
        }
    }

    Context 'A check that matches a Secure Score action' {
        BeforeAll {
            # MT.1016 (failed) and MT.1003 (passed) each name a Secure Score action of the fixture.
            function Get-FakeResultWithLinks {
                $result = Get-FakeResultWithChecks
                $open = @($result.MicrosoftScores.SecureScore.Actions | Where-Object { $_.Status -ne 'Completed' })
                foreach ($check in $result.Tests) { $check | Add-Member -NotePropertyName Control -NotePropertyValue @() }
                ($result.Tests | Where-Object { $_.Id -eq 'MT.1016' }).Control = @("secure-score:$($open[0].Id)", 'nist-800-53-r5:AC-3')
                ($result.Tests | Where-Object { $_.Id -eq 'MT.1003' }).Control = @("secure-score:$($open[1].Id)")
                $result | Add-Member -NotePropertyName LinkedAction -NotePropertyValue $open[0].Title
                $result
            }
        }

        It 'does not list the check as a finding again and names it with its action at the end' {
            $result = Get-FakeResultWithLinks
            $file = $result | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            ([regex]::Matches($text, 'Guests cannot enumerate')).Count | Should -Be 1
            $text.IndexOf('Guests cannot enumerate') | Should -BeGreaterThan $text.IndexOf('Reported with a Secure Score action')
            $text | Should -Match ([regex]::Escape($result.LinkedAction))
            $text | Should -Match '1 of these findings tests a setting that Microsoft Secure Score also scores'
        }

        It 'keeps the check in the counts' {
            $file = Get-FakeResultWithLinks | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Match '4 failed, 1 to investigate, 2 passed'
        }

        It 'names the check and its result beside the action in the technical list and the implementation plan' {
            $files = @(Get-FakeResultWithLinks | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical, Implementation)
            $technical = Get-DocxPart -Path ($files | Where-Object Name -like '*Technical*').FullName -Part 'word/document.xml'
            $plan = Get-DocxPart -Path ($files | Where-Object Name -like '*Implementation*').FullName -Part 'word/document.xml'

            $technical | Should -Match 'Maester: MT\.1016 Failed'
            $technical | Should -Match 'Maester: MT\.1003 Passed'
            $plan | Should -Match '>Maester checks</w:t>'
            $plan | Should -Match 'MT\.1016 Failed'
        }

        It 'leaves the top failed checks of the executive summary to checks without an action' {
            $file = Get-FakeResultWithLinks | Export-MtWordReport -OutputFolder $script:Folder -Audience Executive
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Not -Match 'Guests cannot enumerate'
            $text | Should -Match 'Microsoft Secure Score also scores'
        }

        It 'changes nothing when no check names an action' {
            $files = @(Get-FakeResultWithChecks | Export-MtWordReport -OutputFolder $script:Folder)
            $all = ($files | ForEach-Object { Get-DocxPart -Path $_.FullName -Part 'word/document.xml' }) -join ''

            # The row label of the implementation plan, not the sentence "Maester checks the settings...".
            $all | Should -Not -Match '>Maester checks</w:t>'
            $all | Should -Not -Match 'Maester: '
            $all | Should -Not -Match 'Reported with a Secure Score action'
        }

        It 'lists the check as a finding when the results hold no score to report it with' {
            $result = Get-FakeResultWithLinks
            $result.PSObject.Properties.Remove('MicrosoftScores')
            $file = $result | Export-MtWordReport -OutputFolder $script:Folder -Audience Findings -WarningAction SilentlyContinue

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Not -Match 'Reported with a Secure Score action'
        }

        It 'reads the link only from a Control value with the Secure Score key, and skips checks that did not run' {
            InModuleScope Maester {
                $results = [pscustomobject]@{ Tests = @(
                        [pscustomobject]@{ Id = 'MT.1'; Title = 'One'; Result = 'Failed'; ParentId = ''; Control = @('secure-score:AdminMFAV2', 'cis-m365:1.1.1') },
                        [pscustomobject]@{ Id = 'MT.2'; Title = 'Two'; Result = 'Passed'; ParentId = ''; Control = @('secure-score:AdminMFAV2') },
                        [pscustomobject]@{ Id = 'MT.3'; Title = 'Three'; Result = 'NotRun'; ParentId = ''; Control = @('secure-score:AdminMFAV2') },
                        [pscustomobject]@{ Id = 'MT.4'; Title = 'Four'; Result = 'Failed'; ParentId = ''; Control = @('cisa-scuba:MS.AAD.3.1') },
                        [pscustomobject]@{ Id = 'MT.1264.AdminMFAV2'; Title = 'Row'; Result = 'Failed'; ParentId = 'MT.1264'; Control = @('secure-score:AdminMFAV2') }
                    ) }

                $match = Get-MtSecureScoreControlMatch -MaesterResults $results

                $match.Keys | Should -Be @('AdminMFAV2')
                $match['AdminMFAV2'].Id | Should -Be @('MT.1', 'MT.2')
                (Get-MtSecureScoreControlMatch -MaesterResults $null).Count | Should -Be 0
            }
        }
    }

    Context 'Changes since an earlier run' {
        BeforeAll {
            # The earlier run: one action had no points yet, one had more, Identity was lower, and two checks
            # had the opposite result.
            function Save-FakeEarlierRun {
                param([string] $TenantId = $script:FakeTenantId, [switch] $ScoreOnly)
                $earlier = if ($ScoreOnly) { Get-FakeResult } else { Get-FakeResultWithChecks }
                $earlier | Add-Member -NotePropertyName TenantId -NotePropertyValue $TenantId
                $earlier | Add-Member -NotePropertyName ExecutedAt -NotePropertyValue '2026-10-01T10:00:00Z' -Force
                $score = $earlier.MicrosoftScores.SecureScore
                $score.CurrentScore = 25; $score.Percentage = 41.67
                ($score.Actions | Where-Object Id -eq 'FixLinks').Score = 0
                ($score.Actions | Where-Object Id -eq 'FixLinks').Status = 'ToAddress'
                ($score.Actions | Where-Object Id -eq 'FixMfa').Score = 5
                ($score.Actions | Where-Object Id -eq 'FixMfa').Status = 'Partial'
                ($score.Categories | Where-Object Category -eq 'Identity').Percentage = 50
                if (-not $ScoreOnly) {
                    ($earlier.Tests | Where-Object Id -eq 'MT.1001').Result = 'Passed'
                    ($earlier.Tests | Where-Object Id -eq 'MT.1003').Result = 'Failed'
                }
                $path = Join-Path $script:Folder "earlier-$([guid]::NewGuid().ToString('N')).json"
                $earlier | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
                $path
            }
            function Get-FakeCurrentRun {
                $result = Get-FakeResultWithChecks
                $result | Add-Member -NotePropertyName TenantId -NotePropertyValue $script:FakeTenantId
                $result
            }
        }

        It 'tells two runs of the same day apart by their time' {
            $earlier = Get-FakeResult
            $earlier | Add-Member -NotePropertyName TenantId -NotePropertyValue $script:FakeTenantId
            $earlier | Add-Member -NotePropertyName ExecutedAt -NotePropertyValue '2026-11-03T08:36:57'
            $path = Join-Path $script:Folder "sameday-$([guid]::NewGuid().ToString('N')).json"
            # Written by hand so the time stays text, as in a results file read back from disk.
            $json = ($earlier | ConvertTo-Json -Depth 5)
            Set-Content -LiteralPath $path -Value $json
            $current = Get-FakeResult
            $current | Add-Member -NotePropertyName TenantId -NotePropertyValue $script:FakeTenantId
            $current | Add-Member -NotePropertyName ExecutedAt -NotePropertyValue '2026-11-03T08:44:10'
            $file = $current | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath $path
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'Changes since 2026-11-03 \d{2}:\d{2}'
            $text | Should -Not -Match 'compares the run of 2026-11-03 with the run of 2026-11-03\.'
        }

        It 'writes the documents without the comparison when the earlier file is not a results file' {
            $bad = Join-Path $script:Folder "bad-$([guid]::NewGuid().ToString('N')).json"
            Set-Content -LiteralPath $bad -Value 'not json {'
            $warnings = @()
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath $bad -WarningVariable warnings -WarningAction SilentlyContinue)

            $files.Count | Should -Be 1
            ($warnings -join ' ') | Should -Match 'could not be read as a results file'
            (Get-DocxPart -Path $files[0].FullName -Part 'word/document.xml') | Should -Not -Match 'Changes since'
        }

        It 'opens the technical action list with the score then and now' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Save-FakeEarlierRun)
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'Changes since 2026-10-01'
            $text | Should -Match 'was 41\.67% \(25 of 60 points\) and is now 50% \(30 of 60 points\): up 8\.33 percentage points'
            $text.IndexOf('Changes since 2026-10-01') | Should -BeLessThan $text.IndexOf('How to read this list')
        }

        It 'lists the actions that gained points and those that lost points' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Save-FakeEarlierRun)
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $changes = $text.Substring(0, $text.IndexOf('How to read this list'))

            $changes | Should -Match 'Actions that gained points: 1'
            $changes | Should -Match 'Actions that lost points: 1'
            $changes.IndexOf('Create Safe Links policies') | Should -BeLessThan $changes.IndexOf('Actions that lost points')
            $changes.IndexOf('Require MFA for administrators') | Should -BeGreaterThan $changes.IndexOf('Actions that lost points')
            $changes | Should -Match 'Improved, still open'
            $changes | Should -Match '>\+5<'
            $changes | Should -Match '>-5<'
            $changes | Should -Not -Match 'Block legacy authentication'
        }

        It 'shows each category then and now' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Save-FakeEarlierRun)
            $changes = (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') -replace 'How to read this list.*', ''

            $changes | Should -Match '>50%<'
            $changes | Should -Match '>33\.33%<'
            $changes | Should -Match '>-16\.67<'
        }

        It 'lists the checks that pass now and those that no longer pass, and leaves out the Secure Score rows' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Save-FakeEarlierRun)
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $changes = $text.Substring(0, $text.IndexOf('How to read this list'))

            $changes | Should -Match 'Pass now: 1'
            $changes | Should -Match 'No longer pass: 1'
            $changes | Should -Match '1 check that did not pass before passes now; 1 check that passed before does not pass now'
            $changes.IndexOf('A policy covers all apps') | Should -BeLessThan $changes.IndexOf('No longer pass')
            $changes.IndexOf('Device compliance policy exists') | Should -BeGreaterThan $changes.IndexOf('No longer pass')
            $changes | Should -Not -Match 'Secure Score row'
            # Skipped in both runs: not compared.
            $changes | Should -Not -Match 'Safe Links is enabled'
        }

        It 'says the checks are not compared when the earlier run ran only the Secure Score check' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Save-FakeEarlierRun -ScoreOnly)
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'The earlier run ran only the Secure Score check'
            $text | Should -Match 'Actions that gained points: 1'
        }

        It 'refuses an earlier run of another tenant and writes the list without the section' {
            $other = Save-FakeEarlierRun -TenantId '99999999-8888-7777-6666-555555555555'
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath $other -WarningVariable warnings -WarningAction SilentlyContinue

            $warnings | Should -Match 'different tenant'
            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Not -Match 'Changes since'
        }

        It 'warns and carries on when the earlier file is missing' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath (Join-Path $script:Folder 'no-such-file.json') -WarningVariable warnings -WarningAction SilentlyContinue

            $warnings | Should -Match 'was not found'
            $file.Name | Should -Be 'Secure Score - Technical action list.docx'
        }

        It 'changes only the technical action list' {
            $files = @(Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -PreviousPath (Save-FakeEarlierRun))
            foreach ($file in ($files | Where-Object Name -notlike '*Technical*')) {
                Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Not -Match 'Changes since'
            }
        }

        It 'writes a valid document without the section when no earlier run is named' {
            $file = Get-FakeCurrentRun | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Not -Match 'Changes since'
            { [xml]$text } | Should -Not -Throw
        }
    }

    Context 'Copilot readiness pack results' {
        BeforeAll {
            # The flat rows the Copilot readiness pack's run script writes to results.json, in a dated folder.
            function Save-FakeCopilotResult {
                param([object[]] $Rows)
                $folder = Join-Path $script:Folder "copilot-$([guid]::NewGuid().ToString('N'))/20261103-101500"
                New-Item -ItemType Directory -Path $folder -Force | Out-Null
                $row = { param($Id, $Title, $Area, $Severity, $Result, $Detail = '', $Tag = '', $Reason = '') [pscustomobject][ordered]@{ Id = $Id; Title = $Title; Area = $Area; Severity = $Severity; Result = $Result; ReasonCode = ''; ReasonDetail = $Reason; Detail = $Detail; Tag = $Tag } }
                if (-not $PSBoundParameters.ContainsKey('Rows')) {
                    $Rows = @(
                        (& $row 'MP.COPILOT.1001' 'Copilot licences are assigned' 'Licensing and prerequisites' 'Medium' 'Skipped' '' '' 'The tenant has no Copilot subscription.'),
                        (& $row 'MP.COPILOT.2003' 'Legacy authentication is blocked' 'Identity and access' 'High' 'Passed' 'A policy blocks it.'),
                        (& $row 'MP.COPILOT.2007' 'Administrators use PIM' 'Identity and access' 'High' 'Failed' 'Four administrators hold the role permanently.'),
                        (& $row 'MP.COPILOT.2001' 'MFA is required for <all> users & guests' 'Identity and access' 'Critical' 'Failed' "No policy requires **MFA**.`n`n| Policy | State |`n|---|---|`n| Alpha | off |`n`nSee [guidance](https://example.com/x?tid=$script:FakeTenantId)."),
                        (& $row 'MP.COPILOT.3001' 'Devices are on a supported channel' 'Device, app, and network readiness' 'Medium' 'Investigate' 'The export was not found.'),
                        (& $row 'MP.COPILOT.6005' 'Copilot Chat usage' 'Adoption and operating model' 'Info' 'Passed' '118 users.' 'Information; Evidence'),
                        (& $row 'MP.COPILOT.9001' 'Something else' 'A new area' 'Low' 'Passed' 'Fine.')
                    )
                }
                $path = Join-Path $folder 'results.json'
                ConvertTo-Json -InputObject @($Rows) -Depth 4 | Set-Content -LiteralPath $path
                $path
            }
        }

        It 'writes the Copilot readiness document next to the pack results when given alone' {
            $path = Save-FakeCopilotResult
            $files = @(Export-MtWordReport -CopilotResultsPath $path)

            $files.Name | Should -Be @('Copilot readiness.docx')
            $files[0].DirectoryName | Should -Be (Split-Path -Path $path -Parent)
        }

        It 'shows a test that could not run as not assessed, not as needing review' {
            $row = { param($Id, $Title, $Detail) [pscustomobject][ordered]@{ Id = $Id; Title = $Title; Area = 'Identity and access'; Severity = 'High'; Result = 'Investigate'; ReasonCode = ''; ReasonDetail = ''; Detail = $Detail; Tag = '' } }
            $rows = @(
                (& $row 'MP.COPILOT.2004' 'Risk policies are on' '**To verify: this test could not run** because Microsoft Graph is not connected.'),
                (& $row 'MP.COPILOT.2005' 'Guest access is reviewed' 'To look into. 12 guests have not signed in.')
            )
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows $rows) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'The assessment looked at 2 points: 0 need action, 1 need a person to review them, 0 meet the requirement and 1 could not be assessed'
            $text | Should -Match 'Microsoft Graph is not connected'
        }

        It 'shortens a folder path under a user profile, so the document does not name the PC it was run from' {
            $row = { param($Id, $Detail) [pscustomobject][ordered]@{ Id = $Id; Title = "Check $Id"; Area = 'Adoption and operating model'; Severity = 'Low'; Result = 'Investigate'; ReasonCode = ''; ReasonDetail = ''; Detail = $Detail; Tag = '' } }
            $rows = @(
                (& $row 'MP.COPILOT.6001' 'To verify: this test reads an export. The evidence folder does not exist: C:\Users\adele.vance\M365 Tools\runs\copilot\contoso\Evidence 1. Export it.'),
                (& $row 'MP.COPILOT.6002' 'Looked in /home/adele/runs/copilot/Evidence and in /Users/megan/Evidence; see https://learn.microsoft.com/Users/guide/page for the steps.')
            )
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows $rows) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Not -Match 'adele'
            $text | Should -Not -Match 'megan'
            $text | Should -Not -Match 'M365 Tools'
            $text | Should -Match 'does not exist: \.\.\.\\Evidence 1\. Export it'
            $text | Should -Match 'Looked in \.\.\./Evidence and in \.\.\./Evidence'
            $text | Should -Match 'https://learn\.microsoft\.com/Users/guide/page'
        }

        It 'ends with an action plan that leaves out gaps in the assessment, and an appendix of every point' {
            $row = { param($Id, $Title, $Severity, $Result, $Detail, $Tag, $Advice) [pscustomobject][ordered]@{ Id = $Id; Title = $Title; Area = 'Data security and governance'; Severity = $Severity; Result = $Result; ReasonCode = ''; ReasonDetail = ''; Detail = $Detail; Tag = $Tag; Recommendation = $Advice; Links = '' } }
            $rows = @(
                (& $row 'MP.COPILOT.4015' 'A DLP policy covers Copilot' 'Medium' 'Failed' 'No policy was found.' '' 'Create a DLP policy for the Copilot location.'),
                (& $row 'MP.COPILOT.4021' 'The audit log is on' 'High' 'Failed' 'Audit is off.' '' 'Turn on auditing.'),
                (& $row 'MP.COPILOT.5001' 'Someone holds the AI Administrator role' 'Low' 'Investigate' 'No one holds an active assignment.' '' 'Assign the role to a named person.'),
                (& $row 'MP.COPILOT.4011' 'Labels are reviewed by the owner' 'Low' 'Investigate' 'To verify by hand. Ask the owner.' 'Manual' 'Review the label taxonomy.'),
                (& $row 'MP.COPILOT.4001' 'Sites shared with everyone' 'High' 'Investigate' 'To verify: this test reads the site permissions report and did not find it.' 'Evidence' 'Export the report first.'),
                (& $row 'MP.COPILOT.1001' 'Copilot licences are assigned' 'Medium' 'Investigate' 'To verify: nothing to assess yet, no Microsoft 365 Copilot licence.' '' 'Buy and assign licences first.'),
                (& $row 'MP.COPILOT.4013' 'Restricted Content Discovery' 'Low' 'Investigate' 'To verify: this test could not run. Not connected to SharePoint Online.' '' 'Connect SharePoint first.'),
                (& $row 'MP.COPILOT.4012' 'Sensitivity labels are published' 'Medium' 'Passed' 'Well done.' '' 'Nothing.')
            )
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows $rows) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $plan = $text.Substring($text.IndexOf('>Action plan<'), $text.IndexOf('>Appendix: every point checked<') - $text.IndexOf('>Action plan<'))
            $appendix = $text.Substring($text.IndexOf('>Appendix: every point checked<'), $text.IndexOf('>About this assessment<') - $text.IndexOf('>Appendix: every point checked<'))

            # To do: the failed rows, highest severity first. To review: what a person has to look at.
            $plan.IndexOf('The audit log is on') | Should -BeLessThan $plan.IndexOf('A DLP policy covers Copilot')
            $plan.IndexOf('>To do<') | Should -BeLessThan $plan.IndexOf('>To review<')
            $plan.IndexOf('>To review<') | Should -BeLessThan $plan.IndexOf('Someone holds the AI Administrator role')
            $plan | Should -Match 'Turn on auditing\.'
            $plan | Should -Match 'Labels are reviewed by the owner'
            # Gaps in the assessment are not actions.
            $plan | Should -Not -Match 'Sites shared with everyone'
            $plan | Should -Not -Match 'Copilot licences are assigned'
            $plan | Should -Not -Match 'Restricted Content Discovery'
            $plan | Should -Not -Match 'Sensitivity labels are published'

            foreach ($id in 'MP.COPILOT.1001', 'MP.COPILOT.4001', 'MP.COPILOT.4011', 'MP.COPILOT.4012', 'MP.COPILOT.4013', 'MP.COPILOT.4015', 'MP.COPILOT.4021', 'MP.COPILOT.5001') { $appendix | Should -Match ([regex]::Escape($id)) }
            $appendix | Should -Match '>By hand<'
            $appendix | Should -Match '>From an export<'
            $appendix | Should -Match '>Automatic<'
        }

        It 'prints the remediation steps of the Maester test a row points to, in the action plan' {
            $row = { param($Id, $Title, $Advice) [pscustomobject][ordered]@{ Id = $Id; Title = $Title; Area = 'Data security and governance'; Severity = 'High'; Result = 'Failed'; ReasonCode = ''; ReasonDetail = ''; Detail = 'Something was found.'; Tag = ''; Recommendation = $Advice; Links = '' } }
            $rows = @(
                (& $row 'MP.COPILOT.4021' 'The unified audit log is on' "Turn on auditing in the Microsoft Purview portal. See the remediation steps of Maester's test MT.1172."),
                (& $row 'MP.COPILOT.4099' 'A made-up point' "Do the thing. See the remediation steps of Maester's test MT.0000."),
                (& $row 'MP.COPILOT.4098' 'Another made-up point' 'Do the other thing.')
            )
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows $rows) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $plan = $text.Substring($text.IndexOf('>Action plan<'), $text.IndexOf('>Appendix: every point checked<') - $text.IndexOf('>Action plan<'))

            # MT.1172's guide ships with the module: its steps are printed, and the pointer to them is gone.
            $plan | Should -Match 'Turn on auditing in the Microsoft Purview portal\.'
            $plan | Should -Match 'Steps, from Maester&apos;s test MT\.1172:|Steps, from Maester''s test MT\.1172:'
            $plan | Should -Match 'Set-AdminAuditLogConfig -UnifiedAuditLogIngestionEnabled'
            $plan | Should -Not -Match 'See the remediation steps of Maester.{1,6}s test MT\.1172'
            # A test with no guide keeps the pack's own sentence.
            $plan | Should -Match 'See the remediation steps of Maester.{1,6}s test MT\.0000'
            $plan | Should -Match 'Do the other thing\.'
        }

        It 'adds a recommendation column when the pack rows carry one, and none for a point that passed' {
            $row = { param($Id, $Title, $Result, $Advice) [pscustomobject][ordered]@{ Id = $Id; Title = $Title; Area = 'Identity and access'; Severity = 'High'; Result = $Result; ReasonCode = ''; ReasonDetail = ''; Detail = 'Something was found.'; Tag = ''; Recommendation = $Advice; Links = '- [Guidance](https://example.com/guide)' } }
            $rows = @(
                (& $row 'MP.COPILOT.2001' 'MFA is required' 'Failed' "1. Open **Conditional Access**.`n2. Create a policy, see [the guide](https://example.com/guide)."),
                (& $row 'MP.COPILOT.2003' 'Legacy authentication is blocked' 'Passed' 'Block legacy authentication with a policy.')
            )
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows $rows) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match '>Recommendation</w:t>'
            $text | Should -Match 'Open Conditional Access\. 2\. Create a policy, see the guide\.'
            $text | Should -Not -Match 'Block legacy authentication with a policy'
            $text | Should -Not -Match 'example\.com/guide'
        }

        It 'keeps the three-column table for pack results without recommendations' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder
            (Get-DocxPart -Path $file.FullName -Part 'word/document.xml') | Should -Not -Match '>Recommendation</w:t>'
        }

        It 'uses plain status words and puts what needs action first inside an area' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            # The area sections end where the action plan starts; the area's own heading is the last mention before it.
            $areas = $text.Substring(0, $text.IndexOf('>Action plan<'))
            $identity = $areas.Substring($areas.LastIndexOf('>Identity and access</w:t>'))

            $text | Should -Match 'Action needed'
            $text | Should -Match 'Needs review'
            $text | Should -Match 'Meets requirement'
            $text | Should -Match 'Not assessed'
            $text | Should -Match 'For information'
            $identity.IndexOf('MFA is required') | Should -BeLessThan $identity.IndexOf('Administrators use PIM')
            $identity.IndexOf('Administrators use PIM') | Should -BeLessThan $identity.IndexOf('Legacy authentication is blocked')
        }

        It 'counts the rows and takes the run date from the folder name' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'looked at 7 points: 2 need action, 1 need a person to review them, 2 meet the requirement and 1 could not be assessed'
            $text | Should -Match 'Assessment run of 2026-11-03'
        }

        It 'lists the pack areas in the pack order and any other area after them' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $position = { param($name) $text.LastIndexOf(">$name</w:t>") }

            (& $position 'Licensing and prerequisites') | Should -BeLessThan (& $position 'Identity and access')
            (& $position 'Identity and access') | Should -BeLessThan (& $position 'Device, app, and network readiness')
            (& $position 'Adoption and operating model') | Should -BeLessThan (& $position 'A new area')
        }

        It 'shows the reason when a row was skipped, and plain text without tables, markup or link addresses' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'

            $text | Should -Match 'The tenant has no Copilot subscription\.'
            $text | Should -Match 'No policy requires MFA\.'
            $text | Should -Match 'See guidance\.'
            $text | Should -Not -Match 'Alpha'
            $text | Should -Not -Match $script:FakeTenantId
            $text | Should -Match 'MFA is required for &lt;all&gt; users &amp; guests'
            { [xml]$text } | Should -Not -Throw
        }

        It 'puts the names on the cover' {
            $file = Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult) -OutputFolder $script:Folder -PreparedBy 'Contoso Consulting' -PreparedFor 'Fabrikam'

            Get-DocxPart -Path $file.FullName -Part 'word/document.xml' | Should -Match 'Prepared by Contoso Consulting for Fabrikam'
        }

        It 'writes it beside the Maester documents when both results are given' {
            $files = @(Get-FakeResult | Export-MtWordReport -OutputFolder $script:Folder -CopilotResultsPath (Save-FakeCopilotResult))

            $files.Name | Should -Contain 'Copilot readiness.docx'
            $files.Name | Should -Contain 'Secure Score - Executive summary.docx'
            $files.Count | Should -Be 4
        }

        It 'warns and writes nothing for a results file without rows' {
            $files = @(Export-MtWordReport -CopilotResultsPath (Save-FakeCopilotResult -Rows @()) -OutputFolder $script:Folder -WarningVariable warnings -WarningAction SilentlyContinue)

            $files.Count | Should -Be 0
            $warnings | Should -Match 'holds no result rows'
        }

        It 'fails clearly when the file is missing or nothing is given' {
            { Export-MtWordReport -CopilotResultsPath (Join-Path $script:Folder 'none.json') } | Should -Throw '*was not found*'
            { Export-MtWordReport } | Should -Throw '*-CopilotResultsPath*'
        }
    }

    Context 'Checks that could not read their setting' {
        BeforeAll {
            function Get-FakeResultWithErrors {
                $result = Get-FakeResultWithChecks
                $denied = Get-FakeCheck -Id 'MT.1096' -Title 'Multi Admin Approval is configured' -Suite 'Maester' -Severity 'Medium' -Result 'Error' -Found 'Error. An error occurred while running the test.'
                $denied | Add-Member -NotePropertyName ReasonDetail -NotePropertyValue 'Response status code does not indicate success: Forbidden (Forbidden).'
                $noCommand = Get-FakeCheck -Id 'CISA.MS.EXO.17.3' -Title 'Audit logs are kept long enough' -Suite 'CISA' -Severity 'Medium' -Result 'Error'
                $noCommand | Add-Member -NotePropertyName ReasonDetail -NotePropertyValue "The term 'Get-Thing' is not recognized as a name of a cmdlet, function, script file, or executable program."
                $other = Get-FakeCheck -Id 'MT.1097' -Title 'Something else' -Suite 'Maester' -Severity 'Low' -Result 'Error'
                $other | Add-Member -NotePropertyName ReasonDetail -NotePropertyValue 'Cannot index into a null array.'
                $result.Tests = @($result.Tests) + $denied + $noCommand + $other
                $result | Add-Member -NotePropertyName TenantId -NotePropertyValue $script:FakeTenantId
                $result
            }
            # The earlier run was made by an account that could read the setting: the check passed there.
            function Save-FakeErrorEarlierRun {
                $earlier = Get-FakeResultWithErrors
                $earlier | Add-Member -NotePropertyName ExecutedAt -NotePropertyValue '2026-10-01T10:00:00Z' -Force
                ($earlier.Tests | Where-Object Id -eq 'MT.1096').Result = 'Passed'
                $path = Join-Path $script:Folder "earlier-$([guid]::NewGuid().ToString('N')).json"
                $earlier | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path
                $path
            }
        }

        It 'lists a pack check that reported it could not run as not assessed, with the pack''s own reason' {
            $pack = [pscustomobject]@{ Id = 'contoso.readiness'; Name = 'Contoso readiness pack' }
            $result = Get-FakeResultWithChecks
            $result.Tests = @($result.Tests) + @(
                (Get-FakeCheck -Id 'MP.CNT.1' -Title 'Sites shared with everyone' -Suite 'CNT.Readiness' -Severity 'High' -Result 'Investigate' -Found '**To verify: this test could not run.** Not connected to SharePoint Online.' -Package $pack),
                (Get-FakeCheck -Id 'MP.CNT.2' -Title 'Site backup task is enabled' -Suite 'CNT.Readiness' -Severity 'High' -Result 'Investigate' -Found "This test could not run, so it says nothing about the site yet. No results file at 'C:\Users\adele\runs\results.json'." -Package $pack),
                (Get-FakeCheck -Id 'MP.CNT.3' -Title 'Guests are reviewed' -Suite 'CNT.Readiness' -Severity 'Low' -Result 'Investigate' -Found 'To look into. 12 guests have not signed in.' -Package $pack)
            )
            $files = $result | Export-MtWordReport -OutputFolder $script:Folder
            $text = Get-DocxPart -Path ($files | Where-Object Name -Match 'findings').FullName -Part 'word/document.xml'
            $list = $text.Substring($text.LastIndexOf('>Not assessed<'))
            $before = $text.Substring(0, $text.LastIndexOf('>Not assessed<'))

            $list | Should -Match 'Sites shared with everyone'
            $list | Should -Match 'Not connected to SharePoint Online'
            $list | Should -Match 'Site backup task is enabled'
            $list | Should -Not -Match 'adele'
            # What a person has to judge stays a finding.
            $before | Should -Match 'Guests are reviewed'
            $list | Should -Not -Match 'Guests are reviewed'
            $text | Should -Match '2 could not be assessed and are listed under'
        }

        It 'lists them as not assessed with the reason, not as findings' {
            $files = Get-FakeResultWithErrors | Export-MtWordReport -OutputFolder $script:Folder
            $text = Get-DocxPart -Path ($files | Where-Object Name -Match 'findings').FullName -Part 'word/document.xml'
            $list = $text.Substring($text.LastIndexOf('>Not assessed<'))
            $before = $text.Substring(0, $text.LastIndexOf('>Not assessed<'))

            $text | Should -Match '3 could not be assessed and are listed under'
            $list | Should -Match 'Multi Admin Approval is configured'
            $list | Should -Match 'The sign-in account is not allowed to read this setting'
            $list | Should -Match 'A command this check needs was not available in this session'
            $list | Should -Match 'The check stopped with an error before it could read the setting'
            $before | Should -Not -Match 'Multi Admin Approval is configured'
            $text | Should -Not -Match '>Error<'
            $text | Should -Not -Match 'Cannot index into a null array'
        }

        It 'leaves a check that could not be assessed out of the comparison' {
            $earlierPath = Save-FakeErrorEarlierRun
            $file = Get-FakeResultWithErrors | Export-MtWordReport -OutputFolder $script:Folder -Audience Technical -PreviousPath $earlierPath
            $text = Get-DocxPart -Path $file.FullName -Part 'word/document.xml'
            $changes = $text.Substring(0, $text.IndexOf('How to read this list'))

            $changes | Should -Match 'No longer pass: 0'
            $changes | Should -Not -Match 'Multi Admin Approval is configured'
            $changes | Should -Match 'skipped or could not be assessed in either run is not compared'
        }
    }

    Context 'Actions scored in fractions of a point' {
        It 'adds up the open points without rounding each action to a whole number' {
            $result = Get-FakeResult
            ($result.MicrosoftScores.SecureScore.Actions | Where-Object Id -eq 'FixLinks').Score = 5.38
            ($result.MicrosoftScores.SecureScore.Actions | Where-Object Id -eq 'FixMfa').Score = 0.15

            $files = $result | Export-MtWordReport -OutputFolder $script:Folder
            $executive = Get-DocxPart -Path ($files | Where-Object Name -Match 'Executive').FullName -Part 'word/document.xml'

            $executive | Should -Match 'Completing all of them is worth 29\.47 points'
        }
    }

    Context 'Results without a usable score' {
        It 'says how to turn the score on when the results hold none' {
            { [pscustomobject]@{ TenantName = 'Fixture Tenant' } | Export-MtWordReport -OutputFolder $script:Folder } | Should -Throw '*MicrosoftScores*SecureScore*'
        }

        It 'gives the reason when the score could not be read' {
            $result = [pscustomobject]@{ MicrosoftScores = [pscustomobject]@{ SecureScore = [pscustomobject]@{ Status = 'NotAuthorized'; Reason = 'Forbidden' } } }

            { $result | Export-MtWordReport -OutputFolder $script:Folder } | Should -Throw '*NotAuthorized*Forbidden*'
        }

        It 'fails clearly when the results file does not exist' {
            { Export-MtWordReport -Path (Join-Path $script:Folder 'missing.json') } | Should -Throw '*was not found*'
        }
    }

    Context 'Helpers' {
        It 'removes the tenant ID from a link and keeps the other parameters' {
            $relationships = [System.Collections.Generic.List[string]]::new()

            Get-MtWordLink -Url "https://example.com/a?tid=$($script:FakeTenantId)&b=2" -Text 'Open' -Relationship $relationships | Should -Match 'w:hyperlink'

            $relationships[0] | Should -Match 'Target="https://example.com/a\?b=2"'
        }

        It 'returns plain text for an address that is not http or https' {
            $relationships = [System.Collections.Generic.List[string]]::new()

            Get-MtWordLink -Url 'javascript:alert(1)' -Text 'Open' -Relationship $relationships | Should -Not -Match 'w:hyperlink'

            $relationships.Count | Should -Be 0
        }

        It 'turns list items into bullets and escapes the text' {
            $relationships = [System.Collections.Generic.List[string]]::new()

            $xml = ConvertFrom-MtWordHtml -Html '<ol><li>One &amp; two</li><li>Three</li></ol>' -Relationship $relationships

            ([regex]::Matches($xml, '<w:p>')).Count | Should -Be 2
            $xml | Should -Match 'One &amp; two'
            $xml | Should -Match ([string][char]0x2022)
        }

        It 'returns nothing for empty HTML' {
            ConvertFrom-MtWordHtml -Html '' -Relationship ([System.Collections.Generic.List[string]]::new()) | Should -BeNullOrEmpty
        }

        It 'names the product area of a known service and keeps an unknown one under its own name' {
            (Get-MtSecureScoreProductArea -Service 'MDO').Area | Should -Be 'Email protection (Defender for Office 365)'
            (Get-MtSecureScoreProductArea -Service 'MDA_Example').Product | Should -Be 'Microsoft Defender for Cloud Apps'
            (Get-MtSecureScoreProductArea -Service 'SomethingNew').Area | Should -Be 'Other (SomethingNew)'
        }

        It 'reads the size of a PNG and reports an unknown format as zero' {
            $png = [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')

            (Get-MtWordImageSize -Bytes $png).Width | Should -Be 1
            (Get-MtWordImageSize -Bytes ([byte[]](1, 2, 3))).Width | Should -Be 0
        }
    }
}
