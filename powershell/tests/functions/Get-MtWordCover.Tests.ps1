Describe 'Get-MtWordCover and Get-MtWordBranding' {
    BeforeAll {
        Import-Module $PSScriptRoot/../../Maester.psd1 -Force
        . "$PSScriptRoot/../helpers/Use-MtModuleFunction.ps1"
        Use-MtModuleFunction -Name Get-MtWordCover, Get-MtWordBranding

        # A 2 x 1 pixel PNG, made up for the test.
        $script:CoverPng = [Convert]::FromBase64String('iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEklEQVR4nGP4z8DwHwQZYAwAR8oH+Rr8ghgAAAAASUVORK5CYII=')
    }

    Context 'Get-MtWordCover' {
        It 'writes the title, the subtitle, both names, the note and a page break' {
            $cover = Get-MtWordCover -Title 'Contoso report' -Subtitle 'Executive summary' -PreparedBy 'Contoso Consulting' -PreparedFor 'Fabrikam' -Note 'Data as of 2026-11-03'
            $cover | Should -Match 'Contoso report'
            $cover | Should -Match 'Executive summary'
            $cover | Should -Match 'Prepared by Contoso Consulting for Fabrikam'
            $cover | Should -Match 'Data as of 2026-11-03'
            $cover | Should -Match '<w:br w:type="page"/>'
            $cover | Should -Not -Match '<w:drawing>'
        }

        It 'leaves out the names and the note when there are none' {
            $cover = Get-MtWordCover -Title 'Contoso report'
            $cover | Should -Not -Match 'Prepared'
            ([regex]::Matches($cover, '<w:p>|<w:p ')).Count | Should -Be 2
        }

        It 'names only the side that was given' {
            Get-MtWordCover -Title 'T' -PreparedFor 'Fabrikam' | Should -Match 'Prepared for Fabrikam'
            Get-MtWordCover -Title 'T' -PreparedBy 'Contoso Consulting' | Should -Match 'Prepared by Contoso Consulting<'
        }

        It 'places the picture at the asked width and keeps its proportions' {
            $cover = Get-MtWordCover -Title 'T' -CoverImageSize ([pscustomobject]@{ Width = 200; Height = 100; Extension = 'png' }) -CoverImageWidthInches 5
            $cover | Should -Match '<wp:extent cx="4572000" cy="2286000"/>'
            $cover | Should -Match 'r:embed="rIdCover"'
        }
    }

    Context 'Get-MtWordBranding' {
        BeforeAll {
            $script:BrandFolder = Join-Path -Path $TestDrive -ChildPath 'brand'
            $null = New-Item -Path $script:BrandFolder -ItemType Directory -Force
            [System.IO.File]::WriteAllBytes((Join-Path $script:BrandFolder 'cover.png'), $script:CoverPng)
            $script:BrandFile = Join-Path -Path $script:BrandFolder -ChildPath 'branding.json'
            Set-Content -LiteralPath $script:BrandFile -Value '{ "PreparedBy": "Contoso Consulting", "CoverImage": "cover.png", "CoverImageWidthInches": 5, "AccentColor": "AA0000" }'
        }

        It 'gives the defaults when nothing is given' {
            $brand = Get-MtWordBranding
            $brand.PreparedBy | Should -BeNullOrEmpty
            $brand.AccentColor | Should -Be '1F3864'
            $brand.CoverImageBytes | Should -BeNullOrEmpty
            $brand.CoverImageSize | Should -BeNullOrEmpty
            $brand.CoverImageWidthInches | Should -Be 6.5
        }

        It 'reads the name, the color, the width and the picture beside the file' {
            $brand = Get-MtWordBranding -BrandingFile $script:BrandFile
            $brand.PreparedBy | Should -Be 'Contoso Consulting'
            $brand.AccentColor | Should -Be 'AA0000'
            $brand.CoverImageWidthInches | Should -Be 5
            $brand.CoverImageSize.Width | Should -Be 2
            $brand.CoverImageSize.Height | Should -Be 1
            $brand.CoverImageBytes.Length | Should -Be $script:CoverPng.Length
        }

        It 'lets a parameter win over the file' {
            $brand = Get-MtWordBranding -BrandingFile $script:BrandFile -PreparedBy 'Fabrikam Partners' -AccentColor '00AA00'
            $brand.PreparedBy | Should -Be 'Fabrikam Partners'
            $brand.AccentColor | Should -Be '00AA00'
        }

        It 'falls back to the default color for a value that is not six hexadecimal digits' {
            (Get-MtWordBranding -AccentColor 'blue').AccentColor | Should -Be '1F3864'
        }

        It 'stops when the branding file or the picture is missing' {
            { Get-MtWordBranding -BrandingFile (Join-Path $TestDrive 'none.json') } | Should -Throw '*branding file was not found*'
            { Get-MtWordBranding -CoverImage (Join-Path $TestDrive 'none.png') } | Should -Throw '*cover picture was not found*'
        }

        It 'leaves out a picture that is not a PNG or JPEG' {
            $notPicture = Join-Path -Path $TestDrive -ChildPath 'note.txt'
            Set-Content -LiteralPath $notPicture -Value 'not a picture'
            $brand = Get-MtWordBranding -CoverImage $notPicture 3>$null
            $brand.CoverImageBytes | Should -BeNullOrEmpty
            $brand.CoverImageSize | Should -BeNullOrEmpty
        }
    }
}
