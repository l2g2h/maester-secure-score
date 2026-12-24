function Get-MtWordBranding {
    <#
    .SYNOPSIS
        Reads the branding of a Word report: the name, the accent color and the cover picture.

    .DESCRIPTION
        The branding comes from a branding file, from the parameters, or both; a parameter wins over the
        file. With neither, the result has no name, the default color and no picture. The branding file is
        JSON:

            {
              "PreparedBy": "Contoso Consulting",
              "CoverImage": "cover.png",
              "CoverImageWidthInches": 6.5,
              "AccentColor": "1F3864"
            }

        A relative CoverImage is read from the folder of the branding file. A color that is not six
        hexadecimal digits falls back to 1F3864. A width outside 0 to 9 inches falls back to 6.5. A picture
        that is not a PNG or JPEG is left out with a warning.

    .PARAMETER BrandingFile
        A JSON file with PreparedBy, CoverImage, CoverImageWidthInches and AccentColor.

    .PARAMETER PreparedBy
        Who prepared the report. Overrides the branding file.

    .PARAMETER CoverImage
        A PNG or JPEG picture for the cover. Overrides the branding file.

    .PARAMETER AccentColor
        Color of the title and the headings as six hexadecimal digits. Overrides the branding file.

    .EXAMPLE
        $branding = Get-MtWordBranding -BrandingFile ~/maester-branding.json

        Reads the name, the color and the cover picture from the file.

    .OUTPUTS
        PSCustomObject with PreparedBy, AccentColor, CoverImageBytes, CoverImageSize (Width, Height and
        Extension, or nothing) and CoverImageWidthInches.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [string] $BrandingFile,

        [string] $PreparedBy,

        [string] $CoverImage,

        [string] $AccentColor
    )

    $read = {
        param($Object, [string] $Name)
        if ($null -ne $Object -and $Object.PSObject.Properties[$Name]) { $Object.$Name } else { $null }
    }

    # The file first, then the parameters over it.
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

    [pscustomobject]@{
        PreparedBy            = $PreparedBy
        AccentColor           = $AccentColor
        CoverImageBytes       = $imageBytes
        CoverImageSize        = $imageSize
        CoverImageWidthInches = $imageWidth
    }
}
