function Get-MtWordCover {
    <#
    .SYNOPSIS
        Builds the cover page of a Word report.

    .DESCRIPTION
        Returns the WordprocessingML for a cover: the cover picture when there is one, the title, the
        subtitle, the "Prepared by ... for ..." line, one gray note line, and a page break. Every report
        document starts with this, so all of them have the same cover.

        The picture itself is added to the package by Export-MtWordDocument (-CoverImage); the cover only
        refers to it.

    .PARAMETER Title
        The title of the document.

    .PARAMETER Subtitle
        The line under the title.

    .PARAMETER PreparedBy
        Who prepared the report.

    .PARAMETER PreparedFor
        The organization the report is for.

    .PARAMETER Note
        A gray line under the names, for example the date of the data. Left out when empty.

    .PARAMETER CoverImageSize
        Width and Height in pixels of the cover picture, from Get-MtWordImageSize or Get-MtWordBranding.
        Leave out for a cover without a picture.

    .PARAMETER CoverImageWidthInches
        The width the cover picture is shown at.

    .EXAMPLE
        Get-MtWordCover -Title 'Microsoft Secure Score' -Subtitle 'Executive summary' -PreparedFor 'Fabrikam'

        Returns a cover without a picture.

    .OUTPUTS
        System.String
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [string] $Title,

        [string] $Subtitle = '',

        [string] $PreparedBy = '',

        [string] $PreparedFor = '',

        [string] $Note = '',

        [object] $CoverImageSize,

        [double] $CoverImageWidthInches = 6.5
    )

    $xml = [System.Text.StringBuilder]::new()
    if ($CoverImageSize -and $CoverImageSize.Width -gt 0 -and $CoverImageSize.Height -gt 0) {
        $cx = [long]($CoverImageWidthInches * 914400)
        $cy = [long]($cx * $CoverImageSize.Height / $CoverImageSize.Width)
        $a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        $pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
        [void]$xml.Append("<w:p><w:pPr><w:spacing w:after=`"300`"/><w:jc w:val=`"center`"/></w:pPr><w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"$cx`" cy=`"$cy`"/><wp:docPr id=`"1`" name=`"Cover picture`" descr=`"Cover picture`"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=`"$a`" noChangeAspect=`"1`"/></wp:cNvGraphicFramePr><a:graphic xmlns:a=`"$a`"><a:graphicData uri=`"$pic`"><pic:pic xmlns:pic=`"$pic`"><pic:nvPicPr><pic:cNvPr id=`"1`" name=`"cover`"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=`"rIdCover`"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>")
    }
    [void]$xml.Append((Get-MtWordParagraph -Text $Title -Style Title))
    if ($Subtitle) { [void]$xml.Append((Get-MtWordParagraph -Text $Subtitle -Style Subtitle)) }
    $prepared = if ($PreparedBy -and $PreparedFor) { "Prepared by $PreparedBy for $PreparedFor" } elseif ($PreparedBy) { "Prepared by $PreparedBy" } elseif ($PreparedFor) { "Prepared for $PreparedFor" } else { '' }
    if ($prepared) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $prepared -Size 24))) }
    if ($Note) { [void]$xml.Append((Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Note -Size 22 -Color '595959'))) }
    [void]$xml.Append((Get-MtWordParagraph -PageBreak))
    $xml.ToString()
}
