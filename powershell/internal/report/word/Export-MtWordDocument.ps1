function Export-MtWordDocument {
    <#
    .SYNOPSIS
        Writes a Word document (.docx) from WordprocessingML that is already built.

    .DESCRIPTION
        A .docx file is a ZIP package of XML parts. This writes those parts directly, so no installation of
        Word is needed and it works on Windows, Linux and macOS. The document gets the report's styles, a
        footer with the page number and, when an image is given, the image part the cover page refers to as
        rIdCover.

        An existing file at the path is replaced.

    .PARAMETER Path
        The file to write.

    .PARAMETER Body
        The content of the document body: paragraphs and tables.

    .PARAMETER Relationship
        The relationship elements of the hyperlinks in the body, as Get-MtWordLink collected them.

    .PARAMETER CoverImage
        The content of the cover picture, PNG or JPEG. Leave empty for a document without a picture.

    .PARAMETER CoverImageExtension
        png or jpeg, as Get-MtWordImageSize reports it.

    .PARAMETER AccentColor
        Colour of the title and the headings as six hexadecimal digits.

    .PARAMETER FooterText
        Text shown in the footer of every page, before the page number.

    .PARAMETER Landscape
        Writes the pages in landscape.

    .EXAMPLE
        Export-MtWordDocument -Path ./report.docx -Body (Get-MtWordParagraph -Text 'Hello') -Relationship $relationships

        Writes a document with one paragraph.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [string] $Path,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string] $Body,

        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship = [System.Collections.Generic.List[string]]::new(),

        [byte[]] $CoverImage,

        [ValidateSet('', 'png', 'jpeg')]
        [string] $CoverImageExtension = '',

        [string] $AccentColor = '1F3864',

        [string] $FooterText = '',

        [switch] $Landscape
    )

    if ($AccentColor -notmatch '^[0-9A-Fa-f]{6}$') { $AccentColor = '1F3864' }
    $accent = $AccentColor.ToUpperInvariant()
    $hasImage = $CoverImage -and $CoverImage.Length -gt 0 -and $CoverImageExtension

    $w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    $declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

    $pageSize = if ($Landscape) { '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' } else { '<w:pgSz w:w="12240" w:h="15840"/>' }
    $section = "<w:sectPr><w:footerReference w:type=`"default`" r:id=`"rIdFooter`"/>$pageSize<w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"720`" w:footer=`"720`" w:gutter=`"0`"/></w:sectPr>"
    $document = "$declaration<w:document xmlns:w=`"$w`" xmlns:r=`"$r`" xmlns:wp=`"$wp`"><w:body>$Body$section</w:body></w:document>"

    $footerRun = '<w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/><w:color w:val="7F7F7F"/></w:rPr>'
    $footerLabel = if ($FooterText) { "$FooterText   |   Page " } else { 'Page ' }
    $footer = "$declaration<w:ftr xmlns:w=`"$w`" xmlns:r=`"$r`"><w:p><w:pPr><w:jc w:val=`"center`"/></w:pPr><w:r>$footerRun<w:t xml:space=`"preserve`">$(ConvertTo-MtWordText $footerLabel)</w:t></w:r><w:r>$footerRun<w:fldChar w:fldCharType=`"begin`"/></w:r><w:r>$footerRun<w:instrText xml:space=`"preserve`"> PAGE </w:instrText></w:r><w:r>$footerRun<w:fldChar w:fldCharType=`"separate`"/></w:r><w:r>$footerRun<w:t>1</w:t></w:r><w:r>$footerRun<w:fldChar w:fldCharType=`"end`"/></w:r></w:p></w:ftr>"

    $font = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/>'
    $styles = @"
$declaration
<w:styles xmlns:w="$w">
<w:docDefaults><w:rPrDefault><w:rPr>$font<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr>$font<w:b/><w:sz w:val="52"/><w:szCs w:val="52"/><w:color w:val="$accent"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr>$font<w:sz w:val="28"/><w:szCs w:val="28"/><w:color w:val="404040"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="320" w:after="140"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr>$font<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="$accent"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr>$font<w:b/><w:sz w:val="25"/><w:szCs w:val="25"/><w:color w:val="$accent"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr>$font<w:b/><w:sz w:val="22"/><w:szCs w:val="22"/><w:color w:val="262626"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:i/><w:sz w:val="18"/><w:szCs w:val="18"/><w:color w:val="595959"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
</w:styles>
"@

    $coverRelationship = if ($hasImage) { "<Relationship Id=`"rIdCover`" Type=`"$r/image`" Target=`"media/cover.$CoverImageExtension`"/>" } else { '' }
    $documentRelationships = "$declaration<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rIdStyles`" Type=`"$r/styles`" Target=`"styles.xml`"/><Relationship Id=`"rIdFooter`" Type=`"$r/footer`" Target=`"footer1.xml`"/>$coverRelationship$($Relationship -join '')</Relationships>"
    $contentTypes = "$declaration<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Default Extension=`"png`" ContentType=`"image/png`"/><Default Extension=`"jpeg`" ContentType=`"image/jpeg`"/><Override PartName=`"/word/document.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml`"/><Override PartName=`"/word/footer1.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml`"/></Types>"
    $rootRelationships = "$declaration<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$r/officeDocument`" Target=`"word/document.xml`"/></Relationships>"

    $utf8 = [System.Text.UTF8Encoding]::new($false)
    $parts = [ordered]@{
        '[Content_Types].xml'          = $utf8.GetBytes($contentTypes)
        '_rels/.rels'                  = $utf8.GetBytes($rootRelationships)
        'word/document.xml'            = $utf8.GetBytes($document)
        'word/styles.xml'              = $utf8.GetBytes($styles)
        'word/footer1.xml'             = $utf8.GetBytes($footer)
        'word/_rels/document.xml.rels' = $utf8.GetBytes($documentRelationships)
    }
    if ($hasImage) { $parts["word/media/cover.$CoverImageExtension"] = $CoverImage }

    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $folder = Split-Path -Path $fullPath -Parent
    if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -Path $folder -ItemType Directory -Force | Out-Null }
    if (Test-Path -LiteralPath $fullPath) { Remove-Item -LiteralPath $fullPath -Force }

    # Windows PowerShell 5.1 does not load the compression assembly on its own.
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue

    $stream = [System.IO.File]::Open($fullPath, [System.IO.FileMode]::CreateNew)
    try {
        $zip = [System.IO.Compression.ZipArchive]::new($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in $parts.Keys) {
                $entry = $zip.CreateEntry($name)
                $entryStream = $entry.Open()
                try {
                    $bytes = [byte[]]$parts[$name]
                    $entryStream.Write($bytes, 0, $bytes.Length)
                } finally {
                    $entryStream.Dispose()
                }
            }
        } finally {
            $zip.Dispose()
        }
    } finally {
        $stream.Dispose()
    }

    return $fullPath
}
