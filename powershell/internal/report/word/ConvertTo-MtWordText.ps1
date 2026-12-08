function ConvertTo-MtWordText {
    <#
    .SYNOPSIS
        Escapes text for use inside a WordprocessingML part.

    .DESCRIPTION
        Removes the characters XML 1.0 does not allow and escapes the rest, so that any value read from a
        tenant can be written into a Word document without breaking the file.

    .PARAMETER Text
        The text to escape. Null gives an empty string.

    .EXAMPLE
        ConvertTo-MtWordText -Text 'Research & Development'

        Returns 'Research &amp; Development'.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        [object] $Text
    )

    if ($null -eq $Text) { return '' }
    $clean = [regex]::Replace([string]$Text, '[^\u0009\u000A\u000D -\uD7FF\uE000-\uFFFD]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}
