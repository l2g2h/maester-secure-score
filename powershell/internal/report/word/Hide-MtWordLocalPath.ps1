function Hide-MtWordLocalPath {
    <#
    .SYNOPSIS
        Shortens a folder path under a user profile to its last part, for text that goes into a report.

    .DESCRIPTION
        A check sometimes writes the folder it looked in into its result, for example
        "The evidence folder does not exist: C:\Users\adele\M365Tools\runs\copilot\contoso\Evidence".
        In a document for a client that path gives away the user name and folder layout of the PC the
        assessment was run from, and it means nothing to the reader.

        This function replaces a path under C:\Users\<name>, /home/<name> or /Users/<name> with an
        ellipsis and the last part of the path ("...\Evidence"). Web addresses and every other path are
        left as they are.

    .PARAMETER Text
        The text to clean.

    .EXAMPLE
        Hide-MtWordLocalPath -Text 'The evidence folder does not exist: C:\Users\adele\runs\Evidence'

        Returns "The evidence folder does not exist: ...\Evidence".
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [AllowNull()]
        [string] $Text
    )

    if ([string]::IsNullOrEmpty($Text)) { return '' }

    # Windows: folders in between may hold spaces (each ends in a backslash); the last part ends at a space.
    $clean = [regex]::Replace($Text, '(?i)(?<![\w.])[a-z]:\\Users\\(?:[^\\\r\n]+\\)+([^\s\\]+)', '...\$1')
    $clean = [regex]::Replace($clean, '(?i)(?<![\w.])[a-z]:\\Users\\[^\s\\]+', '...')
    # Linux and macOS. Not after a letter, dot, slash or colon, so the path of a web address is left alone.
    $clean = [regex]::Replace($clean, '(?<![\w./:-])/(?:home|Users)/[^/\s]+(?:/[^/\s]+)*/([^/\s]+)', '.../$1')
    $clean = [regex]::Replace($clean, '(?<![\w./:-])/(?:home|Users)/[^/\s]+', '...')
    $clean
}
