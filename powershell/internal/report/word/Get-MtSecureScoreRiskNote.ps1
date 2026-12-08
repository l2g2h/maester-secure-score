function Get-MtSecureScoreRiskNote {
    <#
    .SYNOPSIS
        Returns a short, sourced note on why a Secure Score product area matters.

    .DESCRIPTION
        The executive summary of the Word export explains each suggested project with the threats Microsoft lists
        for its open actions and, where one is recorded here, a public incident of the kind those settings guard
        against. This function holds those incident notes.

        Every note describes an incident that its publisher (Microsoft, or CISA and the FBI) has written up, gives
        the address of that write-up and the date the note was last checked against it. A note is an example of a
        kind of attack, not a claim that one setting would have stopped it. Product areas without a note return
        nothing, and the document then shows Microsoft's threat labels only.

        To add or change a note, read the source first and keep the wording to what the source says.

    .PARAMETER Product
        The product of the area, as Get-MtSecureScoreProductArea returns it, for example Microsoft Teams.

    .EXAMPLE
        Get-MtSecureScoreRiskNote -Product 'Microsoft Teams'

        Returns the note for the Teams area: Text, SourceTitle, SourceUrl and Reviewed.

    .OUTPUTS
        PSCustomObject with Text, SourceTitle, SourceUrl and Reviewed, or nothing when the product has no note.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        [AllowEmptyString()]
        [string] $Product
    )

    $notes = @{
        'Microsoft Defender for Office 365' = @{
            Text        = 'Phishing is a common first step of an attack. In 2022 Microsoft described a phishing campaign that tried to reach more than 10,000 organizations, took over sign-in sessions even where multifactor authentication was on, and then used the victims'' mailboxes for payment fraud.'
            SourceTitle = 'Microsoft, July 2022'
            SourceUrl   = 'https://www.microsoft.com/en-us/security/blog/2022/07/12/from-cookie-theft-to-bec-attackers-use-aitm-phishing-sites-as-entry-point-to-further-financial-fraud/'
        }
        'Microsoft Entra ID'                = @{
            Text        = 'In January 2024 Microsoft reported that attackers got into one of its own test accounts by trying common passwords across many accounts. The account had no multifactor authentication, and the attackers went on to read the email of senior staff.'
            SourceTitle = 'Microsoft, January 2024'
            SourceUrl   = 'https://www.microsoft.com/en-us/security/blog/2024/01/25/midnight-blizzard-guidance-for-responders-on-nation-state-attack/'
        }
        'Exchange Online'                   = @{
            Text        = 'In 2021 Microsoft took apart a payment-fraud operation in which attackers, once inside a mailbox, added forwarding rules so that email about financial transactions was copied to them.'
            SourceTitle = 'Microsoft, June 2021'
            SourceUrl   = 'https://www.microsoft.com/en-us/security/blog/?p=93600'
        }
        'Microsoft Purview'                 = @{
            Text        = 'In 2023 a United States federal agency noticed an intrusion into its Exchange Online mailboxes because audit logging was on: the mailbox audit events showed access it did not expect. CISA and the FBI wrote that they knew of no other log that would have shown it.'
            SourceTitle = 'CISA and FBI advisory AA23-193A, July 2023'
            SourceUrl   = 'https://www.cisa.gov/news-events/cybersecurity-advisories/aa23-193a'
        }
        'Microsoft Teams'                   = @{
            Text        = 'In 2023 Microsoft reported attackers who posed as technical support in Teams chats sent from other organizations'' tenants, to talk users into approving sign-in prompts. Microsoft counted fewer than 40 organizations affected.'
            SourceTitle = 'Microsoft, August 2023'
            SourceUrl   = 'https://www.microsoft.com/en-us/security/blog/2023/08/02/midnight-blizzard-conducts-targeted-social-engineering-over-microsoft-teams/'
        }
        'SharePoint and OneDrive'           = @{
            Text        = 'Since 2024 Microsoft has reported phishing campaigns that share files from SharePoint, OneDrive or Dropbox, so that the lure arrives from a service people trust. The stolen sign-ins were used for further fraud by email.'
            SourceTitle = 'Microsoft, October 2024'
            SourceUrl   = 'https://www.microsoft.com/en-us/security/blog/2024/10/08/file-hosting-services-misused-for-identity-phishing/'
        }
    }

    $key = ([string]$Product).Trim()
    if (-not $key -or -not $notes.ContainsKey($key)) {
        Write-Verbose "No risk note is recorded for the product '$key'."
        return
    }
    $note = $notes[$key]
    Write-Verbose "Risk note for '$key' from $($note.SourceTitle)."
    [pscustomobject]@{
        Text        = $note.Text
        SourceTitle = $note.SourceTitle
        SourceUrl   = $note.SourceUrl
        Reviewed    = '2026-12-08'
    }
}
