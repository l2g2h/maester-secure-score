function Get-MtSecureScoreProductArea {
    <#
    .SYNOPSIS
        Returns the product area a Secure Score improvement action is reported under.

    .DESCRIPTION
        Microsoft assigns every improvement action to a service, with a short name such as MDO or AzureAD.
        The Word report groups the actions by product area, with a name a reader recognizes, and points to
        Microsoft's description of what each product's plans include. The grouping and the area names are
        this report's convention; the service name is Microsoft's.

        A service this function does not know is reported under its own name.

    .PARAMETER Service
        The service of the action, as Microsoft Graph returns it in the control profile.

    .EXAMPLE
        Get-MtSecureScoreProductArea -Service 'MDO'

        Returns the area 'Email protection (Defender for Office 365)' with its licensing reference.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        [AllowEmptyString()]
        [string] $Service
    )

    $base = 'https://learn.microsoft.com/office365/servicedescriptions/microsoft-365-service-descriptions/microsoft-365-tenantlevel-services-licensing-guidance'
    $defender = "$base/microsoft-defender-service-description"
    $purview = "$base/microsoft-purview-service-description"
    $general = "$base/microsoft-365-security-compliance-licensing-guidance"
    $entra = 'https://learn.microsoft.com/entra/fundamentals/licensing'

    $name = ([string]$Service).Trim()
    $area, $product, $reference = switch -Regex ($name) {
        '^(AzureAD|AAD|Entra)$' { 'Identity and sign-in (Microsoft Entra ID)', 'Microsoft Entra ID', $entra; break }
        '^MDO$' { 'Email protection (Defender for Office 365)', 'Microsoft Defender for Office 365', $defender; break }
        '^EXO$' { 'Exchange Online settings', 'Exchange Online', $general; break }
        '^MS Teams$' { 'Teams meetings and collaboration', 'Microsoft Teams', $general; break }
        '^(MIP|Purview)$' { 'Data protection (Microsoft Purview)', 'Microsoft Purview', $purview; break }
        '^(SPO|OD4B)$' { 'SharePoint and OneDrive access', 'SharePoint and OneDrive', $general; break }
        '^(MDATP|MDE)$' { 'Devices (Defender for Endpoint)', 'Microsoft Defender for Endpoint', $defender; break }
        '^(Azure ATP|MDI)$' { 'On-premises identity (Defender for Identity)', 'Microsoft Defender for Identity', $defender; break }
        '^(MCAS|MDA|MDA_.+|AppG)$' { 'Cloud apps (Defender for Cloud Apps)', 'Microsoft Defender for Cloud Apps', $defender; break }
        '^Intune$' { 'Device management (Microsoft Intune)', 'Microsoft Intune', $general; break }
        '^$' { 'Other', 'Not stated by Microsoft', $general; break }
        default { "Other ($name)", $name, $general }
    }

    return [pscustomobject]@{
        Area             = $area
        Product          = $product
        LicenseReference = $reference
    }
}
