---
title: Configuration overview
sidebar:
  order: 2
---

# Configure Maester

Maester uses a configuration file called `maester-config.json` to customize how tests are run and to define global settings for your environment. This guide explains the basics; the [run configuration reference](./run-configuration.md) lists every section and key.

## How Configuration Works

From Maester 3.0 the tests carry their own defaults (severity, parameters), and the module no longer ships a configuration file with a row per test. Your configuration only holds what you want to change.

Maester reads these files from the folder you pass with `-Path` (or the current folder), each one optional:

1. **`maester-config.json`** - your main configuration. Maester looks in `-Path`, `-Path/tests` and up to five parent folders.
2. **`custom/maester-config.json`** - an overlay on the main file, for example settings owned by a different team.
3. **`maester-config.<tenantId>.json`** - settings for one tenant, merged over the other two once Maester knows which tenant you are connected to.

Each file merges over the one before, so a tenant file only needs the values that differ for that tenant.

Instead of files next to your tests, you can pass a configuration with `Invoke-Maester -Config` (a path, an object, or several merged left to right) or the `MAESTER_CONFIG` environment variable. Then the files next to your tests are not read.

:::note[Upgrading from 2.x]
In 2.x the main `./tests/maester-config.json` was maintained by the Maester team and overwritten by `Update-MaesterTests`, so your changes had to go into `./tests/Custom/maester-config.json`. Both files keep working in 3.0. A copy of the old shipped file still overrides every test's severity; keep only the rows you changed. A tenant file is now merged over the main file instead of replacing it. See [Upgrading from 2.x](../upgrading-from-2x.md#configuration).
:::

## Configuration File Structure

The configuration file has two main sections:

```json
{
  "GlobalSettings": {
    // Organization-wide settings that apply to multiple tests
  },
  "TestSettings": [
    // Test-specific settings like severity levels
  ]
}
```

### GlobalSettings

The `GlobalSettings` section contains organization-wide configuration that can be used by multiple tests. For example, you can define your emergency access accounts here so that all related tests use the same accounts.

A test receives a global setting as one of its parameters, so `Get-MtTest` shows which tests use it and the result shows the value each test ran with. To give one test a different value, set the parameter in that test's `TestSettings` row; it wins over `GlobalSettings`:

```json
{
  "GlobalSettings": { "ParkedDomains": ["contoso-old.com"] },
  "TestSettings": [ { "Id": "CIS.M365.2.1.9", "Parameters": { "ParkedDomains": [] } } ]
}
```

Maester checks `GlobalSettings` once, before any test runs:

- A value of the wrong type, or one the setting does not allow, stops the run with a message that names the setting.
- A key Maester does not know gives a warning that names the closest setting, so a typo such as `ParkedDomain` is not silently ignored.
- A setting marked sensitive is written to the results as `[redacted]`.

Your own custom tests can have settings too. Name them `Namespace.Key`, for example `Contoso.Regions`, so they cannot collide with a setting of Maester or of a pack. A [Maester Pack](../packs/index.md) declares the settings it reads, and they are checked the same way when the pack runs. The [run configuration reference](./run-configuration.md#globalsettings) lists every setting Maester knows.

### XSPM external data sources

The XSPM unified identity query uses Advanced Hunting `externaldata` sources to enrich identity results. You can override these sources with HTTPS mirrors by adding `XspmExternalDataUris` to the `GlobalSettings` section of your custom configuration:

```json
{
  "GlobalSettings": {
    "XspmExternalDataUris": {
      "EntraDirectoryRoles": "https://mirror.contoso.com/Classification_EntraIdDirectoryRoles.json",
      "MicrosoftApps": "https://mirror.contoso.com/MicrosoftApps.json",
      "ApiPermissions": "https://mirror.contoso.com/Classification_ApiPermissions.json",
      "ArmApiRequests": "https://mirror.contoso.com/ArmApiRequest.csv"
    }
  }
}
```

All values must be absolute HTTPS URIs. Because `externaldata` is evaluated by Defender Advanced Hunting, the mirror must be reachable by that service, not only by the computer running Maester. See Microsoft's [Advanced Hunting best practices](https://learn.microsoft.com/en-us/microsoft-365/security/defender/advanced-hunting-best-practices) for details.

Omitted keys retain their built-in defaults. A mirror must preserve the original JSON or CSV schema. Use an immutable commit URL or a versioned mirror object when reproducible classification is required; the default URLs still track upstream branches. User information and fragments in URIs are rejected. Signed query strings are supported, but treat the configuration file as a secret and grant only read access to the mirrored data. Maester suppresses verbose configuration/query logging on this path and redacts configured query strings in its diagnostic message. This does not control logging by the service or by external instrumentation.

### TestSettings

The `TestSettings` section changes individual tests by ID: severity, turning a test off, parameter values and timeouts.

```json
{
  "TestSettings": [
    { "Id": "MT.1005", "Severity": "Critical" },
    { "Id": "MT.1089", "Enabled": false, "Reason": "Not relevant for this tenant" },
    { "Id": "MT.1198", "Parameters": { "MaximumValidityDays": 180 } }
  ]
}
```

A disabled test is not run and appears in the report as **Not run** with the reason you gave. See [Severity Levels](./severity-levels) and the [run configuration reference](./run-configuration.md#testsettings).

### Other sections

`Selection` (which tests run), `Environment` (facts about the tenant and which applicability checks are enforced), `Execution` (timeouts), `Output` (CI test result files) and `Metadata` (labels echoed in the results) are described in the [run configuration reference](./run-configuration.md).

## Creating Your Configuration

Maester runs with its default settings when there is no config file, so you only need one to change something. Create `maester-config.json` in a folder and run `Invoke-Maester -Path <folder>` (or run Maester from that folder), or pass the file with `Invoke-Maester -Config <file>` or the `MAESTER_CONFIG` environment variable. Only include the settings you want to change. Here's a complete example:

```json
{
  "GlobalSettings": {
    "EmergencyAccessAccounts": [
      {
        "UserPrincipalName": "BreakGlass1@contoso.com",
        "Type": "User"
      },
      {
        "Id": "00000000-0000-0000-0000-000000000000",
        "Type": "Group"
      }
    ]
  },
  "TestSettings": [
    {
      "Id": "MT.1005",
      "Severity": "Critical"
    }
  ]
}
```

## Available Global Settings

The following global settings are available for customization:

| Setting | Description | Documentation |
|---------|-------------|---------------|
| `EmergencyAccessAccounts` | Define your break glass accounts and groups | [Emergency Access Accounts](./emergency-access-accounts.md) |
| `ParkedDomains` | Accepted domains that never send email; the email authentication checks expect them to deny all mail | This page |
| `DefenderEndpointPolicyFiltering` | Which Defender for Endpoint policies the Defender checks read: `All`, `IncludeUnassigned` or `OnlyAssigned` (default) | This page |
| `DefenderEndpointComplianceLogic` | How the Defender for Endpoint checks combine policies: `EffectivePolicy` (default), `AllPolicies` or `AnyPolicy` | This page |
| `XspmExternalDataUris` | Override the HTTPS sources used by XSPM Advanced Hunting queries | This page |
| `MicrosoftScores` | The scores Microsoft computes for the tenant that a run adds to its results; none by default | [Microsoft scores](#microsoft-scores) |

The GitHub and Dataverse settings are listed in the [run configuration reference](./run-configuration.md#globalsettings).

## Microsoft scores

Maester can add the scores Microsoft computes for the tenant to the results of a run. This is off by default.
To turn it on, list the scores in `MicrosoftScores`:

```json
{
  "GlobalSettings": {
    "MicrosoftScores": [ "SecureScore" ]
  }
}
```

| Value | Adds | Permission |
|-------|------|------------|
| `SecureScore` | Microsoft Secure Score: the current score, up to 90 days of history, the score per category, Microsoft's averages for comparison, and the improvement actions with Microsoft's remediation text | `SecurityEvents.Read.All` |
| `AzureSecureScore` | The Microsoft Defender for Cloud secure score: one combined figure, weighted as Defender for Cloud weights the subscriptions, and the score of each subscription the account can read | An Azure session (`Connect-Maester -Service Azure`) with Reader on the subscriptions |
| `DefenderForEndpoint` | The Defender Vulnerability Management exposure score (0 to 100, lower is better) and Microsoft Secure Score for Devices (points) | An Azure session; the account or application needs the Defender permission to read the score (`Score.Read`, or `Score.Read.All` for an application) |

Each score is read only when it is listed; none is read by default.

`AzureSecureScore` is read from Azure Resource Graph
([Secure score in Defender for Cloud](https://learn.microsoft.com/azure/defender-for-cloud/secure-score-security-controls)).
`DefenderForEndpoint` is read from the Defender API
([exposure score](https://learn.microsoft.com/defender-endpoint/api/get-exposure-score),
[device secure score](https://learn.microsoft.com/defender-endpoint/api/get-device-secure-score)), which Microsoft
Graph does not serve; the Azure session requests the token for it, and only the public cloud address is used.
A score that is listed and cannot be read is written with a status and a reason (`NotConnected`, `NotAuthorized`,
`NoData`, `Error`), and the report shows that instead of a zero.

The `SecurityEvents.Read.All` permission is not among the default scopes of `Connect-Maester`. Sign in to Microsoft Graph with it,
`Connect-MgGraph -Scopes ((Get-MtGraphScope) + 'SecurityEvents.Read.All')`, or grant it to the app registration
the run uses. When the setting lists a score and the session does not hold the permission, the run continues
without that score.

The figures are written to `MicrosoftScores` in the results file. They do not change the result of any test.

The HTML report then shows a **Microsoft scores** section on the overview and a page of its own, with a tile for each
source and the Azure score per subscription. For Secure Score it shows the score against
similar-size organizations, its trend, the score per category, the open actions by product and every open action,
which opens the matching result when the run included the Secure Score check. A run without the setting shows none
of this.

## How Settings Are Merged

When several files are found, each one merges over the one before:

- `TestSettings` rows are matched by `Id`, and each property you set replaces the same property in the lower file.
- Other sections are merged key by key.
- Lists replace lists: an empty list in a higher file clears the lower one.

This means you only need to include the settings you want to change or add.

## Validating Your Configuration

Run Maester without running any test to see which configuration it used and what it would do:

```powershell
$plan = Invoke-Maester -DryRun -PassThru
$plan.MaesterConfig.ConfigSource      # the files that were read
$plan.Tests | Group-Object Result, ReasonCode
```

See [Applicability and reason codes](./applicability.md) for what each reason means.
