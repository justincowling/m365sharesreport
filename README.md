# M365 Sharing Report Generator

A PowerShell script for Microsoft 365 administrators to audit and report on shared resources across SharePoint sites and OneDrive accounts in your tenant. This tool helps IT teams identify sharing patterns, detect external access, and maintain compliance with organizational data governance policies.

## Authentication Methods

The script supports two authentication methods that determine what resources can be scanned:

### Delegated (Interactive) Authentication

When you run the script without app credentials, it uses your user account's permissions:

```powershell
.\m365sharesreport.ps1
```

**Capabilities:**
- Scans SharePoint sites you have access to
- Suitable for spot-checks and personal audits
- Cannot access other users' OneDrive accounts

### Application (App-Only) Authentication

For comprehensive tenant-wide audits, use a Microsoft Entra ID App Registration with either a certificate (recommended) or a client secret:

```powershell
# Using a certificate
.\m365sharesreport.ps1 -ClientId "your-app-id" -TenantId "your-tenant.onmicrosoft.com" -CertificateThumbprint "ABC123..."

# Using a client secret
.\m365sharesreport.ps1 -ClientId "your-app-id" -TenantId "your-tenant.onmicrosoft.com" -ClientSecret "your-secret"
```

**Capabilities:**
- Full tenant scanning including all SharePoint sites
- Access to all employee OneDrive accounts
- Suitable for scheduled, unattended compliance reports
- Required for complete sharing audits

**Setup Requirements:**
1. Register an app in the [Microsoft Entra admin center](https://entra.microsoft.com) > App registrations
2. Add API permissions (Microsoft Graph > Application permissions)
3. Grant admin consent for the required permissions
4. Create a certificate or client secret for authentication

## Prerequisites

### Required PowerShell Version

- **PowerShell 7.5 or later**

### Required PowerShell Modules

```powershell
# Install all required modules
Install-Module -Name Microsoft.Graph -Scope CurrentUser
Install-Module -Name PSSQLite -Scope CurrentUser
Install-Module -Name ThreadJob -Scope CurrentUser
```

### Required Graph API Permissions

| Permission | Purpose |
|------------|---------|
| `Sites.Read.All` | Read all SharePoint sites |
| `Files.Read.All` | Read files and permissions in all drives |
| `User.Read.All` | Resolve user IDs to email addresses |
| `Group.Read.All` | Resolve group IDs to group names |
| `Directory.Read.All` | Read directory objects |

## Quick Start

### Generate a Report

```powershell
# Full tenant report (uses cached data from previous runs)
.\m365sharesreport.ps1

# External shares only - find all external access points
.\m365sharesreport.ps1 -ExternalOnly

# SharePoint sites only (exclude OneDrive)
.\m365sharesreport.ps1 -IncludeOneDrive:$false

# OneDrive only (exclude SharePoint) - requires app-only auth for full coverage
.\m365sharesreport.ps1 -IncludeSharePoint:$false

# Custom output location
.\m365sharesreport.ps1 -OutputPath "C:\Reports\sharing-audit.csv"

# Force re-scan all sites (ignore cache)
.\m365sharesreport.ps1 -UseCache $false

# Verbose mode for detailed progress
.\m365sharesreport.ps1 -Verbose
```

## Parameters

### Core Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-OutputPath` | String | `.\M365SharingReport_<timestamp>.csv` | Path for the output CSV file |
| `-IncludeOneDrive` | Boolean | `$true` | Include OneDrive personal sites |
| `-IncludeSharePoint` | Boolean | `$true` | Include SharePoint team sites || `-SiteLimit` | Integer | `0` | Maximum number of sites to process. `0` for unlimited || `-ItemsPerSite` | Integer | `1000` | Maximum shared items per site |
| `-ExternalOnly` | Switch | `$false` | Only report externally shared items |

### Filter Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-FilterUserEmail` | String | | Filter to shares involving a specific user. Supports wildcards (e.g., `*@external.com`) |
| `-FilterSiteName` | String | | Filter to sites matching a name pattern. Supports wildcards (e.g., `*Marketing*`) |

### Caching Parameters

The script uses SQLite caching by default to speed up subsequent runs. Cache is always updated; the `UseCache` parameter controls whether cached data is read.

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-UseCache` | Boolean | `$true` | Read cached data for previously processed sites. Set to `$false` to force re-scan |
| `-UseSQLiteCache` | Boolean | `$true` | Use SQLite database caching (recommended) |
| `-SQLiteCacheFile` | String | `.\cache\m365shares.db` | Path to SQLite cache database |
| `-CachePath` | String | `.\cache` | Path to JSON cache directory (fallback if SQLite disabled) |
| `-CacheMaxAgeDays` | Integer | `7` | Maximum age for cache entries to be considered valid |
| `-ClearCache` | Switch | `$false` | Clear all cached data before processing |
| `-ImportCacheFromCsv` | String | | Import existing CSV report into cache |

### Authentication Parameters

| Parameter | Type | Description |
|-----------|------|-------------|
| `-ClientId` | String | Microsoft Entra App Registration Client ID for app-only auth |
| `-TenantId` | String | Microsoft Entra Tenant ID for app-only auth |
| `-CertificateThumbprint` | String | Certificate thumbprint for app-only auth (recommended) |
| `-ClientSecret` | String | Client secret for app-only auth (less secure than certificate) |

### Report Generation Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-GenerateFromCache` | Switch | `$false` | Export a report from cached data without connecting to Microsoft Graph. Combine with `-ExternalOnly`, `-FilterUserEmail`, or `-FilterSiteName` to filter the output. Use an `.xlsx` extension in `-OutputPath` to produce an Excel file (requires `ImportExcel` module). |

### Rate Limiting Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-RequestDelayMs` | Integer | `100` | Milliseconds to wait between API requests |
| `-MaxRetries` | Integer | `3` | Maximum retry attempts on HTTP 429 throttling errors |
| `-ThrottleRetryDelaySeconds` | Integer | `30` | Base delay (seconds) before retrying after throttling; uses exponential backoff |

### Parallel Processing Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-ThrottleLimit` | Integer | `5` | Maximum number of concurrent site processing threads |
| `-DisableParallel` | Switch | `$false` | Disable parallel processing and process sites sequentially |

### Logging Parameters

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `-LogPath` | String | `.\logs` | Directory for log files |

## Output

### CSV Report

The script always outputs a CSV file at the path specified by `-OutputPath` (default: `.\M365SharingReport_<timestamp>.csv`). The report is generated at the end of every run, combining freshly scanned data with data served from cache.

### Direct XLSX Output

Specify an `.xlsx` extension in `-OutputPath` to generate an Excel workbook directly. This requires the `ImportExcel` module:

```powershell
# Install once
Install-Module ImportExcel -Scope CurrentUser

# Output directly as XLSX
.\m365sharesreport.ps1 -OutputPath ".\SharingReport.xlsx"

# Also works with -GenerateFromCache
.\m365sharesreport.ps1 -GenerateFromCache -OutputPath ".\SharingReport.xlsx"
```

If `ImportExcel` is not installed and `.xlsx` is requested, the script falls back to CSV automatically.

### Opening a CSV in Excel (XLSX)

The CSV is UTF-8 encoded. To open it correctly in Excel:

1. Open Excel and go to **Data > Get Data > From Text/CSV**
2. Select the generated `.csv` file
3. In the import wizard, ensure the delimiter is set to **Comma** and encoding is **UTF-8**
4. Click **Load**
5. To save as XLSX: **File > Save As**, choose **Excel Workbook (*.xlsx)**

> **Tip:** Double-clicking the CSV directly may cause Excel to misread UTF-8 characters (e.g. accented names). Use the Data import wizard instead.

### Output Columns

The generated CSV includes the following columns:

| Column | Description |
|--------|-------------|
| `SiteName` | Display name of the SharePoint site or OneDrive |
| `SiteUrl` | Full URL of the site |
| `SiteType` | "SharePoint" or "OneDrive" |
| `ResourceType` | "Site", "Folder", or "File" |
| `ResourceName` | Name of the shared resource |
| `ResourcePath` | Path within the site |
| `ResourceUrl` | Direct URL to the resource |
| `PermissionId` | Unique identifier for the permission |
| `PermissionRoles` | Roles granted (read, write, owner, etc.) |
| `InternalUsers` | Semicolon-separated list of internal user emails |
| `Groups` | Semicolon-separated list of groups with access |
| `ExternalUsers` | Semicolon-separated list of external/guest emails |
| `SharingLinks` | Sharing link types and scopes |
| `LinkUrl` | URL of the sharing link (if applicable) |
| `HasExternalSharing` | Boolean indicating external access |
| `ExpirationDateTime` | When the permission expires (if set) |
| `CreatedDateTime` | When the resource was created |
| `LastModifiedDateTime` | Last modification date |

## Example Scenarios

### Security Audit - Find External Shares

Identify all resources accessible to people outside your organization:

```powershell
.\m365sharesreport.ps1 -ExternalOnly -OutputPath ".\ExternalSharing_Audit.csv"
```

### OneDrive Compliance Check

Review sharing in employee OneDrives (requires app-only authentication):

```powershell
# Using a certificate (recommended)
.\m365sharesreport.ps1 -IncludeSharePoint:$false -ClientId "..." -TenantId "..." -CertificateThumbprint "..."

# Using a client secret
.\m365sharesreport.ps1 -IncludeSharePoint:$false -ClientId "..." -TenantId "..." -ClientSecret "..."
```

### Filter by External Domain

Find all shares with a specific external organization:

```powershell
.\m365sharesreport.ps1 -FilterUserEmail "*@partner-company.com"
```

### Audit Specific Sites

Report on sites matching a naming pattern:

```powershell
.\m365sharesreport.ps1 -FilterSiteName "*Confidential*"
```

### Scheduled Reports (Unattended)

Set up automated weekly reports using app-only authentication:

```powershell
# Using a certificate (recommended for unattended/scheduled runs)
.\m365sharesreport.ps1 -ClientId "your-app-id" -TenantId "your-tenant.onmicrosoft.com" -CertificateThumbprint "ABC123..."

# Using a client secret
.\m365sharesreport.ps1 -ClientId "your-app-id" -TenantId "your-tenant.onmicrosoft.com" -ClientSecret "your-secret"
```

### Fresh Scan (Ignore Cache)

Force a complete re-scan when you need current data:

```powershell
.\m365sharesreport.ps1 -UseCache $false
```

### Import Previous Report Data

Pre-populate cache from an existing CSV to avoid re-scanning:

```powershell
.\m365sharesreport.ps1 -ImportCacheFromCsv ".\M365SharingReport_20251231.csv"
```

### Generate Report from Cache (No Graph Connection)

Once data has been collected, you can re-export reports from the local cache without
authenticating to Microsoft Graph. This is useful for applying different filters or
producing reports in different formats from data you've already gathered.

```powershell
# CSV report from cached data (no sign-in required)
.\m365sharesreport.ps1 -GenerateFromCache

# Filter to only external shares
.\m365sharesreport.ps1 -GenerateFromCache -ExternalOnly

# Filter to a specific user or domain
.\m365sharesreport.ps1 -GenerateFromCache -FilterUserEmail "*@partner.com"

# Filter to sites matching a pattern
.\m365sharesreport.ps1 -GenerateFromCache -FilterSiteName "*HR*"

# Export directly as XLSX (requires: Install-Module ImportExcel)
.\m365sharesreport.ps1 -GenerateFromCache -OutputPath ".\SharingReport.xlsx"
```

> **Note:** `-GenerateFromCache` reads from the SQLite cache (`.\ cache\m365shares.db`) by default,
> or falls back to the JSON cache directory if SQLite is not in use. Run a normal scan first
> to populate the cache.

## Performance Considerations

Scan times depend on your tenant size and the number of shared items. These tenant sizes
are just opinions really about the size of a tenant reletave to what I think the script 
can handle.

| Tenant Size | Sites | Estimated Time (First Run) | With Cache |
|-------------|-------|---------------------------|------------|
| Small | < 50 | 2-15 minutes | < 2 minutes |
| Medium | 50-500 | 15-60 minutes | 5-15 minutes |
| Large | 500-2,000 | 1-4 hours | 15-45 minutes |
| X-Large | 2,000+ | 4+ hours | 30-90 minutes |

**Tips:**
- The SQLite cache (enabled by default) dramatically speeds up subsequent runs
- Only changed or expired sites are re-processed when using cache
- Use `-CacheMaxAgeDays` to control how fresh the data needs to be
- For very large tenants, consider running during off-hours to minimize API throttling

## Troubleshooting

### Test Your Setup

Before running a full report, verify your configuration:

```powershell
.\test-graph-connection.ps1
```

This validates:
- Required modules are installed
- Graph connection can be established
- Required permissions are granted
- Access to Sites, Users, Groups, and Drives

### Module Not Found Errors

```powershell
# Update to latest Graph modules
Update-Module Microsoft.Graph
```

### Insufficient Privileges Errors

- For delegated auth: Ensure your account has SharePoint Administrator or Global Administrator role
- For app-only auth: Verify admin consent was granted for all required permissions

### Access Denied to Specific Sites

Some sites may have additional restrictions. The script skips these and continues processing other sites. Check the log files in `.\logs` for details.

### Connection Issues

```powershell
# Clear cached tokens and reconnect
Disconnect-MgGraph
Connect-MgGraph -Scopes "Sites.Read.All","Files.Read.All","User.Read.All","Group.Read.All","Directory.Read.All"
```

### API Throttling

The script handles Graph API rate limits automatically with built-in retry logic. If you encounter persistent throttling:
- Run during off-peak hours
- The default settings are optimized for most tenants

## Security Notes

- This script requires **read-only** permissions and does not modify any data
- Credentials are handled by the Microsoft Graph SDK's secure authentication flow
- Consider running from a secured admin workstation for sensitive audits
- Review the output file carefully before sharing, as it may contain sensitive information about your organization's sharing patterns

## Architecture

For developers interested in the technical implementation:

- **SQLite Cache**: WAL (Write-Ahead Logging) mode enables concurrent reads/writes with ACID compliance
- **Parallel Processing**: ThreadJob module for concurrent site processing
- **Rate Limiting**: Token bucket algorithm with automatic retry on throttling
- **Thread-Safe Logging**: Mutex-protected log writes with atomic progress counters

## License

This project is licensed under the [MIT License](LICENSE). You are free to use, modify, and distribute it.
