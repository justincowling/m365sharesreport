#region Script Help
<#
.SYNOPSIS
    Generates a report of shared Microsoft 365 resources across your tenant.

.DESCRIPTION
    This script connects to Microsoft Graph API and retrieves a detailed report of shared resources
    in Microsoft 365, including:
    - SharePoint sites and their sharing status
    - Shared files and folders within OneDrive and SharePoint
    - Internal user associations (by email address)
    - Group sharing permissions
    - External sharing links and guest email addresses
    
    The report is exported to a CSV file with detailed columns for analysis and auditing.
    
    Supports both interactive (delegated) and app-only (application) authentication.

.PARAMETER OutputPath
    Path where the generated CSV report will be saved.
    Default: .\M365SharingReport_<timestamp>.csv

.PARAMETER IncludeOneDrive
    Include OneDrive personal sites in the scan.
    Default: $true

.PARAMETER IncludeSharePoint
    Include SharePoint team sites in the scan.
    Default: $true

.PARAMETER SiteLimit
    Maximum number of sites to process. Use 0 for unlimited.
    Default: 0 (unlimited)

.PARAMETER ItemsPerSite
    Maximum number of shared items to retrieve per site.
    Default: 1000

.PARAMETER ExternalOnly
    Only report items that have external sharing enabled.
    Default: $false

.PARAMETER FilterUserEmail
    Filter report to only show shares involving a specific user (by email address).
    Matches against internal users, external users, and sharing link recipients.
    Supports wildcards (e.g., "*@contoso.com" for all users from a domain).
    
    When a specific email (no wildcards) is provided with -IncludeOneDrive:$true,
    the script will directly look up that user's OneDrive instead of enumerating
    all users. This is much faster for checking a single user's personal shares.
    Default: $null (no filter)

.PARAMETER FilterSiteName
    Filter to only process sites matching the specified name pattern.
    Supports wildcards (e.g., "*IT*" for sites containing "IT" in the name).
    Default: $null (no filter)

.PARAMETER ClientId
    Azure AD App Registration Client ID for app-only authentication.
    When specified with TenantId, uses application permissions instead of delegated.

.PARAMETER TenantId
    Azure AD Tenant ID for app-only authentication.
    Required when using ClientId.

.PARAMETER CertificateThumbprint
    Certificate thumbprint for app-only authentication.
    The certificate must be installed in the current user's certificate store.

.PARAMETER ClientSecret
    Client secret for app-only authentication (alternative to certificate).
    Note: Certificate-based auth is more secure and recommended for production.

.PARAMETER GenerateFromCache
    Export a report directly from cached data without connecting to Microsoft Graph.
    Useful for re-running reports with different filters or output formats after data
    has already been collected. All filter parameters (ExternalOnly, FilterUserEmail,
    FilterSiteName) are applied to the cached data.
    For XLSX output, specify an .xlsx extension in -OutputPath (requires ImportExcel module).

.PARAMETER CachePath
    Path to the cache directory for storing processed site data.
    Default: .\cache

.PARAMETER UseCache
    Controls whether cached data is read for previously processed sites.
    When true (default), sites with valid cache entries will be skipped, speeding up re-runs.
    When false, all sites are re-processed but results are still saved to cache.
    Default: $true

.PARAMETER ClearCache
    Clears all cached site data before processing.
    Can be combined with other parameters to start fresh.

.PARAMETER CacheMaxAgeDays
    Maximum age in days for cache entries to be considered valid.
    Entries older than this will be refreshed.
    Default: 7 days

.PARAMETER ImportCacheFromCsv
    Path to an existing CSV report to import into the cache.
    Useful for prepopulating cache from previous report runs.

.PARAMETER RequestDelayMs
    Milliseconds to wait between API requests to prevent throttling.
    Default: 100 (0.1 second)

.PARAMETER MaxRetries
    Maximum number of retry attempts when API requests are throttled (HTTP 429).
    Default: 3

.PARAMETER ThrottleRetryDelaySeconds
    Base delay in seconds before retrying after a throttling error.
    Uses exponential backoff (30s, 60s, 120s by default).
    Default: 30

.PARAMETER LogPath
    Path to the directory where log files will be stored.
    Default: .\logs

.PARAMETER Verbose
    Enable verbose output for debugging.

.EXAMPLE
    .\m365sharesreport.ps1
    Generates a full sharing report using interactive (delegated) authentication.

.EXAMPLE
    .\m365sharesreport.ps1 -OutputPath "C:\Reports\sharing.csv" -SiteLimit 50
    Generates a report for up to 50 sites and saves to specific location.

.EXAMPLE
    .\m365sharesreport.ps1 -ExternalOnly -IncludeOneDrive:$false
    Reports only externally shared items from SharePoint sites (excludes OneDrive).

.EXAMPLE
    .\m365sharesreport.ps1 -ClientId "12345678-1234-1234-1234-123456789012" -TenantId "your-tenant.onmicrosoft.com" -CertificateThumbprint "ABC123..."
    Uses app-only authentication with a certificate for unattended/scheduled runs.

.EXAMPLE
    .\m365sharesreport.ps1 -ClientId "12345678-..." -TenantId "contoso.onmicrosoft.com" -ClientSecret "your-secret"
    Uses app-only authentication with a client secret (less secure than certificate).

.EXAMPLE
    .\m365sharesreport.ps1 -UseCache $false
    Re-processes all sites even if cached data exists (cache is still updated).

.EXAMPLE
    .\m365sharesreport.ps1 -CacheMaxAgeDays 1
    Uses cache but only accepts entries less than 1 day old.

.EXAMPLE
    .\m365sharesreport.ps1 -ImportCacheFromCsv ".\M365SharingReport_20251231_105556.csv"
    Imports existing report data into cache, then generates new report.

.EXAMPLE
    .\m365sharesreport.ps1 -ClearCache
    Clears all cached data before running the report.

.EXAMPLE
    .\m365sharesreport.ps1 -RequestDelayMs 200 -MaxRetries 5
    Runs with increased delay between requests and more retry attempts for large tenants.

.EXAMPLE
    .\m365sharesreport.ps1 -Verbose
    Runs with verbose console output. Logs are always written to .\logs.

.EXAMPLE
    .\m365sharesreport.ps1 -LogPath "C:\Logs\M365Reports"
    Stores log files in a custom directory.

.EXAMPLE
    .\m365sharesreport.ps1 -FilterUserEmail "john.doe@contoso.com"
    Reports all shares involving the specified user.

.EXAMPLE
    .\m365sharesreport.ps1 -FilterUserEmail "john.doe@contoso.com" -IncludeSharePoint:$false
    Reports only the specified user's personal OneDrive shares (direct lookup, very fast).

.EXAMPLE
    .\m365sharesreport.ps1 -FilterUserEmail "*@external-company.com"
    Reports all shares involving users from an external domain.

.EXAMPLE
    .\m365sharesreport.ps1 -FilterSiteName "IT Department"
    Reports shares only from the site named "IT Department".

.EXAMPLE
    .\m365sharesreport.ps1 -FilterSiteName "*Marketing*"
    Reports shares from all sites with "Marketing" in the name.

.EXAMPLE
    .\m365sharesreport.ps1 -FilterUserEmail "jane@contoso.com" -FilterSiteName "*Project*"
    Reports shares involving a specific user on sites matching a pattern.

.NOTES
    Requires Microsoft Graph PowerShell modules:
    - Microsoft.Graph.Authentication
    - Microsoft.Graph.Sites
    - Microsoft.Graph.Files
    - Microsoft.Graph.Users
    - Microsoft.Graph.Groups
    
    For DELEGATED (interactive) authentication, these permissions are required:
    - Sites.Read.All
    - Files.Read.All
    - User.Read.All
    - Group.Read.All
    - Directory.Read.All
    
    For APPLICATION (app-only) authentication, register an app in Azure AD with:
    - Sites.Read.All (Application)
    - Files.Read.All (Application)
    - User.Read.All (Application)
    - Group.Read.All (Application)
    - Directory.Read.All (Application)
    
    App Registration Setup:
    1. Go to Azure Portal > Azure Active Directory > App registrations
    2. Create new registration
    3. Add API permissions (Microsoft Graph > Application permissions)
    4. Grant admin consent for the permissions
    5. Create a certificate or client secret for authentication
    
    Rate Limiting:
    Microsoft Graph API has service-specific limits. This script implements:
    - Configurable delay between requests (RequestDelayMs)
    - Automatic retry with exponential backoff on HTTP 429 errors
    - Retry-After header support when provided by the API
    
    Author: Ashton Clemens
    Version: 1.0.0
    Last Updated: 2026-01-02
#>
#endregion Script Help

#Requires -Version 7.5
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Sites, Microsoft.Graph.Files, Microsoft.Graph.Users, Microsoft.Graph.Groups, PSSQLite, ThreadJob

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$OutputPath = ".\M365SharingReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv",
    
    [Parameter(Mandatory = $false)]
    [bool]$IncludeOneDrive = $true,
    
    [Parameter(Mandatory = $false)]
    [bool]$IncludeSharePoint = $true,
    
    [Parameter(Mandatory = $false)]
    [int]$SiteLimit = 0,
    
    [Parameter(Mandatory = $false)]
    [int]$ItemsPerSite = 1000,
    
    [Parameter(Mandatory = $false)]
    [switch]$ExternalOnly,
    
    # User and site filter parameters
    [Parameter(Mandatory = $false)]
    [string]$FilterUserEmail,
    
    [Parameter(Mandatory = $false)]
    [string]$FilterSiteName,
    
    [Parameter(Mandatory = $false)]
    [string]$ClientId,
    
    [Parameter(Mandatory = $false)]
    [string]$TenantId,
    
    [Parameter(Mandatory = $false)]
    [string]$CertificateThumbprint,
    
    [Parameter(Mandatory = $false)]
    [string]$ClientSecret,
    
    # Cache parameters
    [Parameter(Mandatory = $false)]
    [string]$CachePath = ".\cache",
    
    [Parameter(Mandatory = $false)]
    [bool]$UseCache = $true,
    
    [Parameter(Mandatory = $false)]
    [switch]$ClearCache,
    
    [Parameter(Mandatory = $false)]
    [int]$CacheMaxAgeDays = 7,
    
    [Parameter(Mandatory = $false)]
    [string]$ImportCacheFromCsv,
    
    # Rate limiting and concurrency parameters
    [Parameter(Mandatory = $false)]
    [int]$RequestDelayMs = 100,
    
    [Parameter(Mandatory = $false)]
    [int]$MaxRetries = 3,
    
    [Parameter(Mandatory = $false)]
    [int]$ThrottleRetryDelaySeconds = 30,
    
    # Logging parameters
    [Parameter(Mandatory = $false)]
    [string]$LogPath = ".\logs",
    
    # Parallel processing parameters
    [Parameter(Mandatory = $false)]
    [int]$ThrottleLimit = 5,
    
    [Parameter(Mandatory = $false)]
    [switch]$DisableParallel,
    
    # SQLite cache parameters
    [Parameter(Mandatory = $false)]
    [bool]$UseSQLiteCache = $true,
    
    [Parameter(Mandatory = $false)]
    [string]$SQLiteCacheFile = ".\cache\m365shares.db",

    # Generate report from cache without connecting to Graph
    [Parameter(Mandatory = $false)]
    [switch]$GenerateFromCache
)

#region Configuration
$script:GraphScopes = @(
    "Sites.Read.All",
    "Files.Read.All",
    "User.Read.All",
    "Group.Read.All",
    "Directory.Read.All"
)

$script:RequiredModules = @(
    "Microsoft.Graph.Authentication",
    "Microsoft.Graph.Sites",
    "Microsoft.Graph.Files",
    "Microsoft.Graph.Users",
    "Microsoft.Graph.Groups"
)

# Cache for user lookups to improve performance
$script:UserCache = @{}
$script:GroupCache = @{}

# Logging configuration
$script:LogFile = $null
$script:LoggingEnabled = $false
$script:LogMutex = $null
$script:LogMutexName = "Global\M365SharesReportLogMutex"

# Thread-safe atomic counters (using reference types for Interlocked operations)
$script:AtomicCounters = $null
$script:CountersMutex = $null

# Global rate limiter configuration
$script:RateLimiter = $null
$script:RateLimiterMutex = $null

# SQLite cache configuration
$script:SQLiteConnection = $null
$script:SQLitePath = $null
$script:UseSQLite = $false

# Parallel processing configuration
$script:ParallelEnabled = $false
$script:ParallelThrottleLimit = 5
$script:SiteQueue = $null
$script:ResultsQueue = $null
#endregion

#region Cache Management Functions

function Initialize-CacheDirectory {
    <#
    .SYNOPSIS
        Creates the cache directory structure if it doesn't exist.
    .NOTES
        Creates subdirectories for site caches and metadata. Is fallback for when SQLite cache is not used.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    
    $siteCachePath = Join-Path $Path "sites"
    $metadataPath = Join-Path $Path "metadata"
    
    if (-not (Test-Path $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
        Write-Verbose "Created cache directory: $Path"
    }
    
    if (-not (Test-Path $siteCachePath)) {
        New-Item -Path $siteCachePath -ItemType Directory -Force | Out-Null
        Write-Verbose "Created sites cache directory: $siteCachePath"
    }
    
    if (-not (Test-Path $metadataPath)) {
        New-Item -Path $metadataPath -ItemType Directory -Force | Out-Null
        Write-Verbose "Created metadata cache directory: $metadataPath"
    }
    
    return @{
        Root     = $Path
        Sites    = $siteCachePath
        Metadata = $metadataPath
    }
}

function Get-SiteCacheKey {
    <#
    .SYNOPSIS
        Generates a safe filename from site URL for cache storage.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$SiteUrl
    )
    
    # Create a hash-based key from the URL for safe filenames
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($SiteUrl.ToLower())
    $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
    $hashString = [System.BitConverter]::ToString($hash).Replace("-", "").Substring(0, 16)
    
    # Also create a readable prefix from the site name
    $urlParts = $SiteUrl -split "/"
    $siteName = $urlParts[-1] -replace "[^a-zA-Z0-9]", ""
    if ($siteName.Length -gt 20) { $siteName = $siteName.Substring(0, 20) }
    
    return "${siteName}_${hashString}"
}

function Get-CachedSiteData {
    <#
    .SYNOPSIS
        Retrieves cached data for a specific site if it exists and is valid.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $true)]
        [string]$SiteUrl,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxAgeDays = 7
    )
    
    $cacheKey = Get-SiteCacheKey -SiteUrl $SiteUrl
    $cacheFile = Join-Path $CachePath "sites" "$cacheKey.json"
    
    if (-not (Test-Path $cacheFile)) {
        Write-Verbose "No cache found for site: $SiteUrl"
        return $null
    }
    
    try {
        $cacheContent = Get-Content $cacheFile -Raw | ConvertFrom-Json
        
        # Check cache age
        $cacheDate = [DateTime]::Parse($cacheContent.CachedAt)
        $cacheAge = (Get-Date) - $cacheDate
        
        if ($cacheAge.TotalDays -gt $MaxAgeDays) {
            Write-Verbose "Cache expired for site: $SiteUrl (Age: $([math]::Round($cacheAge.TotalDays, 1)) days)"
            return $null
        }
        
        Write-Verbose "Valid cache found for site: $SiteUrl (Age: $([math]::Round($cacheAge.TotalHours, 1)) hours)"
        return $cacheContent
    }
    catch {
        Write-Verbose "Failed to read cache for site: $SiteUrl - $($_.Exception.Message)"
        return $null
    }
}

function Save-SiteCacheData {
    <#
    .SYNOPSIS
        Saves site sharing data to cache.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Site,
        
        [Parameter(Mandatory = $false)]
        [array]$ReportEntries = @()
    )
    
    $cacheKey = Get-SiteCacheKey -SiteUrl $Site.WebUrl
    $cacheFile = Join-Path $CachePath "sites" "$cacheKey.json"
    
    try {
        # Ensure we always have an array, even if empty
        $entries = if ($null -eq $ReportEntries) { @() } else { @($ReportEntries) }
        
        $cacheData = @{
            CachedAt       = (Get-Date).ToString("o")
            SiteId         = $Site.Id
            SiteName       = $Site.Name
            SiteUrl        = $Site.WebUrl
            SiteType       = if ($Site.IsOneDrive) { "OneDrive" } else { "SharePoint" }
            IsOneDrive     = $Site.IsOneDrive
            DriveId        = $Site.DriveId
            ItemCount      = $entries.Count
            ExternalCount  = ($entries | Where-Object { $_.HasExternalSharing -eq $true -or $_.HasExternalSharing -eq "True" }).Count
            ReportEntries  = $entries
        }
        
        $cacheData | ConvertTo-Json -Depth 10 -Compress | Set-Content -Path $cacheFile -Encoding UTF8
        Write-Verbose "Cached $($entries.Count) entries for site: $($Site.Name)"
        return $true
    }
    catch {
        Write-Verbose "Failed to save cache for site: $($Site.Name) - $($_.Exception.Message)"
        return $false
    }
}

function Clear-SiteCache {
    <#
    .SYNOPSIS
        Clears all or specific site cache data.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $false)]
        [string]$SiteUrl
    )
    
    $siteCachePath = Join-Path $CachePath "sites"
    
    if ($SiteUrl) {
        $cacheKey = Get-SiteCacheKey -SiteUrl $SiteUrl
        $cacheFile = Join-Path $siteCachePath "$cacheKey.json"
        
        if (Test-Path $cacheFile) {
            Remove-Item $cacheFile -Force
            Write-StatusMessage "Cleared cache for site: $SiteUrl" -Type Info
        }
    }
    else {
        if (Test-Path $siteCachePath) {
            $cacheFiles = Get-ChildItem $siteCachePath -Filter "*.json"
            $count = $cacheFiles.Count
            $cacheFiles | Remove-Item -Force
            Write-StatusMessage "Cleared $count cached site(s)." -Type Info
        }
    }
}

function Get-CacheStatistics {
    <#
    .SYNOPSIS
        Returns statistics about the current cache.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CachePath
    )
    
    $siteCachePath = Join-Path $CachePath "sites"
    
    if (-not (Test-Path $siteCachePath)) {
        return @{
            TotalSites      = 0
            TotalItems      = 0
            ExternalItems   = 0
            OldestCache     = $null
            NewestCache     = $null
            CacheSizeKB     = 0
        }
    }
    
    $cacheFiles = Get-ChildItem $siteCachePath -Filter "*.json"
    
    if ($cacheFiles.Count -eq 0) {
        return @{
            TotalSites      = 0
            TotalItems      = 0
            ExternalItems   = 0
            OldestCache     = $null
            NewestCache     = $null
            CacheSizeKB     = 0
        }
    }
    
    $totalItems = 0
    $externalItems = 0
    $dates = @()
    
    foreach ($file in $cacheFiles) {
        try {
            $content = Get-Content $file.FullName -Raw | ConvertFrom-Json
            $totalItems += $content.ItemCount
            $externalItems += $content.ExternalCount
            $dates += [DateTime]::Parse($content.CachedAt)
        }
        catch {
            # Skip corrupted cache files
        }
    }
    
    $totalSize = ($cacheFiles | Measure-Object -Property Length -Sum).Sum / 1KB
    
    return @{
        TotalSites      = $cacheFiles.Count
        TotalItems      = $totalItems
        ExternalItems   = $externalItems
        OldestCache     = ($dates | Sort-Object | Select-Object -First 1)
        NewestCache     = ($dates | Sort-Object -Descending | Select-Object -First 1)
        CacheSizeKB     = [math]::Round($totalSize, 2)
    }
}

#endregion

#region SQLite Cache Functions

<#
.SYNOPSIS
    SQLite-based cache implementation for improved performance and concurrent access.
.DESCRIPTION
    Uses SQLite with WAL (Write-Ahead Logging) mode for thread-safe concurrent access.
    Provides better performance than JSON file-based caching for large datasets.
#>

function Initialize-SQLiteCache {
    <#
    .SYNOPSIS
        Initializes the SQLite database for caching with WAL mode.
    .DESCRIPTION
        Creates the SQLite database file and schema if they don't exist.
        Configures WAL mode for optimal concurrent read/write performance.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$DatabasePath
    )
    
    # Ensure directory exists
    $dbDir = Split-Path $DatabasePath -Parent
    if ($dbDir -and -not (Test-Path $dbDir)) {
        New-Item -Path $dbDir -ItemType Directory -Force | Out-Null
    }
    
    $script:SQLitePath = $DatabasePath
    $script:UseSQLite = $true
    
    # Create database and tables if not exists
    $createTablesSql = @"
-- Sites metadata table
CREATE TABLE IF NOT EXISTS sites (
    site_id TEXT PRIMARY KEY,
    site_name TEXT NOT NULL,
    site_url TEXT NOT NULL UNIQUE,
    site_type TEXT NOT NULL,
    is_onedrive INTEGER NOT NULL DEFAULT 0,
    drive_id TEXT,
    item_count INTEGER DEFAULT 0,
    external_count INTEGER DEFAULT 0,
    cached_at TEXT NOT NULL,
    last_accessed TEXT
);

-- Report entries table (normalized for efficient querying)
CREATE TABLE IF NOT EXISTS report_entries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    site_url TEXT NOT NULL,
    site_name TEXT,
    site_type TEXT,
    resource_type TEXT,
    resource_name TEXT,
    resource_path TEXT,
    resource_url TEXT,
    permission_id TEXT,
    permission_roles TEXT,
    internal_users TEXT,
    groups TEXT,
    external_users TEXT,
    sharing_links TEXT,
    link_url TEXT,
    has_external_sharing INTEGER DEFAULT 0,
    expiration_datetime TEXT,
    created_datetime TEXT,
    last_modified_datetime TEXT,
    FOREIGN KEY (site_url) REFERENCES sites(site_url) ON DELETE CASCADE
);

-- Indexes for common queries
CREATE INDEX IF NOT EXISTS idx_entries_site_url ON report_entries(site_url);
CREATE INDEX IF NOT EXISTS idx_entries_external ON report_entries(has_external_sharing);
CREATE INDEX IF NOT EXISTS idx_sites_cached_at ON sites(cached_at);
"@
    
    try {
        # Execute schema creation
        Invoke-SqliteQuery -DataSource $DatabasePath -Query $createTablesSql
        
        # Enable WAL mode for concurrent access
        Invoke-SqliteQuery -DataSource $DatabasePath -Query "PRAGMA journal_mode=WAL;"
        
        # Set synchronous mode to NORMAL for better performance while maintaining durability
        Invoke-SqliteQuery -DataSource $DatabasePath -Query "PRAGMA synchronous=NORMAL;"
        
        # Enable foreign keys
        Invoke-SqliteQuery -DataSource $DatabasePath -Query "PRAGMA foreign_keys=ON;"
        
        Write-Verbose "SQLite cache initialized at: $DatabasePath (WAL mode enabled)"
        Write-Log -Message "SQLite cache initialized at: $DatabasePath" -Level INFO -Context "SQLiteCache"
        
        return $true
    }
    catch {
        Write-Warning "Failed to initialize SQLite cache: $($_.Exception.Message)"
        Write-Log -Message "Failed to initialize SQLite cache" -Level ERROR -Context "SQLiteCache" -ErrorRecord $_
        $script:UseSQLite = $false
        return $false
    }
}

function Get-SQLiteCachedSiteData {
    <#
    .SYNOPSIS
        Retrieves cached site data from SQLite database.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$SiteUrl,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxAgeDays = 7
    )
    
    if (-not $script:UseSQLite -or -not $script:SQLitePath) {
        return $null
    }
    
    try {
        # Check if site exists and is not expired
        $cutoffDate = (Get-Date).AddDays(-$MaxAgeDays).ToString("o")
        
        $siteQuery = "SELECT * FROM sites WHERE site_url = @SiteUrl AND cached_at > @CutoffDate"
        $site = Invoke-SqliteQuery -DataSource $script:SQLitePath -Query $siteQuery -SqlParameters @{
            SiteUrl = $SiteUrl
            CutoffDate = $cutoffDate
        }
        
        if (-not $site) {
            Write-Verbose "No valid SQLite cache for site: $SiteUrl"
            return $null
        }
        
        # Update last accessed time
        $updateAccessQuery = "UPDATE sites SET last_accessed = @Now WHERE site_url = @SiteUrl"
        Invoke-SqliteQuery -DataSource $script:SQLitePath -Query $updateAccessQuery -SqlParameters @{
            SiteUrl = $SiteUrl
            Now = (Get-Date).ToString("o")
        }
        
        # Get report entries for this site
        $entriesQuery = "SELECT * FROM report_entries WHERE site_url = @SiteUrl"
        $entries = Invoke-SqliteQuery -DataSource $script:SQLitePath -Query $entriesQuery -SqlParameters @{
            SiteUrl = $SiteUrl
        }
        
        # Convert to expected format
        $cacheAge = (Get-Date) - [DateTime]::Parse($site.cached_at)
        Write-Verbose "Valid SQLite cache found for site: $SiteUrl (Age: $([math]::Round($cacheAge.TotalHours, 1)) hours)"
        
        $reportEntries = @()
        foreach ($entry in $entries) {
            $reportEntries += [PSCustomObject]@{
                SiteName             = $entry.site_name
                SiteUrl              = $entry.site_url
                SiteType             = $entry.site_type
                ResourceType         = $entry.resource_type
                ResourceName         = $entry.resource_name
                ResourcePath         = $entry.resource_path
                ResourceUrl          = $entry.resource_url
                PermissionId         = $entry.permission_id
                PermissionRoles      = $entry.permission_roles
                InternalUsers        = $entry.internal_users
                Groups               = $entry.groups
                ExternalUsers        = $entry.external_users
                SharingLinks         = $entry.sharing_links
                LinkUrl              = $entry.link_url
                HasExternalSharing   = $entry.has_external_sharing -eq 1
                ExpirationDateTime   = $entry.expiration_datetime
                CreatedDateTime      = $entry.created_datetime
                LastModifiedDateTime = $entry.last_modified_datetime
            }
        }
        
        return @{
            CachedAt       = $site.cached_at
            SiteId         = $site.site_id
            SiteName       = $site.site_name
            SiteUrl        = $site.site_url
            SiteType       = $site.site_type
            IsOneDrive     = $site.is_onedrive -eq 1
            DriveId        = $site.drive_id
            ItemCount      = $site.item_count
            ExternalCount  = $site.external_count
            ReportEntries  = $reportEntries
        }
    }
    catch {
        Write-Verbose "Failed to read SQLite cache for site: $SiteUrl - $($_.Exception.Message)"
        return $null
    }
}

function Save-SQLiteSiteCacheData {
    <#
    .SYNOPSIS
        Saves site sharing data to SQLite cache.
    .DESCRIPTION
        Uses transactions for atomic updates and handles concurrent access via WAL mode.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Site,
        
        [Parameter(Mandatory = $false)]
        [array]$ReportEntries = @()
    )
    
    if (-not $script:UseSQLite -or -not $script:SQLitePath) {
        return $false
    }
    
    try {
        $entries = if ($null -eq $ReportEntries) { @() } else { @($ReportEntries) }
        $externalCount = ($entries | Where-Object { $_.HasExternalSharing -eq $true -or $_.HasExternalSharing -eq "True" }).Count
        $cachedAt = (Get-Date).ToString("o")
        
        # Use a transaction for atomic update
        $connection = New-SqliteConnection -DataSource $script:SQLitePath
        
        try {
            # Begin transaction
            $transaction = $connection.BeginTransaction()
            
            # Delete existing entries for this site
            $deleteEntriesQuery = "DELETE FROM report_entries WHERE site_url = @SiteUrl"
            Invoke-SqliteQuery -SQLiteConnection $connection -Query $deleteEntriesQuery -SqlParameters @{
                SiteUrl = $Site.WebUrl
            }
            
            # Upsert site metadata
            $upsertSiteQuery = @"
INSERT INTO sites (site_id, site_name, site_url, site_type, is_onedrive, drive_id, item_count, external_count, cached_at, last_accessed)
VALUES (@SiteId, @SiteName, @SiteUrl, @SiteType, @IsOneDrive, @DriveId, @ItemCount, @ExternalCount, @CachedAt, @CachedAt)
ON CONFLICT(site_url) DO UPDATE SET
    site_name = @SiteName,
    site_type = @SiteType,
    is_onedrive = @IsOneDrive,
    drive_id = @DriveId,
    item_count = @ItemCount,
    external_count = @ExternalCount,
    cached_at = @CachedAt,
    last_accessed = @CachedAt
"@
            Invoke-SqliteQuery -SQLiteConnection $connection -Query $upsertSiteQuery -SqlParameters @{
                SiteId = $Site.Id
                SiteName = $Site.Name
                SiteUrl = $Site.WebUrl
                SiteType = if ($Site.IsOneDrive) { "OneDrive" } else { "SharePoint" }
                IsOneDrive = if ($Site.IsOneDrive) { 1 } else { 0 }
                DriveId = $Site.DriveId
                ItemCount = $entries.Count
                ExternalCount = $externalCount
                CachedAt = $cachedAt
            }
            
            # Insert report entries
            if ($entries.Count -gt 0) {
                $insertEntryQuery = @"
INSERT INTO report_entries (
    site_url, site_name, site_type, resource_type, resource_name, resource_path,
    resource_url, permission_id, permission_roles, internal_users, groups,
    external_users, sharing_links, link_url, has_external_sharing,
    expiration_datetime, created_datetime, last_modified_datetime
) VALUES (
    @SiteUrl, @SiteName, @SiteType, @ResourceType, @ResourceName, @ResourcePath,
    @ResourceUrl, @PermissionId, @PermissionRoles, @InternalUsers, @Groups,
    @ExternalUsers, @SharingLinks, @LinkUrl, @HasExternalSharing,
    @ExpirationDateTime, @CreatedDateTime, @LastModifiedDateTime
)
"@
                foreach ($entry in $entries) {
                    $hasExternal = if ($entry.HasExternalSharing -eq $true -or $entry.HasExternalSharing -eq "True") { 1 } else { 0 }
                    
                    Invoke-SqliteQuery -SQLiteConnection $connection -Query $insertEntryQuery -SqlParameters @{
                        SiteUrl = $entry.SiteUrl
                        SiteName = $entry.SiteName
                        SiteType = $entry.SiteType
                        ResourceType = $entry.ResourceType
                        ResourceName = $entry.ResourceName
                        ResourcePath = $entry.ResourcePath
                        ResourceUrl = $entry.ResourceUrl
                        PermissionId = $entry.PermissionId
                        PermissionRoles = $entry.PermissionRoles
                        InternalUsers = $entry.InternalUsers
                        Groups = $entry.Groups
                        ExternalUsers = $entry.ExternalUsers
                        SharingLinks = $entry.SharingLinks
                        LinkUrl = $entry.LinkUrl
                        HasExternalSharing = $hasExternal
                        ExpirationDateTime = $entry.ExpirationDateTime
                        CreatedDateTime = $entry.CreatedDateTime
                        LastModifiedDateTime = $entry.LastModifiedDateTime
                    }
                }
            }
            
            # Commit transaction
            $transaction.Commit()
            
            Write-Verbose "SQLite cached $($entries.Count) entries for site: $($Site.Name)"
            return $true
        }
        catch {
            # Rollback on error
            if ($transaction) {
                $transaction.Rollback()
            }
            throw
        }
        finally {
            if ($connection) {
                $connection.Close()
                $connection.Dispose()
            }
        }
    }
    catch {
        Write-Verbose "Failed to save SQLite cache for site: $($Site.Name) - $($_.Exception.Message)"
        return $false
    }
}

function Get-SQLiteCacheStatistics {
    <#
    .SYNOPSIS
        Returns statistics about the SQLite cache.
    #>
    if (-not $script:UseSQLite -or -not $script:SQLitePath) {
        return @{
            TotalSites      = 0
            TotalItems      = 0
            ExternalItems   = 0
            OldestCache     = $null
            NewestCache     = $null
            CacheSizeKB     = 0
        }
    }
    
    try {
        $statsQuery = @"
SELECT 
    COUNT(*) as site_count,
    COALESCE(SUM(item_count), 0) as total_items,
    COALESCE(SUM(external_count), 0) as external_items,
    MIN(cached_at) as oldest,
    MAX(cached_at) as newest
FROM sites
"@
        $stats = Invoke-SqliteQuery -DataSource $script:SQLitePath -Query $statsQuery
        
        # Get file size
        $fileSizeKB = 0
        if (Test-Path $script:SQLitePath) {
            $fileSizeKB = [math]::Round((Get-Item $script:SQLitePath).Length / 1KB, 2)
        }
        
        return @{
            TotalSites      = $stats.site_count
            TotalItems      = $stats.total_items
            ExternalItems   = $stats.external_items
            OldestCache     = if ($stats.oldest) { [DateTime]::Parse($stats.oldest) } else { $null }
            NewestCache     = if ($stats.newest) { [DateTime]::Parse($stats.newest) } else { $null }
            CacheSizeKB     = $fileSizeKB
        }
    }
    catch {
        Write-Verbose "Failed to get SQLite cache statistics: $($_.Exception.Message)"
        return @{
            TotalSites      = 0
            TotalItems      = 0
            ExternalItems   = 0
            OldestCache     = $null
            NewestCache     = $null
            CacheSizeKB     = 0
        }
    }
}

function Clear-SQLiteCache {
    <#
    .SYNOPSIS
        Clears all or specific site data from SQLite cache.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$SiteUrl
    )
    
    if (-not $script:UseSQLite -or -not $script:SQLitePath) {
        return
    }
    
    try {
        if ($SiteUrl) {
            # Delete specific site and its entries (cascade delete handles entries)
            $deleteQuery = "DELETE FROM sites WHERE site_url = @SiteUrl"
            Invoke-SqliteQuery -DataSource $script:SQLitePath -Query $deleteQuery -SqlParameters @{
                SiteUrl = $SiteUrl
            }
            Write-StatusMessage "Cleared SQLite cache for site: $SiteUrl" -Type Info
        }
        else {
            # Clear all data
            Invoke-SqliteQuery -DataSource $script:SQLitePath -Query "DELETE FROM report_entries"
            Invoke-SqliteQuery -DataSource $script:SQLitePath -Query "DELETE FROM sites"
            
            # Vacuum to reclaim space
            Invoke-SqliteQuery -DataSource $script:SQLitePath -Query "VACUUM"
            
            Write-StatusMessage "Cleared all SQLite cache data." -Type Info
        }
    }
    catch {
        Write-Warning "Failed to clear SQLite cache: $($_.Exception.Message)"
    }
}

function Close-SQLiteCache {
    <#
    .SYNOPSIS
        Closes SQLite connections and performs cleanup.
    #>
    if ($script:UseSQLite -and $script:SQLitePath) {
        try {
            # Force checkpoint to merge WAL file into main database
            Invoke-SqliteQuery -DataSource $script:SQLitePath -Query "PRAGMA wal_checkpoint(TRUNCATE);"
            Write-Verbose "SQLite cache checkpoint completed"
        }
        catch {
            # Ignore checkpoint errors
        }
    }
    
    $script:UseSQLite = $false
    $script:SQLitePath = $null
}

#endregion

#region Logging Functions

function Initialize-LogFile {
    <#
    .SYNOPSIS
        Initializes the log file for the current session with thread-safe mutex.
    .DESCRIPTION
        Creates the log directory, log file, and initializes a named mutex for
        thread-safe logging. The mutex ensures that concurrent writes from
        multiple threads or processes are serialized properly.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    
    if (-not (Test-Path $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
    
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $script:LogFile = Join-Path $Path "m365sharesreport_$timestamp.log"
    
    # Create a named mutex for thread-safe logging
    # Using a unique name based on the log file to allow multiple script instances with different log files
    $mutexName = "Global\M365SharesReport_" + [System.IO.Path]::GetFileNameWithoutExtension($script:LogFile)
    try {
        $script:LogMutex = [System.Threading.Mutex]::new($false, $mutexName)
        $script:LogMutexName = $mutexName
    }
    catch {
        # If mutex creation fails, fall back to a simpler approach
        Write-Warning "Failed to create logging mutex: $($_.Exception.Message). Logging may not be fully thread-safe."
        $script:LogMutex = $null
    }
    
    $script:LoggingEnabled = $true
    
    # Write header (using thread-safe write)
    $header = @"
================================================================================
Microsoft 365 Sharing Report - Log File
================================================================================
Started:    $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
Host:       $($env:COMPUTERNAME)
User:       $($env:USERNAME)
PowerShell: $($PSVersionTable.PSVersion)
Thread-Safe: $($null -ne $script:LogMutex)
Mutex Name: $mutexName
================================================================================

"@
    Write-LogContent -Content $header -IsNewFile
    
    return $script:LogFile
}

function Write-LogContent {
    <#
    .SYNOPSIS
        Thread-safe helper function to write content to the log file.
    .DESCRIPTION
        Uses a mutex to ensure thread-safe writes to the log file. This prevents
        race conditions when multiple threads attempt to write simultaneously.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Content,
        
        [Parameter(Mandatory = $false)]
        [switch]$IsNewFile
    )
    
    if (-not $script:LogFile) {
        return
    }
    
    $mutexAcquired = $false
    
    try {
        # Attempt to acquire the mutex with a timeout
        if ($script:LogMutex) {
            try {
                # Wait up to 5 seconds to acquire the mutex
                $mutexAcquired = $script:LogMutex.WaitOne(5000)
                
                if (-not $mutexAcquired) {
                    # Timeout waiting for mutex - write anyway with a warning
                    Write-Warning "Timeout acquiring log mutex. Writing without lock."
                }
            }
            catch [System.Threading.AbandonedMutexException] {
                # Another process abandoned the mutex - we now own it
                $mutexAcquired = $true
            }
            catch {
                # Mutex acquisition failed - proceed without lock
                Write-Verbose "Mutex acquisition error: $($_.Exception.Message)"
            }
        }
        
        # Write to the file
        if ($IsNewFile) {
            Set-Content -Path $script:LogFile -Value $Content -Encoding UTF8 -Force
        }
        else {
            Add-Content -Path $script:LogFile -Value $Content -Encoding UTF8
        }
    }
    catch {
        # Log file write failed - output to console as fallback
        Write-Warning "Failed to write to log file: $($_.Exception.Message)"
    }
    finally {
        # Release the mutex if we acquired it
        if ($mutexAcquired -and $script:LogMutex) {
            try {
                $script:LogMutex.ReleaseMutex()
            }
            catch {
                # Ignore release errors
            }
        }
    }
}

function Write-Log {
    <#
    .SYNOPSIS
        Writes a message to the log file with timestamp and severity level.
    .DESCRIPTION
        Thread-safe logging function that uses a mutex to prevent concurrent
        write conflicts. Supports multiple severity levels and optional error details.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        
        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'WARN', 'ERROR', 'DEBUG', 'SUCCESS')]
        [string]$Level = 'INFO',
        
        [Parameter(Mandatory = $false)]
        [string]$Context,
        
        [Parameter(Mandatory = $false)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )
    
    if (-not $script:LoggingEnabled -or -not $script:LogFile) {
        return
    }
    
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
    $threadId = [System.Threading.Thread]::CurrentThread.ManagedThreadId
    $contextStr = if ($Context) { "[$Context] " } else { "" }
    $logEntry = "[$timestamp] [T:$threadId] [$Level] $contextStr$Message"
    
    # If there's an error record, add detailed error info
    if ($ErrorRecord) {
        $logEntry += "`n  Exception: $($ErrorRecord.Exception.Message)"
        $logEntry += "`n  Category:  $($ErrorRecord.CategoryInfo.Category)"
        $logEntry += "`n  Target:    $($ErrorRecord.TargetObject)"
        if ($ErrorRecord.Exception.Response) {
            $logEntry += "`n  HTTP Status: $([int]$ErrorRecord.Exception.Response.StatusCode) $($ErrorRecord.Exception.Response.StatusCode)"
        }
        if ($ErrorRecord.ScriptStackTrace) {
            $logEntry += "`n  Stack Trace:`n$($ErrorRecord.ScriptStackTrace -replace '^', '    ')"
        }
    }
    
    # Use thread-safe write
    Write-LogContent -Content $logEntry
}

function Write-LogSummary {
    <#
    .SYNOPSIS
        Writes a summary section to the log file using thread-safe writing.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Stats
    )
    
    if (-not $script:LoggingEnabled -or -not $script:LogFile) {
        return
    }
    
    $summary = @"

================================================================================
Execution Summary
================================================================================
Completed:              $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
Sites Discovered:       $($Stats.SitesDiscovered)
Sites Processed (new):  $($Stats.SitesProcessed)
Sites From Cache:       $($Stats.SitesFromCache)
Items Found:            $($Stats.ItemsFound)
External Shares:        $($Stats.ExternalShares)
API Requests:           $($Stats.ApiRequests)
Errors Encountered:     $($Stats.Errors)
Warnings:               $($Stats.Warnings)
================================================================================
"@
    
    Write-LogContent -Content $summary
}

function Close-LogFile {
    <#
    .SYNOPSIS
        Finalizes the log file and disposes of the mutex.
    .DESCRIPTION
        Writes a footer to the log file and properly disposes of the mutex
        to release system resources.
    #>
    if (-not $script:LoggingEnabled -or -not $script:LogFile) {
        return
    }
    
    $footer = @"

================================================================================
Log file closed at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
================================================================================
"@
    Write-LogContent -Content $footer
    
    # Dispose of the mutex to release system resources
    if ($script:LogMutex) {
        try {
            $script:LogMutex.Dispose()
            $script:LogMutex = $null
        }
        catch {
            # Ignore disposal errors
        }
    }
    
    $script:LoggingEnabled = $false
}

# Statistics tracking for logging (legacy - kept for compatibility)
$script:LogStats = @{
    SitesDiscovered = 0
    SitesProcessed  = 0
    SitesFromCache  = 0
    ItemsFound      = 0
    ExternalShares  = 0
    ApiRequests     = 0
    Errors          = 0
    Warnings        = 0
}

#endregion

#region Atomic Progress Counters

<#
.SYNOPSIS
    Thread-safe atomic counters for progress tracking in concurrent operations.
.DESCRIPTION
    Uses System.Threading.Interlocked for lock-free atomic operations on counters.
    This enables safe counter updates from multiple threads without race conditions.
#>

class AtomicCounter {
    # Using [long] arrays because Interlocked requires reference types
    # Each counter is stored as element [0] of its array
    hidden [long[]] $Value
    [string] $Name
    
    AtomicCounter([string]$name) {
        $this.Name = $name
        $this.Value = [long[]]@(0)
    }
    
    AtomicCounter([string]$name, [long]$initialValue) {
        $this.Name = $name
        $this.Value = [long[]]@($initialValue)
    }
    
    [long] Increment() {
        return [System.Threading.Interlocked]::Increment([ref]$this.Value[0])
    }
    
    [long] Decrement() {
        return [System.Threading.Interlocked]::Decrement([ref]$this.Value[0])
    }
    
    [long] Add([long]$value) {
        return [System.Threading.Interlocked]::Add([ref]$this.Value[0], $value)
    }
    
    [long] Get() {
        return [System.Threading.Interlocked]::Read([ref]$this.Value[0])
    }
    
    [long] Reset() {
        return [System.Threading.Interlocked]::Exchange([ref]$this.Value[0], 0)
    }
    
    [long] Set([long]$value) {
        return [System.Threading.Interlocked]::Exchange([ref]$this.Value[0], $value)
    }
    
    [long] CompareExchange([long]$value, [long]$comparand) {
        return [System.Threading.Interlocked]::CompareExchange([ref]$this.Value[0], $value, $comparand)
    }
}

class ProgressCounters {
    [AtomicCounter] $SitesDiscovered
    [AtomicCounter] $SitesProcessed
    [AtomicCounter] $SitesFromCache
    [AtomicCounter] $SitesInProgress
    [AtomicCounter] $ItemsFound
    [AtomicCounter] $ExternalShares
    [AtomicCounter] $ApiRequests
    [AtomicCounter] $Errors
    [AtomicCounter] $Warnings
    [AtomicCounter] $ThrottleEvents
    [AtomicCounter] $RetryAttempts
    [datetime] $StartTime
    
    ProgressCounters() {
        $this.SitesDiscovered = [AtomicCounter]::new('SitesDiscovered')
        $this.SitesProcessed = [AtomicCounter]::new('SitesProcessed')
        $this.SitesFromCache = [AtomicCounter]::new('SitesFromCache')
        $this.SitesInProgress = [AtomicCounter]::new('SitesInProgress')
        $this.ItemsFound = [AtomicCounter]::new('ItemsFound')
        $this.ExternalShares = [AtomicCounter]::new('ExternalShares')
        $this.ApiRequests = [AtomicCounter]::new('ApiRequests')
        $this.Errors = [AtomicCounter]::new('Errors')
        $this.Warnings = [AtomicCounter]::new('Warnings')
        $this.ThrottleEvents = [AtomicCounter]::new('ThrottleEvents')
        $this.RetryAttempts = [AtomicCounter]::new('RetryAttempts')
        $this.StartTime = [datetime]::UtcNow
    }
    
    [hashtable] GetSnapshot() {
        return @{
            SitesDiscovered = $this.SitesDiscovered.Get()
            SitesProcessed  = $this.SitesProcessed.Get()
            SitesFromCache  = $this.SitesFromCache.Get()
            SitesInProgress = $this.SitesInProgress.Get()
            ItemsFound      = $this.ItemsFound.Get()
            ExternalShares  = $this.ExternalShares.Get()
            ApiRequests     = $this.ApiRequests.Get()
            Errors          = $this.Errors.Get()
            Warnings        = $this.Warnings.Get()
            ThrottleEvents  = $this.ThrottleEvents.Get()
            RetryAttempts   = $this.RetryAttempts.Get()
            ElapsedSeconds  = ([datetime]::UtcNow - $this.StartTime).TotalSeconds
        }
    }
    
    [void] Reset() {
        $this.SitesDiscovered.Reset()
        $this.SitesProcessed.Reset()
        $this.SitesFromCache.Reset()
        $this.SitesInProgress.Reset()
        $this.ItemsFound.Reset()
        $this.ExternalShares.Reset()
        $this.ApiRequests.Reset()
        $this.Errors.Reset()
        $this.Warnings.Reset()
        $this.ThrottleEvents.Reset()
        $this.RetryAttempts.Reset()
        $this.StartTime = [datetime]::UtcNow
    }
}

function Initialize-AtomicCounters {
    <#
    .SYNOPSIS
        Initializes the global atomic counters for thread-safe progress tracking.
    .DESCRIPTION
        Creates a new ProgressCounters instance with all counters initialized to zero.
        Should be called at the start of script execution.
    #>
    $script:AtomicCounters = [ProgressCounters]::new()
    Write-Verbose "Initialized atomic progress counters"
    return $script:AtomicCounters
}

function Get-AtomicCounters {
    <#
    .SYNOPSIS
        Returns the current atomic counters instance.
    #>
    if ($null -eq $script:AtomicCounters) {
        Initialize-AtomicCounters | Out-Null
    }
    return $script:AtomicCounters
}

function Get-ProgressSnapshot {
    <#
    .SYNOPSIS
        Returns a point-in-time snapshot of all progress counters.
    .DESCRIPTION
        Thread-safe method to get current values of all counters.
        Returns a hashtable that can be used for logging or display.
    #>
    $counters = Get-AtomicCounters
    return $counters.GetSnapshot()
}

function Sync-LogStatsFromCounters {
    <#
    .SYNOPSIS
        Synchronizes the legacy LogStats hashtable from atomic counters.
    .DESCRIPTION
        For backward compatibility with existing logging code, copies
        current counter values to the script:LogStats hashtable.
    #>
    $snapshot = Get-ProgressSnapshot
    $script:LogStats.SitesDiscovered = $snapshot.SitesDiscovered
    $script:LogStats.SitesProcessed = $snapshot.SitesProcessed
    $script:LogStats.SitesFromCache = $snapshot.SitesFromCache
    $script:LogStats.ItemsFound = $snapshot.ItemsFound
    $script:LogStats.ExternalShares = $snapshot.ExternalShares
    $script:LogStats.ApiRequests = $snapshot.ApiRequests
    $script:LogStats.Errors = $snapshot.Errors
    $script:LogStats.Warnings = $snapshot.Warnings
}

#endregion

#region Global Rate Limiter

<#
.SYNOPSIS
    Thread-safe global rate limiter for API request throttling.
.DESCRIPTION
    Implements a token bucket algorithm with mutex-based synchronization
    to control API request rates across multiple threads.
#>

class GlobalRateLimiter {
    # Configuration
    [int] $RequestsPerSecond
    [int] $BurstCapacity
    [int] $MinDelayMs
    
    # Token bucket state (using arrays for Interlocked operations)
    hidden [double[]] $AvailableTokens
    hidden [long[]] $LastRefillTimeTicks
    hidden [long[]] $TotalRequests
    hidden [long[]] $ThrottledRequests
    hidden [long[]] $TotalWaitTimeMs
    
    # Synchronization
    hidden [System.Threading.Mutex] $Mutex
    hidden [string] $MutexName
    hidden [bool] $Disposed
    
    GlobalRateLimiter([int]$requestsPerSecond, [int]$burstCapacity, [int]$minDelayMs) {
        $this.RequestsPerSecond = $requestsPerSecond
        $this.BurstCapacity = $burstCapacity
        $this.MinDelayMs = $minDelayMs
        
        # Initialize token bucket
        $this.AvailableTokens = [double[]]@($burstCapacity)
        $this.LastRefillTimeTicks = [long[]]@([datetime]::UtcNow.Ticks)
        $this.TotalRequests = [long[]]@(0)
        $this.ThrottledRequests = [long[]]@(0)
        $this.TotalWaitTimeMs = [long[]]@(0)
        
        # Create named mutex for cross-thread synchronization
        $this.MutexName = "Global\M365SharesReport_RateLimiter_" + [guid]::NewGuid().ToString("N").Substring(0, 8)
        try {
            $this.Mutex = [System.Threading.Mutex]::new($false, $this.MutexName)
        }
        catch {
            Write-Warning "Failed to create rate limiter mutex: $($_.Exception.Message)"
            $this.Mutex = $null
        }
        $this.Disposed = $false
    }
    
    hidden [void] RefillTokens() {
        $now = [datetime]::UtcNow.Ticks
        $lastRefill = [System.Threading.Interlocked]::Read([ref]$this.LastRefillTimeTicks[0])
        $elapsedTicks = $now - $lastRefill
        $elapsedSeconds = $elapsedTicks / [timespan]::TicksPerSecond
        
        if ($elapsedSeconds -gt 0) {
            $tokensToAdd = $elapsedSeconds * $this.RequestsPerSecond
            $currentTokens = $this.AvailableTokens[0]
            $newTokens = [math]::Min($this.BurstCapacity, $currentTokens + $tokensToAdd)
            $this.AvailableTokens[0] = $newTokens
            [System.Threading.Interlocked]::Exchange([ref]$this.LastRefillTimeTicks[0], $now) | Out-Null
        }
    }
    
    [int] WaitForToken() {
        if ($this.Disposed) {
            return 0
        }
        
        $waitTimeMs = 0
        $mutexAcquired = $false
        
        try {
            # Acquire mutex for thread-safe token management
            if ($this.Mutex) {
                try {
                    $mutexAcquired = $this.Mutex.WaitOne(10000)  # 10 second timeout
                }
                catch [System.Threading.AbandonedMutexException] {
                    $mutexAcquired = $true
                }
                catch {
                    # Proceed without mutex on error
                }
            }
            
            # Refill tokens based on elapsed time
            $this.RefillTokens()
            
            # Check if we have a token available
            if ($this.AvailableTokens[0] -ge 1.0) {
                # Consume a token
                $this.AvailableTokens[0] -= 1.0
            }
            else {
                # Calculate wait time until a token is available
                $tokensNeeded = 1.0 - $this.AvailableTokens[0]
                $waitTimeSeconds = $tokensNeeded / $this.RequestsPerSecond
                $waitTimeMs = [int]([math]::Ceiling($waitTimeSeconds * 1000))
                
                # Ensure minimum delay
                $waitTimeMs = [math]::Max($waitTimeMs, $this.MinDelayMs)
                
                # Track throttled request
                [System.Threading.Interlocked]::Increment([ref]$this.ThrottledRequests[0]) | Out-Null
            }
            
            # Always apply minimum delay
            if ($waitTimeMs -lt $this.MinDelayMs) {
                $waitTimeMs = $this.MinDelayMs
            }
            
            # Track statistics
            [System.Threading.Interlocked]::Increment([ref]$this.TotalRequests[0]) | Out-Null
            [System.Threading.Interlocked]::Add([ref]$this.TotalWaitTimeMs[0], $waitTimeMs) | Out-Null
        }
        finally {
            if ($mutexAcquired -and $this.Mutex) {
                try {
                    $this.Mutex.ReleaseMutex()
                }
                catch {
                    # Ignore release errors
                }
            }
        }
        
        # Perform the actual wait outside the mutex
        if ($waitTimeMs -gt 0) {
            Start-Sleep -Milliseconds $waitTimeMs
        }
        
        return $waitTimeMs
    }
    
    [hashtable] GetStatistics() {
        return @{
            TotalRequests     = [System.Threading.Interlocked]::Read([ref]$this.TotalRequests[0])
            ThrottledRequests = [System.Threading.Interlocked]::Read([ref]$this.ThrottledRequests[0])
            TotalWaitTimeMs   = [System.Threading.Interlocked]::Read([ref]$this.TotalWaitTimeMs[0])
            AvailableTokens   = $this.AvailableTokens[0]
            RequestsPerSecond = $this.RequestsPerSecond
            BurstCapacity     = $this.BurstCapacity
            MinDelayMs        = $this.MinDelayMs
        }
    }
    
    [void] Dispose() {
        if (-not $this.Disposed) {
            $this.Disposed = $true
            if ($this.Mutex) {
                try {
                    $this.Mutex.Dispose()
                    $this.Mutex = $null
                }
                catch {
                    # Ignore disposal errors
                }
            }
        }
    }
}

function Initialize-GlobalRateLimiter {
    <#
    .SYNOPSIS
        Initializes the global rate limiter for API throttling.
    .PARAMETER RequestsPerSecond
        Target requests per second (default: 10, safe for Graph API).
    .PARAMETER BurstCapacity
        Maximum burst capacity for token bucket (default: 20).
    .PARAMETER MinDelayMs
        Minimum delay between requests in milliseconds (default: 100).
    #>
    param(
        [Parameter(Mandatory = $false)]
        [int]$RequestsPerSecond = 10,
        
        [Parameter(Mandatory = $false)]
        [int]$BurstCapacity = 20,
        
        [Parameter(Mandatory = $false)]
        [int]$MinDelayMs = 100
    )
    
    # Dispose existing rate limiter if present
    if ($script:RateLimiter) {
        $script:RateLimiter.Dispose()
    }
    
    $script:RateLimiter = [GlobalRateLimiter]::new($RequestsPerSecond, $BurstCapacity, $MinDelayMs)
    Write-Verbose "Initialized global rate limiter: $RequestsPerSecond req/s, burst: $BurstCapacity, min delay: ${MinDelayMs}ms"
    
    return $script:RateLimiter
}

function Get-GlobalRateLimiter {
    <#
    .SYNOPSIS
        Returns the current global rate limiter instance.
    #>
    return $script:RateLimiter
}

function Wait-ForRateLimit {
    <#
    .SYNOPSIS
        Thread-safe function to wait for rate limit token before making an API request.
    .DESCRIPTION
        Blocks until a token is available from the global rate limiter.
        Returns the actual wait time in milliseconds.
    #>
    if ($null -eq $script:RateLimiter) {
        # Fall back to legacy delay if rate limiter not initialized
        return 0
    }
    
    return $script:RateLimiter.WaitForToken()
}

function Get-RateLimiterStatistics {
    <#
    .SYNOPSIS
        Returns statistics from the global rate limiter.
    #>
    if ($null -eq $script:RateLimiter) {
        return @{
            TotalRequests     = 0
            ThrottledRequests = 0
            TotalWaitTimeMs   = 0
            AvailableTokens   = 0
            RequestsPerSecond = 0
            BurstCapacity     = 0
            MinDelayMs        = 0
        }
    }
    
    return $script:RateLimiter.GetStatistics()
}

function Close-GlobalRateLimiter {
    <#
    .SYNOPSIS
        Disposes of the global rate limiter and releases resources.
    #>
    if ($script:RateLimiter) {
        $script:RateLimiter.Dispose()
        $script:RateLimiter = $null
    }
}

#endregion

#region Parallel Processing Infrastructure

<#
.SYNOPSIS
    Parallel site processing using Start-ThreadJob for controlled concurrency.
.DESCRIPTION
    Uses Start-ThreadJob from the ThreadJob module for efficient parallel processing.
    Thread jobs are lighter weight than background jobs and share the runspace pool.
    Combined with the global rate limiter, this enables parallel site processing
    while respecting API throttling limits.
#>

function Initialize-ParallelProcessing {
    <#
    .SYNOPSIS
        Initializes parallel processing infrastructure.
    .PARAMETER ThrottleLimit
        Maximum number of concurrent thread jobs.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [int]$ThrottleLimit = 5
    )
    
    $script:ParallelEnabled = $true
    $script:ParallelThrottleLimit = $ThrottleLimit
    
    # Initialize thread-safe queues for site work and results
    $script:SiteQueue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $script:ResultsQueue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    
    Write-Verbose "Parallel processing initialized: ThrottleLimit=$ThrottleLimit"
    Write-Log -Message "Parallel processing initialized with ThrottleLimit=$ThrottleLimit" -Level INFO -Context "Parallel"
    
    return $true
}

function Invoke-ParallelSiteProcessing {
    <#
    .SYNOPSIS
        Processes sites in parallel using Start-ThreadJob.
    .DESCRIPTION
        Submits site processing work as thread jobs with throttling.
        Collects results and handles errors gracefully.
    .PARAMETER Sites
        Array of sites to process.
    .PARAMETER ProcessingScriptBlock
        Script block that processes a single site and returns results.
    .PARAMETER ThrottleLimit
        Maximum concurrent jobs (default: 5).
    .PARAMETER UseCache
        Whether to check cache before processing.
    .PARAMETER CachePath
        Path to cache directory (for JSON cache).
    .PARAMETER CacheMaxAgeDays
        Maximum age for cache entries.
    .PARAMETER ExternalOnly
        Filter for external sharing only.
    .PARAMETER ItemsPerSite
        Maximum items to retrieve per site.
    .PARAMETER RequestDelayMs
        Delay between API requests.
    .PARAMETER MaxRetries
        Maximum retry attempts for throttled requests.
    .PARAMETER ThrottleRetryDelaySeconds
        Base delay for retry backoff.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [array]$Sites,
        
        [Parameter(Mandatory = $false)]
        [int]$ThrottleLimit = 5,
        
        [Parameter(Mandatory = $false)]
        [bool]$UseCache = $false,
        
        [Parameter(Mandatory = $false)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $false)]
        [int]$CacheMaxAgeDays = 7,
        
        [Parameter(Mandatory = $false)]
        [bool]$ExternalOnly = $false,
        
        [Parameter(Mandatory = $false)]
        [int]$ItemsPerSite = 1000,
        
        [Parameter(Mandatory = $false)]
        [int]$RequestDelayMs = 100,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxRetries = 3,
        
        [Parameter(Mandatory = $false)]
        [int]$ThrottleRetryDelaySeconds = 30,
        
        [Parameter(Mandatory = $false)]
        [bool]$UseSQLite = $false,
        
        [Parameter(Mandatory = $false)]
        [string]$SQLitePath
    )
    
    $jobs = @()
    $results = [System.Collections.Concurrent.ConcurrentBag[object]]::new()
    $processedCount = 0
    $fromCacheCount = 0
    $totalSites = $Sites.Count
    
    # Processing script block to run in each thread job
    $siteProcessingScript = {
        param(
            $Site,
            $UseCache,
            $CachePath,
            $CacheMaxAgeDays,
            $ExternalOnly,
            $ItemsPerSite,
            $RequestDelayMs,
            $MaxRetries,
            $ThrottleRetryDelaySeconds,
            $UseSQLite,
            $SQLitePath
        )
        
        $result = @{
            SiteUrl       = $Site.WebUrl
            SiteName      = $Site.Name
            FromCache     = $false
            Entries       = @()
            Error         = $null
            ItemCount     = 0
            ExternalCount = 0
        }
        
        try {
            # Note: In thread jobs, we need to re-establish module context
            # The main Graph connection is shared, but we need to be careful with API calls
            
            # Check SQLite cache first if enabled
            if ($UseSQLite -and $SQLitePath) {
                Import-Module PSSQLite -ErrorAction SilentlyContinue
                
                $cutoffDate = (Get-Date).AddDays(-$CacheMaxAgeDays).ToString("o")
                $siteQuery = "SELECT * FROM sites WHERE site_url = @SiteUrl AND cached_at > @CutoffDate"
                $cachedSite = Invoke-SqliteQuery -DataSource $SQLitePath -Query $siteQuery -SqlParameters @{
                    SiteUrl = $Site.WebUrl
                    CutoffDate = $cutoffDate
                } -ErrorAction SilentlyContinue
                
                if ($cachedSite) {
                    # Get cached entries
                    $entriesQuery = "SELECT * FROM report_entries WHERE site_url = @SiteUrl"
                    $cachedEntries = Invoke-SqliteQuery -DataSource $SQLitePath -Query $entriesQuery -SqlParameters @{
                        SiteUrl = $Site.WebUrl
                    } -ErrorAction SilentlyContinue
                    
                    if ($cachedEntries) {
                        $entries = foreach ($e in $cachedEntries) {
                            [PSCustomObject]@{
                                SiteName             = $e.site_name
                                SiteUrl              = $e.site_url
                                SiteType             = $e.site_type
                                ResourceType         = $e.resource_type
                                ResourceName         = $e.resource_name
                                ResourcePath         = $e.resource_path
                                ResourceUrl          = $e.resource_url
                                PermissionId         = $e.permission_id
                                PermissionRoles      = $e.permission_roles
                                InternalUsers        = $e.internal_users
                                Groups               = $e.groups
                                ExternalUsers        = $e.external_users
                                SharingLinks         = $e.sharing_links
                                LinkUrl              = $e.link_url
                                HasExternalSharing   = $e.has_external_sharing -eq 1
                                ExpirationDateTime   = $e.expiration_datetime
                                CreatedDateTime      = $e.created_datetime
                                LastModifiedDateTime = $e.last_modified_datetime
                            }
                        }
                        
                        if ($ExternalOnly) {
                            $entries = $entries | Where-Object { $_.HasExternalSharing }
                        }
                        
                        $result.FromCache = $true
                        $result.Entries = @($entries)
                        $result.ItemCount = $result.Entries.Count
                        $result.ExternalCount = ($result.Entries | Where-Object { $_.HasExternalSharing }).Count
                        
                        return $result
                    }
                }
            }
            # Check JSON cache if enabled and SQLite not used
            elseif ($UseCache -and $CachePath -and -not $UseSQLite) {
                # Generate cache key
                $bytes = [System.Text.Encoding]::UTF8.GetBytes($Site.WebUrl.ToLower())
                $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
                $hashString = [System.BitConverter]::ToString($hash).Replace("-", "").Substring(0, 16)
                $urlParts = $Site.WebUrl -split "/"
                $siteName = $urlParts[-1] -replace "[^a-zA-Z0-9]", ""
                if ($siteName.Length -gt 20) { $siteName = $siteName.Substring(0, 20) }
                $cacheKey = "${siteName}_${hashString}"
                $cacheFile = Join-Path $CachePath "sites" "$cacheKey.json"
                
                if (Test-Path $cacheFile) {
                    $cacheContent = Get-Content $cacheFile -Raw | ConvertFrom-Json
                    $cacheDate = [DateTime]::Parse($cacheContent.CachedAt)
                    $cacheAge = (Get-Date) - $cacheDate
                    
                    if ($cacheAge.TotalDays -le $CacheMaxAgeDays -and $cacheContent.ReportEntries) {
                        $entries = @($cacheContent.ReportEntries)
                        
                        if ($ExternalOnly) {
                            $entries = $entries | Where-Object { $_.HasExternalSharing -eq $true -or $_.HasExternalSharing -eq "True" }
                        }
                        
                        $result.FromCache = $true
                        $result.Entries = @($entries)
                        $result.ItemCount = $result.Entries.Count
                        $result.ExternalCount = ($entries | Where-Object { $_.HasExternalSharing -eq $true -or $_.HasExternalSharing -eq "True" }).Count
                        
                        return $result
                    }
                }
            }
            
            # If not from cache, indicate that API processing is needed
            # The actual API calls will happen in the main thread to avoid Graph session issues
            $result.NeedsProcessing = $true
            return $result
        }
        catch {
            $result.Error = $_.Exception.Message
            return $result
        }
    }
    
    Write-StatusMessage "Starting parallel site processing (ThrottleLimit: $ThrottleLimit)..." -Type Progress
    
    # Submit jobs in batches to respect throttle limit
    $siteIndex = 0
    $activeJobs = @()
    
    while ($siteIndex -lt $totalSites -or $activeJobs.Count -gt 0) {
        # Submit new jobs up to throttle limit
        while ($activeJobs.Count -lt $ThrottleLimit -and $siteIndex -lt $totalSites) {
            $site = $Sites[$siteIndex]
            
            # Update progress counter
            if ($script:AtomicCounters) {
                $script:AtomicCounters.SitesInProgress.Increment() | Out-Null
            }
            
            $job = Start-ThreadJob -ScriptBlock $siteProcessingScript -ArgumentList @(
                $site,
                $UseCache,
                $CachePath,
                $CacheMaxAgeDays,
                $ExternalOnly,
                $ItemsPerSite,
                $RequestDelayMs,
                $MaxRetries,
                $ThrottleRetryDelaySeconds,
                $UseSQLite,
                $SQLitePath
            ) -ThrottleLimit $ThrottleLimit
            
            $activeJobs += @{
                Job = $job
                Site = $site
                Index = $siteIndex
            }
            
            $siteIndex++
        }
        
        # Check for completed jobs
        $completedJobs = @()
        foreach ($jobInfo in $activeJobs) {
            if ($jobInfo.Job.State -in @('Completed', 'Failed', 'Stopped')) {
                $completedJobs += $jobInfo
            }
        }
        
        # Process completed jobs
        foreach ($completedJob in $completedJobs) {
            $jobResult = Receive-Job -Job $completedJob.Job -ErrorAction SilentlyContinue
            Remove-Job -Job $completedJob.Job -Force -ErrorAction SilentlyContinue
            
            $activeJobs = @($activeJobs | Where-Object { $_.Job.Id -ne $completedJob.Job.Id })
            $processedCount++
            
            # Update progress
            $percentComplete = [math]::Round(($processedCount / $totalSites) * 100, 1)
            Write-Progress -Activity "Processing Sites (Parallel)" -Status "$processedCount of $totalSites - $($completedJob.Site.Name)" -PercentComplete $percentComplete
            
            if ($jobResult) {
                if ($jobResult.FromCache) {
                    $fromCacheCount++
                    if ($script:AtomicCounters) {
                        $script:AtomicCounters.SitesFromCache.Increment() | Out-Null
                    }
                }
                
                if ($jobResult.Error) {
                    Write-Log -Message "Error processing site $($completedJob.Site.Name): $($jobResult.Error)" -Level ERROR -Context "Parallel"
                    if ($script:AtomicCounters) {
                        $script:AtomicCounters.Errors.Increment() | Out-Null
                    }
                }
                
                # Add to results
                $null = $results.Add($jobResult)
            }
            
            # Update counters
            if ($script:AtomicCounters) {
                $script:AtomicCounters.SitesInProgress.Decrement() | Out-Null
                $script:AtomicCounters.SitesProcessed.Increment() | Out-Null
            }
        }
        
        # Small delay to prevent CPU spin
        if ($activeJobs.Count -gt 0) {
            Start-Sleep -Milliseconds 50
        }
    }
    
    Write-Progress -Activity "Processing Sites (Parallel)" -Completed
    
    # Return aggregated results
    return @{
        Results = $results.ToArray()
        ProcessedCount = $processedCount
        FromCacheCount = $fromCacheCount
        SitesNeedingApiProcessing = @($results.ToArray() | Where-Object { $_.NeedsProcessing })
    }
}

function Stop-ParallelProcessing {
    <#
    .SYNOPSIS
        Stops all running parallel jobs and cleans up resources.
    #>
    # Get all thread jobs and stop them
    Get-Job | Where-Object { $_.PSJobTypeName -eq 'ThreadJob' } | Stop-Job -PassThru | Remove-Job -Force
    
    $script:ParallelEnabled = $false
    $script:SiteQueue = $null
    $script:ResultsQueue = $null
    
    Write-Verbose "Parallel processing stopped and cleaned up"
}

#endregion

#region Rate Limiting Functions (Legacy + Enhanced)

# Script-level tracking for rate limiting (legacy compatibility)
$script:LastRequestTime = $null
$script:RequestCount = 0

function Add-RequestDelay {
    <#
    .SYNOPSIS
        Adds a delay between API requests to prevent throttling.
    .DESCRIPTION
        Uses the global rate limiter if available, otherwise falls back to simple delay.
        Updates both legacy counters and atomic counters for compatibility.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [int]$DelayMs = 100
    )
    
    # Use global rate limiter if available
    if ($script:RateLimiter) {
        $actualWait = Wait-ForRateLimit
        Write-Verbose "Rate limiter wait: ${actualWait}ms"
    }
    elseif ($DelayMs -gt 0) {
        # Fall back to simple delay
        Start-Sleep -Milliseconds $DelayMs
    }
    
    # Update legacy tracking
    $script:LastRequestTime = Get-Date
    $script:RequestCount++
    
    # Update atomic counter
    if ($script:AtomicCounters) {
        $script:AtomicCounters.ApiRequests.Increment() | Out-Null
    }
}

function Invoke-GraphRequestWithRetry {
    <#
    .SYNOPSIS
        Invokes a Graph API request with retry logic for throttling (429) errors.
    .DESCRIPTION
        Wraps Graph API calls with automatic retry on 429 (Too Many Requests) errors.
        Uses exponential backoff with the Retry-After header when provided.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxRetries = 3,
        
        [Parameter(Mandatory = $false)]
        [int]$BaseRetryDelaySeconds = 30,
        
        [Parameter(Mandatory = $false)]
        [int]$RequestDelayMs = 100,
        
        [Parameter(Mandatory = $false)]
        [string]$OperationName = "Graph API request"
    )
    
    $retryCount = 0
    $success = $false
    $result = $null
    
    while (-not $success -and $retryCount -le $MaxRetries) {
        try {
            # Add delay before request
            Add-RequestDelay -DelayMs $RequestDelayMs
            
            # Execute the script block
            $result = & $ScriptBlock
            $success = $true
        }
        catch {
            $errorMessage = $_.Exception.Message
            $statusCode = $null
            
            # Try to extract status code from different exception types
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }
            elseif ($errorMessage -match "429" -or $errorMessage -match "Too Many Requests") {
                $statusCode = 429
            }
            elseif ($errorMessage -match "503" -or $errorMessage -match "Service Unavailable") {
                $statusCode = 503
            }
            elseif ($errorMessage -match "504" -or $errorMessage -match "Gateway Timeout") {
                $statusCode = 504
            }
            
            # Check if this is a retryable error
            $isRetryable = $statusCode -in @(429, 503, 504)
            
            if ($isRetryable -and $retryCount -lt $MaxRetries) {
                $retryCount++
                
                # Calculate delay - use Retry-After header if available, otherwise exponential backoff
                $retryDelay = $BaseRetryDelaySeconds
                
                if ($_.Exception.Response -and $_.Exception.Response.Headers) {
                    $retryAfter = $_.Exception.Response.Headers["Retry-After"]
                    if ($retryAfter) {
                        $retryDelay = [int]$retryAfter
                    }
                }
                else {
                    # Exponential backoff: 30s, 60s, 120s
                    $retryDelay = $BaseRetryDelaySeconds * [math]::Pow(2, $retryCount - 1)
                }
                
                Write-StatusMessage "$OperationName throttled (HTTP $statusCode). Retry $retryCount of $MaxRetries in $retryDelay seconds..." -Type Warning
                
                # Track throttle events in atomic counters
                if ($script:AtomicCounters) {
                    $script:AtomicCounters.ThrottleEvents.Increment() | Out-Null
                    $script:AtomicCounters.RetryAttempts.Increment() | Out-Null
                }
                
                Start-Sleep -Seconds $retryDelay
            }
            else {
                # Not retryable or max retries exceeded
                if ($script:AtomicCounters) {
                    $script:AtomicCounters.Errors.Increment() | Out-Null
                }
                throw $_
            }
        }
    }
    
    return $result
}

function Get-RateLimitStatus {
    <#
    .SYNOPSIS
        Returns the current rate limiting status for diagnostics.
    .DESCRIPTION
        Returns combined statistics from both legacy tracking and the global rate limiter.
    #>
    $result = @{
        TotalRequests   = $script:RequestCount
        LastRequestTime = $script:LastRequestTime
    }
    
    # Add atomic counter data if available
    if ($script:AtomicCounters) {
        $result.AtomicApiRequests = $script:AtomicCounters.ApiRequests.Get()
        $result.ThrottleEvents = $script:AtomicCounters.ThrottleEvents.Get()
        $result.RetryAttempts = $script:AtomicCounters.RetryAttempts.Get()
    }
    
    # Add rate limiter statistics if available
    if ($script:RateLimiter) {
        $limiterStats = Get-RateLimiterStatistics
        $result.RateLimiter = $limiterStats
    }
    
    return $result
}

#endregion

#region CSV Import Functions

function Import-CacheFromCsv {
    <#
    .SYNOPSIS
        Imports existing CSV report data into the cache (JSON or SQLite).
    .DESCRIPTION
        Reads a previously exported CSV report and imports the data into the active cache.
        Supports both JSON file-based cache and SQLite cache depending on which is enabled.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CsvPath,
        
        [Parameter(Mandatory = $false)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $false)]
        [switch]$UseSQLite
    )
    
    # Determine which cache to use (SQLite takes priority if enabled globally)
    $usesSQLiteCache = $UseSQLite -or $script:UseSQLite
    
    # Validate parameters based on cache type
    if (-not $usesSQLiteCache -and -not $CachePath) {
        Write-StatusMessage "CachePath is required when not using SQLite cache." -Type Error
        return $false
    }
    
    if (-not (Test-Path $CsvPath)) {
        Write-StatusMessage "CSV file not found: $CsvPath" -Type Error
        return $false
    }
    
    $cacheType = if ($usesSQLiteCache) { "SQLite" } else { "JSON" }
    Write-StatusMessage "Importing cache from CSV: $CsvPath (Target: $cacheType cache)" -Type Progress
    
    try {
        $csvData = Import-Csv $CsvPath
        
        if ($csvData.Count -eq 0) {
            Write-StatusMessage "CSV file is empty." -Type Warning
            return $false
        }
        
        # Group by site
        $siteGroups = $csvData | Group-Object -Property SiteUrl
        
        Write-StatusMessage "Found $($siteGroups.Count) unique sites in CSV." -Type Info
        
        $importedCount = 0
        
        foreach ($group in $siteGroups) {
            $siteUrl = $group.Name
            $entries = $group.Group
            
            # Create a synthetic site object from CSV data
            $firstEntry = $entries[0]
            $site = [PSCustomObject]@{
                Id         = $null  # Not available from CSV
                Name       = $firstEntry.SiteName
                WebUrl     = $firstEntry.SiteUrl
                IsOneDrive = $firstEntry.SiteType -eq "OneDrive"
                DriveId    = $null  # Not available from CSV
            }
            
            # Convert CSV entries back to report format
            $reportEntries = $entries | ForEach-Object {
                [PSCustomObject]@{
                    SiteName             = $_.SiteName
                    SiteUrl              = $_.SiteUrl
                    SiteType             = $_.SiteType
                    ResourceType         = $_.ResourceType
                    ResourceName         = $_.ResourceName
                    ResourcePath         = $_.ResourcePath
                    ResourceUrl          = $_.ResourceUrl
                    PermissionId         = $_.PermissionId
                    PermissionRoles      = $_.PermissionRoles
                    InternalUsers        = $_.InternalUsers
                    Groups               = $_.Groups
                    ExternalUsers        = $_.ExternalUsers
                    SharingLinks         = $_.SharingLinks
                    LinkUrl              = $_.LinkUrl
                    HasExternalSharing   = $_.HasExternalSharing
                    ExpirationDateTime   = $_.ExpirationDateTime
                    CreatedDateTime      = $_.CreatedDateTime
                    LastModifiedDateTime = $_.LastModifiedDateTime
                }
            }
            
            # Save to appropriate cache type
            $saveSuccess = $false
            if ($usesSQLiteCache) {
                $saveSuccess = Save-SQLiteSiteCacheData -Site $site -ReportEntries @($reportEntries)
            }
            else {
                $saveSuccess = Save-SiteCacheData -CachePath $CachePath -Site $site -ReportEntries @($reportEntries)
            }
            
            if ($saveSuccess) {
                $importedCount++
            }
        }
        
        Write-StatusMessage "Successfully imported $importedCount sites into $cacheType cache." -Type Success
        return $true
    }
    catch {
        Write-StatusMessage "Failed to import CSV: $($_.Exception.Message)" -Type Error
        return $false
    }
}

function Get-AllCachedReportData {
    <#
    .SYNOPSIS
        Retrieves all cached report entries.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$CachePath,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxAgeDays = 7
    )
    
    $siteCachePath = Join-Path $CachePath "sites"
    $allEntries = @()
    
    if (-not (Test-Path $siteCachePath)) {
        return $allEntries
    }
    
    $cacheFiles = Get-ChildItem $siteCachePath -Filter "*.json"
    
    foreach ($file in $cacheFiles) {
        try {
            $content = Get-Content $file.FullName -Raw | ConvertFrom-Json
            
            # Check cache age
            $cacheDate = [DateTime]::Parse($content.CachedAt)
            $cacheAge = (Get-Date) - $cacheDate
            
            if ($cacheAge.TotalDays -le $MaxAgeDays) {
                foreach ($entry in $content.ReportEntries) {
                    $allEntries += [PSCustomObject]$entry
                }
            }
        }
        catch {
            Write-Verbose "Failed to read cache file: $($file.Name)"
        }
    }
    
    return $allEntries
}

#endregion

#region Filter Functions

function Test-EntryMatchesUserFilter {
    <#
    .SYNOPSIS
        Tests if a report entry matches the user email filter.
    .DESCRIPTION
        Checks if the specified user email appears in any of the entry's user fields:
        - InternalUsers
        - ExternalUsers  
        - SharingLinks (for link recipients)
        Supports wildcard patterns (e.g., "*@contoso.com").
    #>
    param(
        [Parameter(Mandatory = $true)]
        $Entry,
        
        [Parameter(Mandatory = $true)]
        [string]$UserEmailFilter
    )
    
    # If no filter, all entries match
    if ([string]::IsNullOrWhiteSpace($UserEmailFilter)) {
        return $true
    }
    
    # Get user fields from the entry (handle both object and hashtable formats)
    $internalUsers = if ($Entry -is [hashtable]) { $Entry['InternalUsers'] } else { $Entry.InternalUsers }
    $externalUsers = if ($Entry -is [hashtable]) { $Entry['ExternalUsers'] } else { $Entry.ExternalUsers }
    $sharingLinks = if ($Entry -is [hashtable]) { $Entry['SharingLinks'] } else { $Entry.SharingLinks }
    
    # Check InternalUsers field
    if ($internalUsers) {
        $emails = $internalUsers -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        foreach ($email in $emails) {
            if ($email -like $UserEmailFilter) {
                return $true
            }
        }
    }
    
    # Check ExternalUsers field
    if ($externalUsers) {
        $emails = $externalUsers -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        foreach ($email in $emails) {
            if ($email -like $UserEmailFilter) {
                return $true
            }
        }
    }
    
    # Check SharingLinks field (may contain email addresses in sharing link info)
    if ($sharingLinks) {
        # SharingLinks may be formatted as "type: scope (email)" or similar
        if ($sharingLinks -like "*$UserEmailFilter*") {
            return $true
        }
        # Also check if it matches the pattern directly
        $linkParts = $sharingLinks -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        foreach ($part in $linkParts) {
            # Extract email from patterns like "view: organization (user@domain.com)"
            if ($part -match '\(([^)]+@[^)]+)\)') {
                $extractedEmail = $matches[1]
                if ($extractedEmail -like $UserEmailFilter) {
                    return $true
                }
            }
        }
    }
    
    return $false
}

#endregion

#region Helper Functions

function Write-StatusMessage {
    <#
    .SYNOPSIS
        Writes formatted status messages to the console.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        
        [Parameter(Mandatory = $false)]
        [ValidateSet('Info', 'Success', 'Warning', 'Error', 'Progress')]
        [string]$Type = 'Info'
    )
    
    $colors = @{
        'Info'     = 'Cyan'
        'Success'  = 'Green'
        'Warning'  = 'Yellow'
        'Error'    = 'Red'
        'Progress' = 'White'
    }
    
    $prefixes = @{
        'Info'     = '[INFO]'
        'Success'  = '[✓]'
        'Warning'  = '[⚠]'
        'Error'    = '[✗]'
        'Progress' = '[...]'
    }
    
    Write-Host "$($prefixes[$Type]) $Message" -ForegroundColor $colors[$Type]
}

function Test-RequiredModules {
    <#
    .SYNOPSIS
        Validates that all required Microsoft Graph modules are installed.
    #>
    Write-StatusMessage "Checking required PowerShell modules..." -Type Info
    
    $missingModules = @()
    
    foreach ($module in $script:RequiredModules) {
        if (Get-Module -ListAvailable -Name $module) {
            Write-Verbose "Module '$module' is installed."
        }
        else {
            $missingModules += $module
            Write-StatusMessage "Module '$module' is NOT installed." -Type Warning
        }
    }
    
    if ($missingModules.Count -gt 0) {
        Write-StatusMessage "Missing modules detected. Install them with:" -Type Warning
        foreach ($module in $missingModules) {
            Write-Host "  Install-Module -Name $module -Scope CurrentUser" -ForegroundColor Gray
        }
        return $false
    }
    
    Write-StatusMessage "All required modules are installed." -Type Success
    return $true
}

function Connect-ToMicrosoftGraph {
    <#
    .SYNOPSIS
        Establishes connection to Microsoft Graph with required scopes.
        Supports both interactive (delegated) and app-only (application) authentication.
    #>
    param(
        [string]$AppClientId,
        [string]$AppTenantId,
        [string]$AppCertThumbprint,
        [string]$AppClientSecret
    )
    
    Write-StatusMessage "Connecting to Microsoft Graph..." -Type Info
    
    # Determine authentication method
    $useAppAuth = $AppClientId -and $AppTenantId -and ($AppCertThumbprint -or $AppClientSecret)
    
    if ($useAppAuth) {
        Write-StatusMessage "Using app-only (application) authentication..." -Type Info
    }
    else {
        Write-StatusMessage "Using interactive (delegated) authentication..." -Type Info
    }
    
    try {
        # Check if already connected appropriately
        $context = Get-MgContext
        
        if ($context) {
            $isAppContext = $context.AuthType -eq "AppOnly"
            
            # If we need app auth but have delegated, or vice versa, reconnect
            if ($useAppAuth -ne $isAppContext) {
                Write-StatusMessage "Switching authentication method..." -Type Info
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                $context = $null
            }
            elseif ($context.Account -or $context.AppName) {
                # Check if we have required scopes (for delegated) or just accept app auth
                if ($useAppAuth) {
                    Write-StatusMessage "Already connected with app-only authentication." -Type Success
                    Write-StatusMessage "  App: $($context.AppName)" -Type Info
                    Write-StatusMessage "  Tenant: $($context.TenantId)" -Type Info
                    return $true
                }
                else {
                    $hasAllScopes = $true
                    foreach ($scope in $script:GraphScopes) {
                        if ($context.Scopes -notcontains $scope) {
                            $hasAllScopes = $false
                            Write-Verbose "Missing scope: $scope"
                            break
                        }
                    }
                    
                    if ($hasAllScopes) {
                        Write-StatusMessage "Already connected to Microsoft Graph." -Type Success
                        Write-StatusMessage "  Account: $($context.Account)" -Type Info
                        Write-StatusMessage "  Tenant: $($context.TenantId)" -Type Info
                        return $true
                    }
                    else {
                        Write-StatusMessage "Reconnecting with additional scopes..." -Type Info
                        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                    }
                }
            }
        }
        
        # Connect based on authentication method
        if ($useAppAuth) {
            if ($AppCertThumbprint) {
                # Certificate-based authentication (more secure)
                Write-StatusMessage "Authenticating with certificate..." -Type Progress
                Connect-MgGraph -ClientId $AppClientId -TenantId $AppTenantId -CertificateThumbprint $AppCertThumbprint -NoWelcome -ErrorAction Stop
            }
            elseif ($AppClientSecret) {
                # Client secret authentication
                Write-StatusMessage "Authenticating with client secret..." -Type Progress
                $secureSecret = ConvertTo-SecureString -String $AppClientSecret -AsPlainText -Force
                $credential = New-Object System.Management.Automation.PSCredential($AppClientId, $secureSecret)
                Connect-MgGraph -ClientSecretCredential $credential -TenantId $AppTenantId -NoWelcome -ErrorAction Stop
            }
        }
        else {
            # Interactive delegated authentication
            Connect-MgGraph -Scopes $script:GraphScopes -NoWelcome -ErrorAction Stop
        }
        
        # Verify connection was successful
        $context = Get-MgContext
        
        if (-not $context) {
            Write-StatusMessage "Failed to establish Microsoft Graph connection. Please try again." -Type Error
            return $false
        }
        
        if ($useAppAuth) {
            Write-StatusMessage "Connected successfully with app-only authentication!" -Type Success
            Write-StatusMessage "  App: $($context.AppName)" -Type Info
            Write-StatusMessage "  Tenant: $($context.TenantId)" -Type Info
        }
        else {
            if (-not $context.Account) {
                Write-StatusMessage "Failed to establish Microsoft Graph connection. Please try again." -Type Error
                return $false
            }
            Write-StatusMessage "Connected successfully!" -Type Success
            Write-StatusMessage "  Account: $($context.Account)" -Type Info
            Write-StatusMessage "  Tenant: $($context.TenantId)" -Type Info
        }
        
        return $true
    }
    catch {
        Write-StatusMessage "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Type Error
        
        if ($_.Exception.Message -like "*canceled*" -or $_.Exception.Message -like "*cancelled*") {
            Write-StatusMessage "Authentication was canceled by user. Please run the script again and complete the sign-in." -Type Warning
        }
        elseif ($_.Exception.Message -like "*AADSTS*") {
            Write-StatusMessage "Azure AD authentication error. Check your credentials and permissions." -Type Warning
        }
        elseif ($_.Exception.Message -like "*certificate*") {
            Write-StatusMessage "Certificate error. Ensure the certificate is installed in your certificate store." -Type Warning
            Write-StatusMessage "  Expected location: Cert:\CurrentUser\My\$AppCertThumbprint" -Type Info
        }
        elseif ($_.Exception.Message -like "*secret*" -or $_.Exception.Message -like "*credential*") {
            Write-StatusMessage "Client secret error. Verify your client secret is correct and not expired." -Type Warning
        }
        
        return $false
    }
}

function Get-UserEmailFromId {
    <#
    .SYNOPSIS
        Retrieves user email address from Azure AD user ID with caching.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserId
    )
    
    # Check cache first
    if ($script:UserCache.ContainsKey($UserId)) {
        return $script:UserCache[$UserId]
    }
    
    try {
        $user = Get-MgUser -UserId $UserId -Property "id,displayName,mail,userPrincipalName" -ErrorAction SilentlyContinue
        
        if ($user) {
            $email = if ($user.Mail) { $user.Mail } else { $user.UserPrincipalName }
            $result = @{
                Email       = $email
                DisplayName = $user.DisplayName
                IsExternal  = $user.UserPrincipalName -like "*#EXT#*"
            }
            $script:UserCache[$UserId] = $result
            return $result
        }
    }
    catch {
        Write-Verbose "Could not resolve user ID: $UserId - $($_.Exception.Message)"
    }
    
    $result = @{
        Email       = $UserId
        DisplayName = "Unknown"
        IsExternal  = $false
    }
    $script:UserCache[$UserId] = $result
    return $result
}

function Get-GroupInfoFromId {
    <#
    .SYNOPSIS
        Retrieves group information from Azure AD group ID with caching.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$GroupId
    )
    
    # Check cache first
    if ($script:GroupCache.ContainsKey($GroupId)) {
        return $script:GroupCache[$GroupId]
    }
    
    try {
        $group = Get-MgGroup -GroupId $GroupId -Property "id,displayName,mail,groupTypes" -ErrorAction SilentlyContinue
        
        if ($group) {
            $result = @{
                Name        = $group.DisplayName
                Email       = $group.Mail
                GroupTypes  = ($group.GroupTypes -join ", ")
            }
            $script:GroupCache[$GroupId] = $result
            return $result
        }
    }
    catch {
        Write-Verbose "Could not resolve group ID: $GroupId - $($_.Exception.Message)"
    }
    
    $result = @{
        Name       = "Unknown Group"
        Email      = $GroupId
        GroupTypes = ""
    }
    $script:GroupCache[$GroupId] = $result
    return $result
}

function Get-AllSharePointSites {
    <#
    .SYNOPSIS
        Retrieves all SharePoint sites in the tenant, optionally filtered by name pattern or user email.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [bool]$IncludeOneDrive = $true,
        
        [Parameter(Mandatory = $false)]
        [bool]$IncludeSharePoint = $true,
        
        [Parameter(Mandatory = $false)]
        [int]$Limit = 0,
        
        [Parameter(Mandatory = $false)]
        [string]$SiteNameFilter = $null,
        
        [Parameter(Mandatory = $false)]
        [string]$UserEmailFilter = $null
    )
    
    $filterMsg = if ($SiteNameFilter) { " (filtering by name: '$SiteNameFilter')" } else { "" }
    if ($UserEmailFilter -and $IncludeOneDrive) { $filterMsg += " (OneDrive for: '$UserEmailFilter')" }
    Write-StatusMessage "Retrieving SharePoint and OneDrive sites$filterMsg..." -Type Progress
    
    $allSites = @()
    
    try {
        # Method 1: Search for all SharePoint sites using wildcard search
        # This is the most reliable way to enumerate sites in Microsoft Graph
        Write-Verbose "Searching for SharePoint sites..."
        
        $searchResults = Get-MgSite -Search "*" -Property "id,name,displayName,webUrl,isPersonalSite,createdDateTime,lastModifiedDateTime" -ErrorAction SilentlyContinue
        
        if ($searchResults) {
            foreach ($site in $searchResults) {
                $isOneDrive = $site.IsPersonalSite -or $site.WebUrl -like "*-my.sharepoint.com/personal/*"
                
                # Filter based on parameters
                if ($isOneDrive -and -not $IncludeOneDrive) { continue }
                if (-not $isOneDrive -and -not $IncludeSharePoint) { continue }
                
                # Get site name for filtering
                $siteName = if ($site.DisplayName) { $site.DisplayName } else { $site.Name }
                
                # Apply site name filter if specified
                if ($SiteNameFilter -and $siteName -notlike $SiteNameFilter) { continue }
                
                $allSites += [PSCustomObject]@{
                    Id           = $site.Id
                    Name         = $siteName
                    WebUrl       = $site.WebUrl
                    IsOneDrive   = $isOneDrive
                    Created      = $site.CreatedDateTime
                    LastModified = $site.LastModifiedDateTime
                }
                
                # Check limit
                if ($Limit -gt 0 -and $allSites.Count -ge $Limit) {
                    Write-StatusMessage "Site limit ($Limit) reached." -Type Info
                    break
                }
            }
        }
        
        # Method 2: If search didn't return results, try getting sites from groups
        if ($allSites.Count -eq 0 -and $IncludeSharePoint) {
            Write-Verbose "Search returned no results, trying to enumerate sites via Groups..."
            Write-StatusMessage "Enumerating sites via Microsoft 365 Groups..." -Type Progress
            
            $groups = Get-MgGroup -Filter "groupTypes/any(c:c eq 'Unified')" -Property "id,displayName" -All -ErrorAction SilentlyContinue
            
            foreach ($group in $groups) {
                try {
                    $groupSite = Get-MgGroupSite -GroupId $group.Id -SiteId "root" -Property "id,name,displayName,webUrl,createdDateTime,lastModifiedDateTime" -ErrorAction SilentlyContinue
                    
                    if ($groupSite) {
                        $siteName = if ($groupSite.DisplayName) { $groupSite.DisplayName } else { $group.DisplayName }
                        
                        # Apply site name filter if specified
                        if ($SiteNameFilter -and $siteName -notlike $SiteNameFilter) { continue }
                        
                        $allSites += [PSCustomObject]@{
                            Id           = $groupSite.Id
                            Name         = $siteName
                            WebUrl       = $groupSite.WebUrl
                            IsOneDrive   = $false
                            Created      = $groupSite.CreatedDateTime
                            LastModified = $groupSite.LastModifiedDateTime
                        }
                        
                        if ($Limit -gt 0 -and $allSites.Count -ge $Limit) {
                            Write-StatusMessage "Site limit ($Limit) reached." -Type Info
                            break
                        }
                    }
                }
                catch {
                    Write-Verbose "Could not get site for group: $($group.DisplayName)"
                }
            }
        }
        
        # Method 3: Try to get personal OneDrive sites via users
        if ($IncludeOneDrive -and ($Limit -eq 0 -or $allSites.Count -lt $Limit)) {
            Write-Verbose "Retrieving OneDrive sites..."
            
            # If UserEmailFilter is specified (and not a wildcard pattern), directly look up that user's OneDrive
            if ($UserEmailFilter -and $UserEmailFilter -notmatch '[\*\?]') {
                Write-StatusMessage "Looking up OneDrive for user: $UserEmailFilter..." -Type Progress
                
                try {
                    # Look up the specific user by email/UPN
                    $user = Get-MgUser -UserId $UserEmailFilter -Property "id,displayName,mail,userPrincipalName" -ErrorAction Stop
                    
                    if ($user) {
                        Write-Verbose "Found user: $($user.DisplayName) ($($user.UserPrincipalName))"
                        
                        try {
                            # Get all drives for the user - may return multiple (OneDrive + PersonalCacheLibrary)
                            $drives = Get-MgUserDrive -UserId $user.Id -All -ErrorAction Stop
                            
                            # Filter to get only the actual OneDrive (not PersonalCacheLibrary or other system drives)
                            $drive = $drives | Where-Object { $_.Name -eq 'OneDrive' } | Select-Object -First 1
                            
                            # Fallback: if no drive named "OneDrive", look for one with /Documents in WebUrl
                            if (-not $drive) {
                                $drive = $drives | Where-Object { $_.WebUrl -like '*/Documents' } | Select-Object -First 1
                            }
                            
                            # Last resort: take the first drive if only one exists
                            if (-not $drive -and $drives -and @($drives).Count -eq 1) {
                                $drive = $drives | Select-Object -First 1
                            }
                            
                            if ($drive -and $drive.WebUrl) {
                                $siteName = "$($user.DisplayName)'s OneDrive"
                                
                                $allSites += [PSCustomObject]@{
                                    Id           = $drive.Id
                                    Name         = $siteName
                                    WebUrl       = $drive.WebUrl
                                    IsOneDrive   = $true
                                    Created      = $drive.CreatedDateTime
                                    LastModified = $drive.LastModifiedDateTime
                                    UserId       = $user.Id
                                    UserEmail    = $user.UserPrincipalName
                                    DriveId      = $drive.Id
                                }
                                Write-StatusMessage "Found OneDrive for $($user.DisplayName)" -Type Success
                                Write-Log -Message "Found OneDrive for user ${UserEmailFilter}: $($drive.WebUrl)" -Level INFO -Context "OneDrive"
                            }
                            else {
                                Write-StatusMessage "User $UserEmailFilter does not have a OneDrive provisioned." -Type Warning
                                Write-Log -Message "User $UserEmailFilter does not have a OneDrive provisioned" -Level WARNING -Context "OneDrive"
                            }
                        }
                        catch {
                            Write-StatusMessage "Could not access OneDrive for ${UserEmailFilter}: $($_.Exception.Message)" -Type Warning
                            Write-Log -Message "Could not access OneDrive for $UserEmailFilter" -Level WARNING -Context "OneDrive" -ErrorRecord $_
                        }
                    }
                }
                catch {
                    Write-StatusMessage "Could not find user ${UserEmailFilter}: $($_.Exception.Message)" -Type Error
                    Write-Log -Message "Could not find user: $UserEmailFilter" -Level ERROR -Context "OneDrive" -ErrorRecord $_
                }
            }
            else {
                # No specific user filter - enumerate all users' OneDrives
                Write-StatusMessage "Retrieving OneDrive personal sites..." -Type Progress
                
                $users = Get-MgUser -Filter "assignedLicenses/`$count ne 0" -ConsistencyLevel eventual -CountVariable userCount -Property "id,displayName,mail,userPrincipalName" -All -ErrorAction SilentlyContinue
                
                if (-not $users) {
                    # Fallback without filter
                    $users = Get-MgUser -Property "id,displayName,mail,userPrincipalName" -All -ErrorAction SilentlyContinue
                }
                
                $oneDriveCount = 0
                foreach ($user in $users) {
                    if ($Limit -gt 0 -and $allSites.Count -ge $Limit) {
                        break
                    }
                    
                    try {
                        # Get all drives for the user - may return multiple (OneDrive + PersonalCacheLibrary)
                        $drives = Get-MgUserDrive -UserId $user.Id -All -ErrorAction SilentlyContinue
                        
                        # Filter to get only the actual OneDrive (not PersonalCacheLibrary or other system drives)
                        $drive = $drives | Where-Object { $_.Name -eq 'OneDrive' } | Select-Object -First 1
                        
                        # Fallback: if no drive named "OneDrive", look for one with /Documents in WebUrl
                        if (-not $drive) {
                            $drive = $drives | Where-Object { $_.WebUrl -like '*/Documents' } | Select-Object -First 1
                        }
                        
                        # Last resort: take the first drive if only one exists
                        if (-not $drive -and $drives -and @($drives).Count -eq 1) {
                            $drive = $drives | Select-Object -First 1
                        }
                        
                        if ($drive -and $drive.WebUrl) {
                            $siteName = "$($user.DisplayName)'s OneDrive"
                            
                            # Apply site name filter if specified
                            if ($SiteNameFilter -and $siteName -notlike $SiteNameFilter) { continue }
                            
                            # Extract site info from drive
                            $allSites += [PSCustomObject]@{
                                Id           = $drive.Id
                                Name         = $siteName
                                WebUrl       = $drive.WebUrl
                                IsOneDrive   = $true
                                Created      = $drive.CreatedDateTime
                                LastModified = $drive.LastModifiedDateTime
                                UserId       = $user.Id
                                UserEmail    = $user.UserPrincipalName
                                DriveId      = $drive.Id
                            }
                            $oneDriveCount++
                        }
                    }
                    catch {
                        Write-Verbose "Could not get OneDrive for user: $($user.DisplayName)"
                    }
                }
                
                if ($oneDriveCount -gt 0) {
                    Write-Verbose "Found $oneDriveCount OneDrive sites"
                }
            }
        }
        
        Write-StatusMessage "Found $($allSites.Count) sites to process." -Type Success
        return $allSites
    }
    catch {
        Write-StatusMessage "Error retrieving sites: $($_.Exception.Message)" -Type Error
        Write-Verbose $_.ScriptStackTrace
        return @()
    }
}

function Get-DriveSharedItems {
    <#
    .SYNOPSIS
        Retrieves shared items from a site's drives or directly from a drive.
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$SiteId,
        
        [Parameter(Mandatory = $false)]
        [string]$DriveId,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxItems = 1000,
        
        [Parameter(Mandatory = $false)]
        [int]$RequestDelayMs = 100,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxRetries = 3,
        
        [Parameter(Mandatory = $false)]
        [int]$ThrottleRetryDelaySeconds = 30
    )
    
    $sharedItems = @()
    $drivesToProcess = @()
    
    try {
        # If a direct DriveId is provided (for OneDrive), use it
        if ($DriveId) {
            try {
                $drive = Invoke-GraphRequestWithRetry -ScriptBlock {
                    Get-MgDrive -DriveId $DriveId -ErrorAction Stop
                } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get drive"
                
                if ($drive) {
                    $drivesToProcess += $drive
                }
            }
            catch {
                Write-Verbose "Could not get drive: $DriveId"
            }
        }
        # Otherwise get drives from the site
        elseif ($SiteId) {
            $drives = Invoke-GraphRequestWithRetry -ScriptBlock {
                Get-MgSiteDrive -SiteId $SiteId -ErrorAction Stop
            } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get site drives"
            
            if ($drives) {
                $drivesToProcess += $drives
            }
        }
        
        if ($drivesToProcess.Count -eq 0) {
            Write-Verbose "No drives found to process"
            return @()
        }
        
        foreach ($drive in $drivesToProcess) {
            Write-Verbose "Processing drive: $($drive.Name)"
            
            try {
                # Get items from the root and look for shared ones
                $driveIdForClosure = $drive.Id
                $items = Invoke-GraphRequestWithRetry -ScriptBlock {
                    Get-MgDriveItem -DriveId $driveIdForClosure -DriveItemId "root" -ExpandProperty "children,permissions" -ErrorAction Stop
                } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get drive root items"
                
                if ($items.Children) {
                    $queue = [System.Collections.Generic.Queue[object]]::new()
                    foreach ($child in $items.Children) {
                        $queue.Enqueue(@{
                            Item = $child
                            Path = "/"
                        })
                    }
                    
                    while ($queue.Count -gt 0 -and $sharedItems.Count -lt $MaxItems) {
                        $current = $queue.Dequeue()
                        $item = $current.Item
                        $currentPath = $current.Path
                        
                        # Get permissions for this item
                        try {
                            $itemIdForClosure = $item.Id
                            $permissions = Invoke-GraphRequestWithRetry -ScriptBlock {
                                Get-MgDriveItemPermission -DriveId $driveIdForClosure -DriveItemId $itemIdForClosure -ErrorAction Stop
                            } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get item permissions"
                            
                            if ($permissions -and $permissions.Count -gt 0) {
                                $sharedItems += [PSCustomObject]@{
                                    DriveId      = $drive.Id
                                    DriveName    = $drive.Name
                                    ItemId       = $item.Id
                                    ItemName     = $item.Name
                                    ItemType     = if ($item.Folder) { "Folder" } else { "File" }
                                    ItemPath     = "$currentPath$($item.Name)"
                                    WebUrl       = $item.WebUrl
                                    Size         = $item.Size
                                    Created      = $item.CreatedDateTime
                                    LastModified = $item.LastModifiedDateTime
                                    Permissions  = $permissions
                                }
                            }
                        }
                        catch {
                            Write-Verbose "Could not get permissions for item: $($item.Name)"
                        }
                        
                        # If folder, get children and add to queue
                        # Graph API: Folders have a non-null Folder property (object with childCount)
                        # Files have a non-null File property (object with mimeType, etc.)
                        # We must explicitly check that Folder property exists AND is not null
                        $hasFolder = $null -ne $item.Folder -and $item.PSObject.Properties['Folder']
                        $hasFile = $null -ne $item.File -and $item.PSObject.Properties['File']
                        $isFolder = $hasFolder -and -not $hasFile
                        
                        if ($isFolder -and $sharedItems.Count -lt $MaxItems) {
                            try {
                                $itemIdForChildClosure = $item.Id
                                $children = Invoke-GraphRequestWithRetry -ScriptBlock {
                                    Get-MgDriveItemChild -DriveId $driveIdForClosure -DriveItemId $itemIdForChildClosure -ErrorAction Stop
                                } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get folder children"
                                
                                foreach ($child in $children) {
                                    $queue.Enqueue(@{
                                        Item = $child
                                        Path = "$currentPath$($item.Name)/"
                                    })
                                }
                            }
                            catch {
                                $errorMsg = $_.Exception.Message
                                # Log with item details for debugging
                                Write-Verbose "Could not enumerate children of: $($item.Name) (hasFolder=$hasFolder, hasFile=$hasFile) - $errorMsg"
                                Write-Log -Message "Failed to enumerate children of: $($item.Name) in drive $($drive.Name) [hasFolder=$hasFolder, hasFile=$hasFile, ItemType=$($item.PSObject.TypeNames[0])]" -Level WARN -Context "DriveEnumeration" -ErrorRecord $_
                                $script:LogStats.Warnings++
                            }
                        }
                        elseif (-not $isFolder) {
                            # This is a file - no children to enumerate (expected behavior, only log at DEBUG)
                            Write-Log -Message "Skipped child enumeration for file: $($item.Name)" -Level DEBUG -Context "DriveEnumeration"
                        }
                    }
                }
            }
            catch {
                Write-Verbose "Error processing drive $($drive.Name): $($_.Exception.Message)"
            }
        }
    }
    catch {
        Write-Verbose "Error getting drives for site $SiteId`: $($_.Exception.Message)"
    }
    
    return $sharedItems
}

function Get-SitePermissions {
    <#
    .SYNOPSIS
        Retrieves site-level permissions for a SharePoint site.
    .NOTES
        This API often returns empty or fails for sites without explicit permissions,
        or when the authenticated user lacks permission to view site-level permissions.
        This is expected behavior for many SharePoint sites.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$SiteId,
        
        [Parameter(Mandatory = $false)]
        [int]$RequestDelayMs = 100,
        
        [Parameter(Mandatory = $false)]
        [int]$MaxRetries = 3,
        
        [Parameter(Mandatory = $false)]
        [int]$ThrottleRetryDelaySeconds = 30
    )
    
    try {
        $permissions = Invoke-GraphRequestWithRetry -ScriptBlock {
            Get-MgSitePermission -SiteId $SiteId -ErrorAction Stop
        } -MaxRetries $MaxRetries -BaseRetryDelaySeconds $ThrottleRetryDelaySeconds -RequestDelayMs $RequestDelayMs -OperationName "Get site permissions"
        
        Write-Log -Message "Retrieved $($permissions.Count) site-level permissions" -Level INFO -Context "SitePermissions:$SiteId"
        return $permissions
    }
    catch {
        # This is often expected - many sites don't expose permissions via this API
        $errorMessage = $_.Exception.Message
        Write-Verbose "Could not get site permissions for: $SiteId"
        Write-Log -Message "Site permissions not available for: $SiteId - $errorMessage" -Level DEBUG -Context "SitePermissions" -ErrorRecord $_
        $script:LogStats.Warnings++
        return @()
    }
}

function ConvertTo-SharingReportEntry {
    <#
    .SYNOPSIS
        Converts permission data into a standardized report entry.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Site,
        
        [Parameter(Mandatory = $false)]
        [PSCustomObject]$Item,
        
        [Parameter(Mandatory = $true)]
        $Permission
    )
    
    # Initialize collections
    $internalUsers = @()
    $externalUsers = @()
    $groups = @()
    $linkDetails = @()
    
    # Process GrantedToV2 (users)
    if ($Permission.GrantedToV2) {
        if ($Permission.GrantedToV2.User -and $Permission.GrantedToV2.User.Id) {
            $userInfo = Get-UserEmailFromId -UserId $Permission.GrantedToV2.User.Id
            if ($userInfo.IsExternal) {
                $externalUsers += $userInfo.Email
            }
            else {
                $internalUsers += $userInfo.Email
            }
        }
        if ($Permission.GrantedToV2.Group -and $Permission.GrantedToV2.Group.Id) {
            $groupInfo = Get-GroupInfoFromId -GroupId $Permission.GrantedToV2.Group.Id
            $groups += "$($groupInfo.Name) ($($groupInfo.Email))"
        }
        # Handle SiteUser (SharePoint-specific user reference)
        if ($Permission.GrantedToV2.SiteUser) {
            $siteUser = $Permission.GrantedToV2.SiteUser
            $displayName = $siteUser.DisplayName
            $loginName = $siteUser.LoginName
            $email = $siteUser.Email
            
            if ($email) {
                if ($loginName -like "*#ext#*" -or $email -like "*#EXT#*") {
                    $externalUsers += $email
                }
                else {
                    $internalUsers += $email
                }
            }
            elseif ($displayName) {
                $internalUsers += $displayName
            }
        }
        # Handle SiteGroup (SharePoint-specific group reference)
        if ($Permission.GrantedToV2.SiteGroup) {
            $siteGroup = $Permission.GrantedToV2.SiteGroup
            $groups += "$($siteGroup.DisplayName) (SharePoint Group)"
        }
    }
    
    # Process GrantedTo (legacy, single user)
    if ($Permission.GrantedTo -and $Permission.GrantedTo.User) {
        $userId = $Permission.GrantedTo.User.Id
        if ($userId) {
            $userInfo = Get-UserEmailFromId -UserId $userId
            if ($userInfo.IsExternal) {
                $externalUsers += $userInfo.Email
            }
            else {
                $internalUsers += $userInfo.Email
            }
        }
    }
    
    # Process GrantedToIdentitiesV2 (multiple identities)
    if ($Permission.GrantedToIdentitiesV2) {
        foreach ($identity in $Permission.GrantedToIdentitiesV2) {
            if ($identity.User -and $identity.User.Id) {
                $userInfo = Get-UserEmailFromId -UserId $identity.User.Id
                if ($userInfo.IsExternal) {
                    $externalUsers += $userInfo.Email
                }
                else {
                    $internalUsers += $userInfo.Email
                }
            }
            if ($identity.Group -and $identity.Group.Id) {
                $groupInfo = Get-GroupInfoFromId -GroupId $identity.Group.Id
                $groups += "$($groupInfo.Name) ($($groupInfo.Email))"
            }
            # Handle SiteUser in identities
            if ($identity.SiteUser -and $identity.SiteUser.Email) {
                if ($identity.SiteUser.LoginName -like "*#ext#*") {
                    $externalUsers += $identity.SiteUser.Email
                }
                else {
                    $internalUsers += $identity.SiteUser.Email
                }
            }
        }
    }
    
    # Process sharing links
    if ($Permission.Link) {
        $linkType = $Permission.Link.Type
        $linkScope = $Permission.Link.Scope
        $linkUrl = $Permission.Link.WebUrl
        
        $linkDetails += "$linkScope`:$linkType"
        
        # Check for external invitations in the link
        if ($Permission.Link.Application) {
            $linkDetails += "App:$($Permission.Link.Application.DisplayName)"
        }
    }
    
    # Process invitation details
    if ($Permission.Invitation) {
        if ($Permission.Invitation.Email) {
            $externalUsers += $Permission.Invitation.Email
        }
    }
    
    # Determine if this is external sharing
    $hasExternalSharing = ($externalUsers.Count -gt 0) -or 
                          ($Permission.Link.Scope -eq "anonymous") -or
                          ($Permission.Link.Scope -eq "organization" -and $Permission.Link.Type -in @("view", "edit"))
    
    # Build the report entry
    $entry = [PSCustomObject]@{
        'SiteName'              = $Site.Name
        'SiteUrl'               = $Site.WebUrl
        'SiteType'              = if ($Site.IsOneDrive) { "OneDrive" } else { "SharePoint" }
        'ResourceType'          = if ($Item) { $Item.ItemType } else { "Site" }
        'ResourceName'          = if ($Item) { $Item.ItemName } else { $Site.Name }
        'ResourcePath'          = if ($Item) { $Item.ItemPath } else { "/" }
        'ResourceUrl'           = if ($Item) { $Item.WebUrl } else { $Site.WebUrl }
        'PermissionId'          = $Permission.Id
        'PermissionRoles'       = ($Permission.Roles -join ", ")
        'InternalUsers'         = ($internalUsers | Select-Object -Unique) -join "; "
        'Groups'                = ($groups | Select-Object -Unique) -join "; "
        'ExternalUsers'         = ($externalUsers | Select-Object -Unique) -join "; "
        'SharingLinks'          = ($linkDetails | Select-Object -Unique) -join "; "
        'LinkUrl'               = if ($Permission.Link) { $Permission.Link.WebUrl } else { "" }
        'HasExternalSharing'    = $hasExternalSharing
        'ExpirationDateTime'    = $Permission.ExpirationDateTime
        'CreatedDateTime'       = if ($Item) { $Item.Created } else { $Site.Created }
        'LastModifiedDateTime'  = if ($Item) { $Item.LastModified } else { $Site.LastModified }
    }
    
    return $entry
}

function Invoke-ReportExport {
    <#
    .SYNOPSIS
        Exports report data to CSV, or XLSX if the output path ends in .xlsx and
        the ImportExcel module is available. Falls back to CSV with a warning if not.
    .OUTPUTS
        The actual output path used (may differ if .xlsx fell back to .csv).
    #>
    param(
        [Parameter(Mandatory = $true)]
        [array]$ReportData,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    if ($OutputPath -match '\.xlsx$') {
        if (Get-Module -ListAvailable -Name ImportExcel) {
            Import-Module ImportExcel -ErrorAction SilentlyContinue -Force
            $ReportData | Export-Excel -Path $OutputPath -AutoSize -FreezeTopRow -BoldTopRow -AutoFilter
            return $OutputPath
        }
        else {
            Write-StatusMessage "ImportExcel module not found. Install it with: Install-Module ImportExcel" -Type Warning
            $OutputPath = $OutputPath -replace '\.xlsx$', '.csv'
            Write-StatusMessage "Falling back to CSV output: $OutputPath" -Type Warning
        }
    }

    $ReportData | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
    return $OutputPath
}

#endregion

#region Main Script

function Start-M365SharingReport {
    <#
    .SYNOPSIS
        Main function to generate the M365 sharing report.
    #>
    
    Write-Host ""
    Write-Host "╔══════════════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host "║         Microsoft 365 Sharing Report Generator v2.1.1            ║" -ForegroundColor Cyan
    Write-Host "╚══════════════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
    Write-Host ""
    
    # Initialize logging (always enabled)
    $logFile = Initialize-LogFile -Path $LogPath
    Write-StatusMessage "Log file: $logFile" -Type Info
    
    # Initialize thread-safe infrastructure
    Initialize-AtomicCounters | Out-Null
    Write-Verbose "Atomic progress counters initialized"
    
    # Initialize global rate limiter
    # RequestDelayMs parameter is used as minimum delay, with 10 req/s target and burst of 20
    $rpsTarget = [math]::Max(1, [math]::Floor(1000 / [math]::Max(1, $RequestDelayMs)))
    Initialize-GlobalRateLimiter -RequestsPerSecond $rpsTarget -BurstCapacity ($rpsTarget * 2) -MinDelayMs $RequestDelayMs | Out-Null
    Write-Verbose "Global rate limiter initialized: $rpsTarget req/s, min delay: ${RequestDelayMs}ms"
    
    # Initialize parallel processing if not disabled
    $useParallel = -not $DisableParallel
    if ($useParallel) {
        Initialize-ParallelProcessing -ThrottleLimit $ThrottleLimit | Out-Null
        Write-StatusMessage "Parallel processing: Enabled (ThrottleLimit: $ThrottleLimit)" -Type Info
    }
    else {
        Write-StatusMessage "Parallel processing: Disabled" -Type Info
    }
    
    Write-Log -Message "Script started with parameters: UseCache=$UseCache, UseSQLiteCache=$UseSQLiteCache, SiteLimit=$SiteLimit, ItemsPerSite=$ItemsPerSite, ExternalOnly=$ExternalOnly, ThrottleLimit=$ThrottleLimit, DisableParallel=$DisableParallel, FilterUserEmail=$FilterUserEmail, FilterSiteName=$FilterSiteName" -Level INFO -Context "Startup"
    Write-Log -Message "Thread-safe infrastructure: AtomicCounters=Enabled, RateLimiter=$rpsTarget req/s, Parallel=$useParallel" -Level INFO -Context "Startup"
    
    # Initialize cache (SQLite or JSON) - always initialize for writing, reading controlled by UseCache
    $usingSQLite = $false
    if ($UseSQLiteCache) {
        if (Initialize-SQLiteCache -DatabasePath $SQLiteCacheFile) {
            $usingSQLite = $true
            if ($UseCache) {
                Write-StatusMessage "SQLite cache: Enabled - reading and writing ($SQLiteCacheFile)" -Type Info
            } else {
                Write-StatusMessage "SQLite cache: Write-only mode - cache reading disabled ($SQLiteCacheFile)" -Type Info
            }
        }
        else {
            Write-StatusMessage "SQLite cache initialization failed, falling back to JSON cache" -Type Warning
            # Fall back to JSON cache
            Initialize-CacheDirectory -Path $CachePath | Out-Null
            if ($UseCache) {
                Write-StatusMessage "JSON cache: Enabled - reading and writing ($CachePath)" -Type Info
            } else {
                Write-StatusMessage "JSON cache: Write-only mode - cache reading disabled ($CachePath)" -Type Info
            }
        }
    }
    else {
        Initialize-CacheDirectory -Path $CachePath | Out-Null
        if ($UseCache) {
            Write-StatusMessage "JSON cache: Enabled - reading and writing ($CachePath)" -Type Info
        } else {
            Write-StatusMessage "JSON cache: Write-only mode - cache reading disabled ($CachePath)" -Type Info
        }
    }
    
    # Handle cache operations first
    if ($ClearCache) {
        if ($usingSQLite) {
            Clear-SQLiteCache
        }
        Clear-SiteCache -CachePath $CachePath
        Write-StatusMessage "Cache cleared successfully." -Type Success
        
        if (-not $IncludeSharePoint -and -not $IncludeOneDrive) {
            return  # Just clearing cache, no report generation
        }
    }
    
    # Import from CSV if requested
    if ($ImportCacheFromCsv) {
        if ($usingSQLite) {
            Import-CacheFromCsv -CsvPath $ImportCacheFromCsv -UseSQLite
        }
        else {
            Import-CacheFromCsv -CsvPath $ImportCacheFromCsv -CachePath $CachePath
        }
    }
    
    # Show cache statistics
    if ($UseCache -or $UseSQLiteCache) {
        $cacheStats = if ($usingSQLite) { Get-SQLiteCacheStatistics } else { Get-CacheStatistics -CachePath $CachePath }
        $cacheType = if ($usingSQLite) { "SQLite" } else { "JSON" }
        Write-Host ""
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
        Write-Host "  Cache Statistics ($cacheType)" -ForegroundColor Cyan
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
        Write-Host "  Cached Sites:           $($cacheStats.TotalSites)" -ForegroundColor White
        Write-Host "  Cached Items:           $($cacheStats.TotalItems)" -ForegroundColor White
        Write-Host "  External Shares:        $($cacheStats.ExternalItems)" -ForegroundColor $(if ($cacheStats.ExternalItems -gt 0) { 'Yellow' } else { 'White' })
        Write-Host "  Cache Size:             $($cacheStats.CacheSizeKB) KB" -ForegroundColor White
        if ($cacheStats.OldestCache) {
            Write-Host "  Oldest Cache:           $($cacheStats.OldestCache.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor White
        }
        Write-Host "  Max Cache Age:          $CacheMaxAgeDays days" -ForegroundColor White
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
        Write-Host ""
    }

    # GenerateFromCache: skip Graph auth and export directly from cached data
    if ($GenerateFromCache) {
        Write-StatusMessage "Generate-from-cache mode: no Graph connection required." -Type Info
        Write-Host ""

        $reportData = @()

        if ($usingSQLite) {
            Write-StatusMessage "Reading entries from SQLite cache: $SQLiteCacheFile" -Type Info
            try {
                $allEntries = Invoke-SqliteQuery -DataSource $script:SQLitePath -Query "SELECT * FROM report_entries"
                foreach ($entry in $allEntries) {
                    if ($FilterSiteName -and $entry.site_name -notlike $FilterSiteName) { continue }
                    $isExternal = $entry.has_external_sharing -eq 1
                    if ($ExternalOnly -and -not $isExternal) { continue }
                    $entryObj = [PSCustomObject]@{
                        SiteName             = $entry.site_name
                        SiteUrl              = $entry.site_url
                        SiteType             = $entry.site_type
                        ResourceType         = $entry.resource_type
                        ResourceName         = $entry.resource_name
                        ResourcePath         = $entry.resource_path
                        ResourceUrl          = $entry.resource_url
                        PermissionId         = $entry.permission_id
                        PermissionRoles      = $entry.permission_roles
                        InternalUsers        = $entry.internal_users
                        Groups               = $entry.groups
                        ExternalUsers        = $entry.external_users
                        SharingLinks         = $entry.sharing_links
                        LinkUrl              = $entry.link_url
                        HasExternalSharing   = $isExternal
                        ExpirationDateTime   = $entry.expiration_datetime
                        CreatedDateTime      = $entry.created_datetime
                        LastModifiedDateTime = $entry.last_modified_datetime
                    }
                    if ($FilterUserEmail -and -not (Test-EntryMatchesUserFilter -Entry $entryObj -UserEmailFilter $FilterUserEmail)) { continue }
                    $reportData += $entryObj
                }
            }
            catch {
                Write-StatusMessage "Failed to read from SQLite cache: $($_.Exception.Message)" -Type Error
                Close-SQLiteCache
                Close-LogFile
                return
            }
        }
        else {
            $jsonSitesPath = Join-Path $CachePath "sites"
            if (-not (Test-Path $jsonSitesPath)) {
                Write-StatusMessage "No cache found at: $jsonSitesPath. Run the script without -GenerateFromCache first to collect data." -Type Error
                Close-LogFile
                return
            }
            $jsonFiles = Get-ChildItem $jsonSitesPath -Filter "*.json"
            Write-StatusMessage "Reading $($jsonFiles.Count) site(s) from JSON cache: $jsonSitesPath" -Type Info
            foreach ($file in $jsonFiles) {
                try {
                    $cache = Get-Content $file.FullName -Raw | ConvertFrom-Json
                    if ($FilterSiteName -and $cache.SiteName -notlike $FilterSiteName) { continue }
                    foreach ($entry in $cache.ReportEntries) {
                        $isExternal = $entry.HasExternalSharing -eq $true -or $entry.HasExternalSharing -eq "True"
                        if ($ExternalOnly -and -not $isExternal) { continue }
                        if ($FilterUserEmail -and -not (Test-EntryMatchesUserFilter -Entry $entry -UserEmailFilter $FilterUserEmail)) { continue }
                        $reportData += [PSCustomObject]$entry
                    }
                }
                catch {
                    Write-Verbose "Skipping unreadable cache file: $($file.Name) - $($_.Exception.Message)"
                }
            }
        }

        if ($reportData.Count -eq 0) {
            Write-StatusMessage "No cached items found matching the criteria." -Type Warning
            if ($usingSQLite) { Close-SQLiteCache }
            Close-LogFile
            return
        }

        Write-StatusMessage "Exporting report to: $OutputPath" -Type Progress
        try {
            $OutputPath = Invoke-ReportExport -ReportData $reportData -OutputPath $OutputPath
            $externalCount = ($reportData | Where-Object { $_.HasExternalSharing -eq $true }).Count

            Write-Host ""
            Write-StatusMessage "Report generated successfully from cache!" -Type Success
            Write-Host ""
            Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
            Write-Host "  Report Summary (from cache)" -ForegroundColor Green
            Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
            Write-Host "  Shared Items Found:     $($reportData.Count)" -ForegroundColor White
            Write-Host "  External Sharing Items: $externalCount" -ForegroundColor $(if ($externalCount -gt 0) { 'Yellow' } else { 'White' })
            Write-Host "  Output File:            $OutputPath" -ForegroundColor White
            Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
            Write-Host ""
        }
        catch {
            Write-StatusMessage "Failed to export report: $($_.Exception.Message)" -Type Error
        }

        if ($usingSQLite) { Close-SQLiteCache }
        Close-LogFile
        return
    }
    
    # Step 1: Check modules
    if (-not (Test-RequiredModules)) {
        Write-StatusMessage "Please install required modules and run the script again." -Type Error
        return
    }
    
    # Step 2: Connect to Graph (with app auth parameters if provided)
    $connectParams = @{
        AppClientId       = $ClientId
        AppTenantId       = $TenantId
        AppCertThumbprint = $CertificateThumbprint
        AppClientSecret   = $ClientSecret
    }
    
    if (-not (Connect-ToMicrosoftGraph @connectParams)) {
        Write-StatusMessage "Cannot proceed without Microsoft Graph connection." -Type Error
        return
    }
    
    # Step 3: Get sites
    Write-Host ""
    $sites = Get-AllSharePointSites -IncludeOneDrive $IncludeOneDrive -IncludeSharePoint $IncludeSharePoint -Limit $SiteLimit -SiteNameFilter $FilterSiteName -UserEmailFilter $FilterUserEmail
    
    if ($sites.Count -eq 0) {
        Write-StatusMessage "No sites found to process." -Type Warning
        return
    }
    
    # Show active filters
    if ($FilterUserEmail -or $FilterSiteName) {
        Write-Host ""
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Magenta
        Write-Host "  Active Filters" -ForegroundColor Magenta
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Magenta
        if ($FilterSiteName) {
            Write-Host "  Site Name Filter:       $FilterSiteName" -ForegroundColor White
        }
        if ($FilterUserEmail) {
            Write-Host "  User Email Filter:      $FilterUserEmail" -ForegroundColor White
        }
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Magenta
    }
    
    # Step 4: Process each site
    Write-Host ""
    Write-StatusMessage "Processing sites and gathering sharing information..." -Type Progress
    
    $cacheReadEnabled = $UseCache -and ($usingSQLite -or $UseSQLiteCache -or (Test-Path $CachePath))
    if ($cacheReadEnabled) {
        $cacheType = if ($usingSQLite) { "SQLite" } else { "JSON" }
        Write-StatusMessage "Cache reading enabled ($cacheType) - previously processed sites will be skipped (max age: $CacheMaxAgeDays days)" -Type Info
    }
    
    $reportData = @()
    $processedSites = 0
    $skippedFromCache = 0
    $totalSharedItems = 0
    
    foreach ($site in $sites) {
        $processedSites++
        
        # Update atomic counter for sites in progress
        if ($script:AtomicCounters) {
            $script:AtomicCounters.SitesInProgress.Increment() | Out-Null
        }
        
        $percentComplete = [math]::Round(($processedSites / $sites.Count) * 100, 1)
        
        Write-Progress -Activity "Processing Sites" -Status "$processedSites of $($sites.Count) - $($site.Name)" -PercentComplete $percentComplete
        
        # Check cache if reading is enabled (SQLite takes priority)
        $cachedData = $null
        if ($cacheReadEnabled -and $site.WebUrl) {
            if ($usingSQLite) {
                $cachedData = Get-SQLiteCachedSiteData -SiteUrl $site.WebUrl -MaxAgeDays $CacheMaxAgeDays
            }
            elseif ($UseCache) {
                $cachedData = Get-CachedSiteData -CachePath $CachePath -SiteUrl $site.WebUrl -MaxAgeDays $CacheMaxAgeDays
            }
            
            if ($cachedData -and $cachedData.ReportEntries) {
                $cacheItemCount = $cachedData.ItemCount
                Write-Verbose "Using cached data for site: $($site.Name) - $cacheItemCount items"
                
                foreach ($entry in $cachedData.ReportEntries) {
                    # Filter external only if requested
                    $isExternal = ($entry.HasExternalSharing -eq $true) -or ($entry.HasExternalSharing -eq "True")
                    if ($ExternalOnly -and -not $isExternal) { continue }
                    
                    # Filter by user email if specified
                    if ($FilterUserEmail -and -not (Test-EntryMatchesUserFilter -Entry $entry -UserEmailFilter $FilterUserEmail)) { continue }
                    
                    $reportData += [PSCustomObject]$entry
                    $totalSharedItems++
                    
                    # Update atomic counters
                    if ($script:AtomicCounters) {
                        $script:AtomicCounters.ItemsFound.Increment() | Out-Null
                        if ($isExternal) {
                            $script:AtomicCounters.ExternalShares.Increment() | Out-Null
                        }
                    }
                }
                
                $skippedFromCache++
                
                # Update atomic counters for cache hit
                if ($script:AtomicCounters) {
                    $script:AtomicCounters.SitesFromCache.Increment() | Out-Null
                    $script:AtomicCounters.SitesInProgress.Decrement() | Out-Null
                }
                
                Write-Log -Message "Used cache for site: $($site.Name) ($cacheItemCount items)" -Level INFO -Context "Cache"
                continue  # Skip to next site
            }
        }
        
        Write-Verbose "Processing site: $($site.Name) - $($site.WebUrl)"
        Write-Log -Message "Processing site: $($site.Name) - $($site.WebUrl)" -Level INFO -Context "SiteProcessing"
        
        # Collect entries for this site (for caching)
        $siteEntries = @()
        
        # For OneDrive sites that have a DriveId, skip site permissions (not applicable)
        if (-not $site.IsOneDrive -or -not $site.DriveId) {
            # Get site-level permissions for SharePoint sites
            $sitePermissions = Get-SitePermissions -SiteId $site.Id -RequestDelayMs $RequestDelayMs -MaxRetries $MaxRetries -ThrottleRetryDelaySeconds $ThrottleRetryDelaySeconds
            
            foreach ($permission in $sitePermissions) {
                $entry = ConvertTo-SharingReportEntry -Site $site -Permission $permission
                
                if ($entry) {
                    $siteEntries += $entry
                    
                    # Apply filters for report (cache gets all entries)
                    $includeInReport = $true
                    if ($ExternalOnly -and -not $entry.HasExternalSharing) { $includeInReport = $false }
                    if ($FilterUserEmail -and -not (Test-EntryMatchesUserFilter -Entry $entry -UserEmailFilter $FilterUserEmail)) { $includeInReport = $false }
                    
                    if ($includeInReport) {
                        $reportData += $entry
                        $totalSharedItems++
                    }
                }
            }
        }
        
        # Get shared items from drives
        # Use DriveId for OneDrive, SiteId for SharePoint
        $driveParams = @{
            MaxItems                  = $ItemsPerSite
            RequestDelayMs            = $RequestDelayMs
            MaxRetries                = $MaxRetries
            ThrottleRetryDelaySeconds = $ThrottleRetryDelaySeconds
        }
        
        if ($site.DriveId) {
            $driveParams.DriveId = $site.DriveId
            $sharedItems = Get-DriveSharedItems @driveParams
        }
        else {
            $driveParams.SiteId = $site.Id
            $sharedItems = Get-DriveSharedItems @driveParams
        }
        
        foreach ($item in $sharedItems) {
            foreach ($permission in $item.Permissions) {
                $entry = ConvertTo-SharingReportEntry -Site $site -Item $item -Permission $permission
                
                if ($entry) {
                    $siteEntries += $entry
                    
                    # Apply filters for report (cache gets all entries)
                    $includeInReport = $true
                    if ($ExternalOnly -and -not $entry.HasExternalSharing) { $includeInReport = $false }
                    if ($FilterUserEmail -and -not (Test-EntryMatchesUserFilter -Entry $entry -UserEmailFilter $FilterUserEmail)) { $includeInReport = $false }
                    
                    if ($includeInReport) {
                        $reportData += $entry
                        $totalSharedItems++
                    }
                }
            }
        }
        
        # Save to cache (SQLite or JSON)
        if ($site.WebUrl) {
            if ($usingSQLite) {
                Save-SQLiteSiteCacheData -Site $site -ReportEntries $siteEntries | Out-Null
            }
            else {
                Save-SiteCacheData -CachePath $CachePath -Site $site -ReportEntries $siteEntries | Out-Null
            }
        }
        
        # Update atomic counters for site completion
        if ($script:AtomicCounters) {
            $script:AtomicCounters.SitesProcessed.Increment() | Out-Null
            $script:AtomicCounters.SitesInProgress.Decrement() | Out-Null
        }
    }
    
    Write-Progress -Activity "Processing Sites" -Completed
    
    # Step 5: Export report
    Write-Host ""
    
    if ($reportData.Count -eq 0) {
        Write-StatusMessage "No shared items found matching the criteria." -Type Warning
        return
    }
    
    Write-StatusMessage "Exporting report to: $OutputPath" -Type Progress
    
    try {
        $OutputPath = Invoke-ReportExport -ReportData $reportData -OutputPath $OutputPath
        
        Write-Host ""
        Write-StatusMessage "Report generated successfully!" -Type Success
        Write-Host ""
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
        Write-Host "  Report Summary" -ForegroundColor Green
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
        Write-Host "  Sites Discovered:       $($sites.Count)" -ForegroundColor White
        Write-Host "  Sites Processed (new):  $($processedSites - $skippedFromCache)" -ForegroundColor White
        
        if ($UseCache -and $skippedFromCache -gt 0) {
            Write-Host "  Sites From Cache:       $skippedFromCache" -ForegroundColor Cyan
        }
        
        Write-Host "  Shared Items Found:     $($reportData.Count)" -ForegroundColor White
        
        $externalCount = ($reportData | Where-Object { $_.HasExternalSharing -eq $true -or $_.HasExternalSharing -eq "True" }).Count
        Write-Host "  External Sharing Items: $externalCount" -ForegroundColor $(if ($externalCount -gt 0) { 'Yellow' } else { 'White' })
        
        Write-Host "  Output File:            $OutputPath" -ForegroundColor White
        Write-Host "  Cache Location:         $CachePath" -ForegroundColor White
        
        # Show rate limiting stats (combines legacy and new rate limiter data)
        $rateLimitStats = Get-RateLimitStatus
        if ($rateLimitStats.TotalRequests -gt 0) {
            Write-Host "  API Requests Made:      $($rateLimitStats.TotalRequests)" -ForegroundColor White
        }
        
        # Show atomic counter stats if available
        if ($script:AtomicCounters) {
            $counterSnapshot = Get-ProgressSnapshot
            if ($counterSnapshot.ThrottleEvents -gt 0) {
                Write-Host "  Throttle Events:        $($counterSnapshot.ThrottleEvents)" -ForegroundColor Yellow
            }
            if ($counterSnapshot.RetryAttempts -gt 0) {
                Write-Host "  Retry Attempts:         $($counterSnapshot.RetryAttempts)" -ForegroundColor Yellow
            }
            Write-Host "  Elapsed Time:           $([math]::Round($counterSnapshot.ElapsedSeconds, 1))s" -ForegroundColor White
        }
        
        # Show rate limiter statistics if available
        if ($script:RateLimiter) {
            $limiterStats = Get-RateLimiterStatistics
            if ($limiterStats.ThrottledRequests -gt 0) {
                Write-Host "  Rate Limited Requests:  $($limiterStats.ThrottledRequests)" -ForegroundColor Yellow
            }
        }
        
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
        
        # Show log file location
        if ($script:LogFile) {
            Write-Host "  Log File:               $($script:LogFile)" -ForegroundColor White
        }
        
        Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Green
        Write-Host ""
        
        # Sync atomic counters to legacy LogStats for backward compatibility
        if ($script:AtomicCounters) {
            # Update atomic counters with final values
            $script:AtomicCounters.SitesDiscovered.Set($sites.Count) | Out-Null
            $script:AtomicCounters.ItemsFound.Set($reportData.Count) | Out-Null
            $script:AtomicCounters.ExternalShares.Set($externalCount) | Out-Null
            
            # Sync to legacy LogStats
            Sync-LogStatsFromCounters
        }
        else {
            # Legacy fallback
            $script:LogStats.SitesDiscovered = $sites.Count
            $script:LogStats.SitesProcessed = $processedSites - $skippedFromCache
            $script:LogStats.SitesFromCache = $skippedFromCache
            $script:LogStats.ItemsFound = $reportData.Count
            $script:LogStats.ExternalShares = $externalCount
            $script:LogStats.ApiRequests = $rateLimitStats.TotalRequests
        }
        
        Write-LogSummary -Stats $script:LogStats
        Write-Log -Message "Report exported successfully to: $OutputPath" -Level SUCCESS -Context "Export"
    }
    catch {
        Write-StatusMessage "Failed to export report: $($_.Exception.Message)" -Type Error
        Write-Log -Message "Failed to export report" -Level ERROR -Context "Export" -ErrorRecord $_
        $script:LogStats.Errors++
    }
    
    # Step 6: Disconnect
    try {
        Disconnect-MgGraph | Out-Null
        Write-StatusMessage "Disconnected from Microsoft Graph." -Type Info
        Write-Log -Message "Disconnected from Microsoft Graph" -Level INFO -Context "Cleanup"
    }
    catch {
        # Ignore disconnect errors
    }
    
    # Cleanup thread-safe infrastructure
    Close-GlobalRateLimiter
    Write-Verbose "Global rate limiter disposed"
    
    # Cleanup SQLite cache
    if ($usingSQLite) {
        Close-SQLiteCache
        Write-Verbose "SQLite cache closed"
    }
    
    # Cleanup parallel processing
    if ($useParallel) {
        Stop-ParallelProcessing
        Write-Verbose "Parallel processing stopped"
    }
    
    # Close log file
    Close-LogFile
}

# Execute main function
Start-M365SharingReport

#endregion