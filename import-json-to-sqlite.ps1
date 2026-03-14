# Import JSON cache files into SQLite database
param(
    [string]$DatabasePath = ".\cache\m365shares.db",
    [string]$JsonCachePath = ".\cache\sites"
)

Import-Module PSSQLite

$files = Get-ChildItem $JsonCachePath -Filter "*.json"
Write-Host "Found $($files.Count) JSON cache files to import"

$imported = 0
$totalEntries = 0
$errors = 0

foreach ($file in $files) {
    try {
        $cache = Get-Content $file.FullName -Raw | ConvertFrom-Json
        
        # Delete existing entries for this site
        Invoke-SqliteQuery -DataSource $DatabasePath -Query "DELETE FROM report_entries WHERE site_url = @SiteUrl" -SqlParameters @{ SiteUrl = $cache.SiteUrl } -ErrorAction SilentlyContinue
        Invoke-SqliteQuery -DataSource $DatabasePath -Query "DELETE FROM sites WHERE site_url = @SiteUrl" -SqlParameters @{ SiteUrl = $cache.SiteUrl } -ErrorAction SilentlyContinue
        
        # Insert site
        $insertSite = "INSERT INTO sites (site_id, site_name, site_url, site_type, is_onedrive, drive_id, item_count, external_count, cached_at) VALUES (@SiteId, @SiteName, @SiteUrl, @SiteType, @IsOneDrive, @DriveId, @ItemCount, @ExternalCount, @CachedAt)"
        Invoke-SqliteQuery -DataSource $DatabasePath -Query $insertSite -SqlParameters @{
            SiteId = $cache.SiteId
            SiteName = $cache.SiteName
            SiteUrl = $cache.SiteUrl
            SiteType = $cache.SiteType
            IsOneDrive = $(if ($cache.IsOneDrive) { 1 } else { 0 })
            DriveId = $cache.DriveId
            ItemCount = $cache.ItemCount
            ExternalCount = $cache.ExternalCount
            CachedAt = $cache.CachedAt
        }
        
        # Insert report entries
        if ($cache.ReportEntries -and $cache.ReportEntries.Count -gt 0) {
            foreach ($entry in $cache.ReportEntries) {
                $insertEntry = "INSERT INTO report_entries (site_url, site_name, site_type, resource_type, resource_name, resource_path, resource_url, permission_id, permission_roles, internal_users, groups, external_users, sharing_links, link_url, has_external_sharing) VALUES (@SiteUrl, @SiteName, @SiteType, @ResourceType, @ResourceName, @ResourcePath, @ResourceUrl, @PermissionId, @PermissionRoles, @InternalUsers, @Groups, @ExternalUsers, @SharingLinks, @LinkUrl, @HasExternalSharing)"
                Invoke-SqliteQuery -DataSource $DatabasePath -Query $insertEntry -SqlParameters @{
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
                    HasExternalSharing = $(if ($entry.HasExternalSharing -eq $true -or $entry.HasExternalSharing -eq "True") { 1 } else { 0 })
                }
                $totalEntries++
            }
        }
        
        $imported++
        if ($imported % 50 -eq 0) { Write-Host "  Imported $imported sites ($totalEntries entries)..." }
    }
    catch {
        $errors++
        Write-Warning "Failed to import $($file.Name): $($_.Exception.Message)"
    }
}

Write-Host ""
Write-Host "Import complete!"
Write-Host "  Sites imported: $imported"
Write-Host "  Report entries: $totalEntries"
Write-Host "  Errors: $errors"

# Verify
$stats = Invoke-SqliteQuery -DataSource $DatabasePath -Query "SELECT COUNT(*) as sites, (SELECT COUNT(*) FROM report_entries) as entries, (SELECT SUM(external_count) FROM sites) as external FROM sites"
Write-Host ""
Write-Host "Database now contains:"
Write-Host "  Sites: $($stats.sites)"
Write-Host "  Report entries: $($stats.entries)"
Write-Host "  External shares: $($stats.external)"
