# Test Microsoft Graph Connection for M365 Sharing Report
# Run this first to test your setup before using m365sharesreport.ps1

Write-Host ""
Write-Host "╔══════════════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
Write-Host "║       M365 Sharing Report - Connection Test Utility              ║" -ForegroundColor Cyan
Write-Host "╚══════════════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
Write-Host ""

# Required modules for the sharing report
$requiredModules = @(
    "Microsoft.Graph.Authentication",
    "Microsoft.Graph.Sites",
    "Microsoft.Graph.Files",
    "Microsoft.Graph.Users",
    "Microsoft.Graph.Groups"
)

# Required scopes for the sharing report
$requiredScopes = @(
    "Sites.Read.All",
    "Files.Read.All",
    "User.Read.All",
    "Group.Read.All",
    "Directory.Read.All"
)

Write-Host "=== Module Check ===" -ForegroundColor Yellow
$allModulesInstalled = $true

foreach ($module in $requiredModules) {
    if (Get-Module -ListAvailable -Name $module) {
        Write-Host "  ✅ $module - Installed" -ForegroundColor Green
    } else {
        Write-Host "  ❌ $module - Not installed" -ForegroundColor Red
        Write-Host "     Install with: Install-Module -Name $module -Scope CurrentUser" -ForegroundColor Yellow
        $allModulesInstalled = $false
    }
}

if (-not $allModulesInstalled) {
    Write-Host ""
    Write-Host "=== ACTION REQUIRED ===" -ForegroundColor Red
    Write-Host "Please install the missing modules before continuing." -ForegroundColor Red
    Write-Host "You can install all required modules with:" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Install-Module -Name Microsoft.Graph -Scope CurrentUser" -ForegroundColor Gray
    Write-Host ""
    Write-Host "Or install them individually using the commands shown above." -ForegroundColor Yellow
    exit 1
}

try {
    Write-Host ""
    Write-Host "=== Testing Graph Connection ===" -ForegroundColor Yellow
    
    # Connect to Microsoft Graph with required scopes
    Write-Host "  Connecting to Microsoft Graph..." -ForegroundColor Cyan
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
    
    # Test context
    $context = Get-MgContext
    Write-Host "  ✅ Connected successfully!" -ForegroundColor Green
    Write-Host "     Account: $($context.Account)" -ForegroundColor White
    Write-Host "     Tenant: $($context.TenantId)" -ForegroundColor White
    
    # Check scopes
    Write-Host ""
    Write-Host "=== Scope Verification ===" -ForegroundColor Yellow
    $missingScopes = @()
    
    foreach ($scope in $requiredScopes) {
        if ($context.Scopes -contains $scope) {
            Write-Host "  ✅ $scope" -ForegroundColor Green
        } else {
            Write-Host "  ❌ $scope - Not granted" -ForegroundColor Red
            $missingScopes += $scope
        }
    }
    
    if ($missingScopes.Count -gt 0) {
        Write-Host ""
        Write-Host "  ⚠️  Some scopes were not granted. The report may have limited functionality." -ForegroundColor Yellow
    }
    
    # Test Sites access
    Write-Host ""
    Write-Host "=== Testing SharePoint Sites Access ===" -ForegroundColor Yellow
    
    try {
        $sites = Get-MgSite -Top 5 -ErrorAction Stop
        
        if ($sites) {
            Write-Host "  ✅ Can read SharePoint sites!" -ForegroundColor Green
            Write-Host "     Sample sites found:" -ForegroundColor White
            $sites | ForEach-Object {
                $siteType = if ($_.WebUrl -like "*-my.sharepoint.com/personal/*") { "OneDrive" } else { "SharePoint" }
                Write-Host "       - $($_.DisplayName) [$siteType]" -ForegroundColor Gray
            }
        } else {
            Write-Host "  ⚠️  No sites found in tenant" -ForegroundColor Yellow
        }
    } catch {
        Write-Host "  ❌ Cannot read sites: $($_.Exception.Message)" -ForegroundColor Red
    }
    
    # Test Users access
    Write-Host ""
    Write-Host "=== Testing User Directory Access ===" -ForegroundColor Yellow
    
    try {
        $users = Get-MgUser -Top 3 -Property "id,displayName,mail,userPrincipalName" -ErrorAction Stop
        
        if ($users) {
            Write-Host "  ✅ Can read user directory!" -ForegroundColor Green
            Write-Host "     Sample users found:" -ForegroundColor White
            $users | ForEach-Object {
                Write-Host "       - $($_.DisplayName) ($($_.Mail ?? $_.UserPrincipalName))" -ForegroundColor Gray
            }
        }
    } catch {
        Write-Host "  ❌ Cannot read users: $($_.Exception.Message)" -ForegroundColor Red
    }
    
    # Test Groups access
    Write-Host ""
    Write-Host "=== Testing Groups Access ===" -ForegroundColor Yellow
    
    try {
        $groups = Get-MgGroup -Top 3 -Property "id,displayName,mail" -ErrorAction Stop
        
        if ($groups) {
            Write-Host "  ✅ Can read groups!" -ForegroundColor Green
            Write-Host "     Sample groups found:" -ForegroundColor White
            $groups | ForEach-Object {
                Write-Host "       - $($_.DisplayName)" -ForegroundColor Gray
            }
        }
    } catch {
        Write-Host "  ❌ Cannot read groups: $($_.Exception.Message)" -ForegroundColor Red
    }
    
    # Test Drive/Files access (if we have a site)
    if ($sites -and $sites.Count -gt 0) {
        Write-Host ""
        Write-Host "=== Testing Drive/Files Access ===" -ForegroundColor Yellow
        
        try {
            $testSite = $sites | Where-Object { $_.WebUrl -notlike "*-my.sharepoint.com/personal/*" } | Select-Object -First 1
            
            if ($testSite) {
                $drives = Get-MgSiteDrive -SiteId $testSite.Id -ErrorAction Stop
                
                if ($drives) {
                    Write-Host "  ✅ Can read site drives!" -ForegroundColor Green
                    Write-Host "     Drives in '$($testSite.DisplayName)':" -ForegroundColor White
                    $drives | ForEach-Object {
                        Write-Host "       - $($_.Name) ($($_.DriveType))" -ForegroundColor Gray
                    }
                }
            } else {
                Write-Host "  ⚠️  No non-personal sites available to test drives" -ForegroundColor Yellow
            }
        } catch {
            Write-Host "  ❌ Cannot read drives: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
    
    Write-Host ""
    Write-Host "╔══════════════════════════════════════════════════════════════════╗" -ForegroundColor Green
    Write-Host "║                    CONNECTION TEST PASSED!                       ║" -ForegroundColor Green
    Write-Host "╚══════════════════════════════════════════════════════════════════╝" -ForegroundColor Green
    Write-Host ""
    Write-Host "Your setup is ready to run m365sharesreport.ps1" -ForegroundColor Green
    Write-Host ""
    Write-Host "Quick start commands:" -ForegroundColor Yellow
    Write-Host "  .\m365sharesreport.ps1                           # Full report" -ForegroundColor Gray
    Write-Host "  .\m365sharesreport.ps1 -SiteLimit 10             # Limited test run" -ForegroundColor Gray
    Write-Host "  .\m365sharesreport.ps1 -ExternalOnly             # External shares only" -ForegroundColor Gray
    Write-Host "  .\m365sharesreport.ps1 -IncludeOneDrive:`$false   # SharePoint only" -ForegroundColor Gray
    Write-Host ""
    
} catch {
    Write-Host ""
    Write-Host "╔══════════════════════════════════════════════════════════════════╗" -ForegroundColor Red
    Write-Host "║                    CONNECTION TEST FAILED                        ║" -ForegroundColor Red
    Write-Host "╚══════════════════════════════════════════════════════════════════╝" -ForegroundColor Red
    Write-Host ""
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    
    if ($_.Exception.Message -like "*AADSTS*") {
        Write-Host ""
        Write-Host "This appears to be an authentication error." -ForegroundColor Yellow
        Write-Host "Possible solutions:" -ForegroundColor Yellow
        Write-Host "  1. Ensure you have the required permissions in your tenant" -ForegroundColor Yellow
        Write-Host "  2. Clear cached credentials: Disconnect-MgGraph" -ForegroundColor Yellow
        Write-Host "  3. Check your MFA configuration" -ForegroundColor Yellow
        Write-Host "  4. Contact your tenant administrator for access" -ForegroundColor Yellow
    }
    
    if ($_.Exception.Message -like "*Forbidden*" -or $_.Exception.Message -like "*403*") {
        Write-Host ""
        Write-Host "You may not have sufficient permissions." -ForegroundColor Yellow
        Write-Host "Required permissions:" -ForegroundColor Yellow
        foreach ($scope in $requiredScopes) {
            Write-Host "  - $scope" -ForegroundColor Gray
        }
        Write-Host ""
        Write-Host "Ask your Azure AD administrator to grant these permissions." -ForegroundColor Yellow
    }
    
} finally {
    # Disconnect
    if (Get-MgContext) {
        Disconnect-MgGraph | Out-Null
        Write-Host "Disconnected from Microsoft Graph." -ForegroundColor Yellow
    }
}

Write-Host "Test completed!" -ForegroundColor Magenta
Write-Host ""
