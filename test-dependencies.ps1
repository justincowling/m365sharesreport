<#
.SYNOPSIS
    Validates all dependencies for the M365 Sharing Report script.
.DESCRIPTION
    Checks for required PowerShell version, modules (Microsoft.Graph, PSSQLite, ThreadJob),
    tests SQLite operations, and validates threading capabilities.
.EXAMPLE
    .\test-dependencies.ps1
.NOTES
    Run this before running m365sharesreport.ps1 to ensure all dependencies are installed.
#>

[CmdletBinding()]
param()

$results = @()

Write-Host ""
Write-Host "╔══════════════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
Write-Host "║         M365 Sharing Report - Dependency Check                   ║" -ForegroundColor Cyan
Write-Host "╚══════════════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
Write-Host ""

# Test 1: PowerShell Version
Write-Host "[...] Checking PowerShell version..." -ForegroundColor White
$psVersion = $PSVersionTable.PSVersion
$versionOk = $psVersion.Major -gt 7 -or ($psVersion.Major -eq 7 -and $psVersion.Minor -ge 5)
$results += [PSCustomObject]@{
    Test = "PowerShell Version"
    Status = if ($versionOk) { "PASS" } else { "FAIL" }
    Details = "$($psVersion.Major).$($psVersion.Minor).$($psVersion.Patch) - $(if ($versionOk) { 'Meets requirement (7.5+)' } else { 'Requires PowerShell 7.5 or later' })"
}

# Test 2: Microsoft.Graph Modules
Write-Host "[...] Checking Microsoft.Graph modules..." -ForegroundColor White
$graphModules = @(
    "Microsoft.Graph.Authentication",
    "Microsoft.Graph.Sites",
    "Microsoft.Graph.Files",
    "Microsoft.Graph.Users",
    "Microsoft.Graph.Groups"
)
$missingGraphModules = @()
foreach ($module in $graphModules) {
    if (-not (Get-Module -ListAvailable $module -ErrorAction SilentlyContinue)) {
        $missingGraphModules += $module
    }
}
if ($missingGraphModules.Count -eq 0) {
    $results += [PSCustomObject]@{
        Test = "Microsoft.Graph Modules"
        Status = "PASS"
        Details = "All required Graph modules installed"
    }
} else {
    $results += [PSCustomObject]@{
        Test = "Microsoft.Graph Modules"
        Status = "FAIL"
        Details = "Missing: $($missingGraphModules -join ', '). Run: Install-Module -Name Microsoft.Graph -Scope CurrentUser"
    }
}

# Test 3: PSSQLite Module
Write-Host "[...] Checking PSSQLite module..." -ForegroundColor White
try {
    $pssqliteModule = Get-Module -ListAvailable PSSQLite -ErrorAction SilentlyContinue
    if ($pssqliteModule) {
        Import-Module PSSQLite -ErrorAction Stop
        $results += [PSCustomObject]@{
            Test = "PSSQLite Module"
            Status = "PASS"
            Details = "Version $($pssqliteModule.Version) loaded successfully"
        }
    } else {
        $results += [PSCustomObject]@{
            Test = "PSSQLite Module"
            Status = "FAIL"
            Details = "Not installed. Run: Install-Module -Name PSSQLite -Scope CurrentUser"
        }
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "PSSQLite Module"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 4: ThreadJob Module
Write-Host "[...] Checking ThreadJob module..." -ForegroundColor White
try {
    $threadJobModule = Get-Module -ListAvailable ThreadJob -ErrorAction SilentlyContinue
    if ($threadJobModule) {
        Import-Module ThreadJob -ErrorAction Stop
        $results += [PSCustomObject]@{
            Test = "ThreadJob Module"
            Status = "PASS"
            Details = "Version $($threadJobModule.Version) available"
        }
    } else {
        $results += [PSCustomObject]@{
            Test = "ThreadJob Module"
            Status = "FAIL"
            Details = "Not installed. Run: Install-Module -Name ThreadJob -Scope CurrentUser"
        }
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "ThreadJob Module"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 5: ImportExcel Module (optional - enables XLSX output)
Write-Host "[...] Checking ImportExcel module (optional)..." -ForegroundColor White
try {
    $importExcelModule = Get-Module -ListAvailable ImportExcel -ErrorAction SilentlyContinue
    if ($importExcelModule) {
        $results += [PSCustomObject]@{
            Test = "ImportExcel Module (optional)"
            Status = "PASS"
            Details = "Version $($importExcelModule.Version) available - XLSX output enabled"
        }
    } else {
        $results += [PSCustomObject]@{
            Test = "ImportExcel Module (optional)"
            Status = "INFO"
            Details = "Not installed. XLSX output will fall back to CSV. Install with: Install-Module -Name ImportExcel -Scope CurrentUser"
        }
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "ImportExcel Module (optional)"
        Status = "INFO"
        Details = "Could not check module: $($_.Exception.Message)"
    }
}

# Test 6: ThreadJob Execution Test
Write-Host "[...] Testing ThreadJob execution..." -ForegroundColor White
try {
    Import-Module ThreadJob -ErrorAction Stop
    $testJob = Start-ThreadJob -ScriptBlock { 
        Start-Sleep -Milliseconds 100
        return @{ Success = $true; ThreadId = [System.Threading.Thread]::CurrentThread.ManagedThreadId }
    }
    $jobResult = Receive-Job -Job $testJob -Wait -AutoRemoveJob -ErrorAction Stop
    if ($jobResult.Success) {
        $results += [PSCustomObject]@{
            Test = "ThreadJob Execution"
            Status = "PASS"
            Details = "Job executed successfully on thread $($jobResult.ThreadId)"
        }
    } else {
        throw "Job did not return success"
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "ThreadJob Execution"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 7: SQLite Read/Write Operations
Write-Host "[...] Testing SQLite read/write operations..." -ForegroundColor White
try {
    Import-Module PSSQLite -ErrorAction Stop
    $testDb = Join-Path $env:TEMP "phase2-test-$(Get-Random).db"
    
    # Create table
    Invoke-SqliteQuery -DataSource $testDb -Query "CREATE TABLE test (id INTEGER PRIMARY KEY, value TEXT, created_at TEXT)"
    
    # Insert data
    $timestamp = (Get-Date).ToString("o")
    Invoke-SqliteQuery -DataSource $testDb -Query "INSERT INTO test (value, created_at) VALUES ('test_value', '$timestamp')"
    
    # Read back
    $readBack = Invoke-SqliteQuery -DataSource $testDb -Query "SELECT * FROM test"
    
    # Cleanup
    Remove-Item $testDb -Force -ErrorAction SilentlyContinue
    
    if ($readBack -and $readBack.value -eq 'test_value') {
        $results += [PSCustomObject]@{
            Test = "SQLite Read/Write"
            Status = "PASS"
            Details = "Database CRUD operations work correctly"
        }
    } else {
        throw "Read back data did not match"
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "SQLite Read/Write"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 8: SQLite WAL Mode (for concurrent access)
Write-Host "[...] Testing SQLite WAL mode..." -ForegroundColor White
try {
    Import-Module PSSQLite -ErrorAction Stop
    $testDb = Join-Path $env:TEMP "phase2-wal-test-$(Get-Random).db"
    
    # Create database and enable WAL mode
    Invoke-SqliteQuery -DataSource $testDb -Query "CREATE TABLE test (id INTEGER PRIMARY KEY, value TEXT)"
    Invoke-SqliteQuery -DataSource $testDb -Query "PRAGMA journal_mode=WAL"
    $walMode = Invoke-SqliteQuery -DataSource $testDb -Query "PRAGMA journal_mode"
    
    # Cleanup
    Remove-Item "$testDb*" -Force -ErrorAction SilentlyContinue
    
    if ($walMode.journal_mode -eq 'wal') {
        $results += [PSCustomObject]@{
            Test = "SQLite WAL Mode"
            Status = "PASS"
            Details = "Write-Ahead Logging enabled for concurrent access"
        }
    } else {
        $results += [PSCustomObject]@{
            Test = "SQLite WAL Mode"
            Status = "WARN"
            Details = "WAL mode returned: $($walMode.journal_mode)"
        }
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "SQLite WAL Mode"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 9: Concurrent Collections
Write-Host "[...] Testing concurrent collections..." -ForegroundColor White
try {
    $queue = [System.Collections.Concurrent.ConcurrentQueue[object]]::new()
    $dict = [System.Collections.Concurrent.ConcurrentDictionary[string, object]]::new()
    $bag = [System.Collections.Concurrent.ConcurrentBag[object]]::new()
    
    # Test queue
    $queue.Enqueue("test1")
    $queue.Enqueue("test2")
    $item = $null
    $queue.TryDequeue([ref]$item) | Out-Null
    
    # Test dictionary
    $dict.TryAdd("key1", "value1") | Out-Null
    $value = $null
    $dict.TryGetValue("key1", [ref]$value) | Out-Null
    
    # Test bag
    $bag.Add("item1")
    
    $results += [PSCustomObject]@{
        Test = "Concurrent Collections"
        Status = "PASS"
        Details = "ConcurrentQueue, ConcurrentDictionary, ConcurrentBag all available"
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "Concurrent Collections"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 10: System.Threading.Interlocked availability
Write-Host "[...] Testing Interlocked availability..." -ForegroundColor White
try {
    # Verify System.Threading.Interlocked is available
    $interlockedType = [System.Threading.Interlocked]
    
    # Verify the type is available with required methods
    $methods = $interlockedType.GetMethods() | Select-Object -ExpandProperty Name -Unique
    $hasIncrement = 'Increment' -in $methods
    $hasAdd = 'Add' -in $methods
    $hasExchange = 'Exchange' -in $methods
    $hasCompareExchange = 'CompareExchange' -in $methods
    
    if ($hasIncrement -and $hasAdd -and $hasExchange -and $hasCompareExchange) {
        $results += [PSCustomObject]@{
            Test = "Threading Support"
            Status = "PASS"
            Details = "System.Threading.Interlocked available for thread-safe operations"
        }
    } else {
        throw "Missing required Interlocked methods"
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "Threading Support"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Test 11: Main Script Present
Write-Host "[...] Checking main script..." -ForegroundColor White
try {
    $scriptPath = Join-Path $PSScriptRoot "m365sharesreport.ps1"
    if (Test-Path $scriptPath) {
        $results += [PSCustomObject]@{
            Test = "Main Script"
            Status = "PASS"
            Details = "m365sharesreport.ps1 found"
        }
    } else {
        $results += [PSCustomObject]@{
            Test = "Main Script"
            Status = "FAIL"
            Details = "m365sharesreport.ps1 not found in current directory"
        }
    }
} catch {
    $results += [PSCustomObject]@{
        Test = "Main Script"
        Status = "FAIL"
        Details = "Error: $($_.Exception.Message)"
    }
}

# Display Results
Write-Host ""
Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
Write-Host "  Dependency Check Results" -ForegroundColor Cyan
Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
Write-Host ""

foreach ($r in $results) {
    $color = switch ($r.Status) {
        "PASS" { "Green" }
        "WARN" { "Yellow" }
        "FAIL" { "Red" }
        "INFO" { "Cyan" }
    }
    $symbol = switch ($r.Status) {
        "PASS" { "✓" }
        "WARN" { "⚠" }
        "FAIL" { "✗" }
        "INFO" { "ℹ" }
    }
    Write-Host "  [$symbol] " -ForegroundColor $color -NoNewline
    Write-Host "$($r.Test): " -ForegroundColor White -NoNewline
    Write-Host $r.Details -ForegroundColor Gray
}

Write-Host ""
Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan

# Summary
$failures = $results | Where-Object { $_.Status -eq "FAIL" }
$warnings = $results | Where-Object { $_.Status -eq "WARN" }

Write-Host ""
if ($failures.Count -eq 0) {
    Write-Host "  ✓ All dependencies satisfied!" -ForegroundColor Green
    if ($warnings.Count -gt 0) {
        Write-Host "  ⚠ $($warnings.Count) warning(s) - review recommended but not blocking" -ForegroundColor Yellow
    }
    $importExcelMissing = $results | Where-Object { $_.Test -like "ImportExcel*" -and $_.Status -eq "INFO" }
    if ($importExcelMissing) {
        Write-Host "  ℹ Optional: Install-Module ImportExcel -Scope CurrentUser  (enables -OutputPath .xlsx)" -ForegroundColor Cyan
    }
    Write-Host ""
    Write-Host "  Ready to run m365sharesreport.ps1" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Next steps:" -ForegroundColor White
    Write-Host "    1. Run .\test-graph-connection.ps1 to verify Graph API access" -ForegroundColor Gray
    Write-Host "    2. Run .\m365sharesreport.ps1 to generate your sharing report" -ForegroundColor Gray
    Write-Host ""
} else {
    Write-Host "  ✗ $($failures.Count) issue(s) must be resolved first:" -ForegroundColor Red
    Write-Host ""
    foreach ($f in $failures) {
        Write-Host "    • $($f.Test): $($f.Details)" -ForegroundColor Red
    }
    Write-Host ""
    Write-Host "  Install missing modules with:" -ForegroundColor Yellow
    Write-Host "    Install-Module -Name Microsoft.Graph -Scope CurrentUser" -ForegroundColor Gray
    Write-Host "    Install-Module -Name PSSQLite -Scope CurrentUser" -ForegroundColor Gray
    Write-Host "    Install-Module -Name ThreadJob -Scope CurrentUser" -ForegroundColor Gray
    Write-Host "    Install-Module -Name ImportExcel -Scope CurrentUser   # Optional: enables .xlsx output" -ForegroundColor Gray
    Write-Host ""
}

Write-Host "═══════════════════════════════════════════════════════════════════" -ForegroundColor Cyan
Write-Host ""

# Return results for programmatic use
return $results
