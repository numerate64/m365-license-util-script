# ============================================
# M365 License Utilization Assessment Script
# Using Microsoft Graph PowerShell SDK
# ============================================
# Prerequisites:
#   - Install-Module Microsoft.Graph (if not already installed)
#   - Admin account with Directory.Read.All or User.Read.All permissions
# ============================================

# Install Microsoft.Graph module if needed
# Install-Module Microsoft.Graph -Scope CurrentUser -Force

Import-Module Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement

# Connect to Microsoft Graph with required permissions
Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan
$RequiredScopes = @("User.Read.All", "Directory.Read.All")
Connect-MgGraph -Scopes $RequiredScopes -NoWelcome -UseDeviceCode

# Get tenant organization info
Write-Host "`nGathering tenant information..." -ForegroundColor Cyan
$Organization = Get-MgOrganization
$TenantDomain = $Organization.VerifiedDomains | Where-Object { $_.IsDefault -eq $true }
Write-Host "Tenant: $($TenantDomain.Name)" -ForegroundColor Green

# Get all subscribed SKUs (licenses available in tenant)
Write-Host "`nFetching available licenses..." -ForegroundColor Cyan
$SubscribedSkus = Get-MgSubscribedSku -All

# Display license inventory
Write-Host "`n=== LICENSE INVENTORY ===" -ForegroundColor Cyan
$Inventory = @()
foreach ($sku in $SubscribedSkus) {
    $total = $sku.PrepaidUnits.Enabled
    $assigned = $sku.ConsumedUnits
    $usagePct = if ($total -gt 0) { [math]::Round(($assigned / $total) * 100, 2) } else { 0 }

    $invItem = [PSCustomObject]@{
        "SkuPartNumber" = $sku.SkuPartNumber
        "TotalLicenses" = $total
        "Assigned" = $assigned
        "Available" = ($total - $assigned)
        "Utilization%" = $usagePct
    }
    $Inventory += $invItem
}
$Inventory | Format-Table -AutoSize

# Get all users with their license assignments
Write-Host "`n=== RETRIEVING ALL USERS ===" -ForegroundColor Cyan
$Users = Get-MgUser -All -Property UserPrincipalName, DisplayName, Id, CompanyName
Write-Host "Found $($Users.Count) users`n" -ForegroundColor Green

# Build detailed user license report
Write-Host "=== BUILDING USER LICENSE REPORT ===" -ForegroundColor Cyan
$Report = [System.Collections.Generic.List[Object]]::new()
$UserCount = 0
$LicensedCount = 0
$UnlicensedCount = 0

foreach ($user in $Users) {
    $UserCount++
    Write-Progress -Activity "Processing users" -Status "$($user.DisplayName)" -PercentComplete (($UserCount / $Users.Count) * 100)

    $UserLicenses = Get-MgUserLicenseDetail -UserId $user.Id -ErrorAction SilentlyContinue

    if ($UserLicenses -and $UserLicenses.Count -gt 0) {
        $LicensedCount++
        $LicenseNames = ($UserLicenses | ForEach-Object { $_.SkuPartNumber }) -join "; "

        $obj = [PSCustomObject]@{
            "DisplayName" = $user.DisplayName
            "UserPrincipalName" = $user.UserPrincipalName
            "Department" = $user.CompanyName
            "Licenses" = $LicenseNames
            "LicenseCount" = $UserLicenses.Count
        }
        $Report.Add($obj)
    } else {
        $UnlicensedCount++
        $obj = [PSCustomObject]@{
            "DisplayName" = $user.DisplayName
            "UserPrincipalName" = $user.UserPrincipalName
            "Department" = $user.CompanyName
            "Licenses" = "NO LICENSE"
            "LicenseCount" = 0
        }
        $Report.Add($obj)
    }
}

Write-Progress -Activity "Processing users" -Completed

# Display summary statistics
Write-Host "`n=== LICENSE UTILIZATION SUMMARY ===" -ForegroundColor Cyan
Write-Host "Total Users: $UserCount" -ForegroundColor White
Write-Host "Licensed Users: $LicensedCount" -ForegroundColor Green
Write-Host "Unlicensed Users: $UnlicensedCount" -ForegroundColor Yellow
$CoveragePct = if ($UserCount -gt 0) { [math]::Round(($LicensedCount / $UserCount) * 100, 2) } else { 0 }
Write-Host "License Coverage: $CoveragePct%" -ForegroundColor Cyan

# Identify users with multiple licenses (optimization candidates)
Write-Host "`n=== USERS WITH MULTIPLE LICENSES (Optimization Candidates) ===" -ForegroundColor Yellow
$MultiLicenseUsers = $Report | Where-Object { $_.LicenseCount -gt 1 } | Select-Object DisplayName, UserPrincipalName, Licenses, LicenseCount
$MultiLicenseUsers | Format-Table -AutoSize

# Identify unlicensed users
Write-Host "`n=== UNLICENSED USERS ===" -ForegroundColor Yellow
$UnlicensedUsers = $Report | Where-Object { $_.Licenses -eq "NO LICENSE" } | Select-Object DisplayName, UserPrincipalName, Department
$UnlicensedUsers | Format-Table -AutoSize

# License distribution by SKU
Write-Host "`n=== LICENSE DISTRIBUTION BY SKU ===" -ForegroundColor Cyan
$LicenseDistribution = $Report |
    Where-Object { $_.Licenses -ne "NO LICENSE" } |
    Select-Object -ExpandProperty Licenses |
    ForEach-Object { $_ -split ";" } |
    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
    ForEach-Object { $_.Trim() } |
    Group-Object |
    Sort-Object Count -Descending |
    Select-Object @{Name="SKU";Expression={$_.Name}}, @{Name="UserCount";Expression={$_.Count}}

$LicenseDistribution | Format-Table -AutoSize

# Export to CSV
$OutputPath = "M365_License_Utilization_Assessment_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$Report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host "`nReport exported to: $OutputPath" -ForegroundColor Green

# Disconnect from Graph
Write-Host "`nDisconnecting from Microsoft Graph..." -ForegroundColor Cyan
$null = Disconnect-MgGraph

Write-Host "`nAssessment complete!" -ForegroundColor Green
