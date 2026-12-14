<#
.SYNOPSIS
    Manages Fabric/Power BI capacity state (Resume/Pause) using REST API for deployment pipelines.

.DESCRIPTION
    This script resumes or pauses a Microsoft Fabric (F SKU) or Power BI Embedded (A SKU) capacity using REST API calls.
    This is an alternative to the PowerShell cmdlet version (Set-FabricCapacityState.ps1).
    If alwaysUpCapacity is true, no action is taken.
    Used in deployment pipelines to start capacity before deployment and pause after.
    
    SUPPORTED CAPACITY TYPES:
    - Microsoft Fabric capacities (F SKU) - uses Microsoft Fabric REST API
    - Power BI Embedded capacities (A SKU) - uses Power BI Embedded REST API
    
    NOT SUPPORTED:
    - Power BI Premium capacities (P/EM SKU) cannot be paused/resumed (managed via Microsoft 365, run 24/7)

.PARAMETER Environment
    Target environment (Dev, Test, Sandbox, Prod).

.PARAMETER WorkspaceConfigPath
    Path to workspace-config.json containing capacity mapping.

.PARAMETER CapacityConfigPath
    Path to capacity-config.json. If not provided, auto-detects from zz_FabricCapacity folder.

.PARAMETER Action
    Action to perform: Resume or Pause.

.PARAMETER TenantId
    Azure AD Tenant ID.

.PARAMETER ClientId
    Service Principal Application (Client) ID.

.PARAMETER ClientSecret
    Service Principal Client Secret.

.PARAMETER SubscriptionId
    Azure Subscription ID (required for REST API calls).

.PARAMETER TimeoutMinutes
    Maximum wait time for capacity state change (default: 10).

.EXAMPLE
    .\Set-FabricCapacityState-REST.ps1 -Environment "Dev" -WorkspaceConfigPath "path/to/workspace-config.json" -Action "Resume" -TenantId "xxx" -ClientId "xxx" -ClientSecret $secret -SubscriptionId "xxx"

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: PowerShell 5.1 or later
    API Version: 2023-11-01 (Microsoft Fabric)
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Dev", "Test", "Sandbox", "Prod")]
    [string]$Environment,

    [Parameter(Mandatory = $true)]
    [string]$WorkspaceConfigPath,

    [Parameter(Mandatory = $false)]
    [string]$CapacityConfigPath = "",

    [Parameter(Mandatory = $true)]
    [ValidateSet("Resume", "Pause")]
    [string]$Action,

    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [SecureString]$ClientSecret,

    [Parameter(Mandatory = $true)]
    [string]$SubscriptionId,

    [Parameter(Mandatory = $false)]
    [int]$TimeoutMinutes = 10
)

$ErrorActionPreference = 'Stop'

#region Helper Functions

function Find-ProjectRoot {
    param([string]$StartPath)
    
    if (Test-Path (Join-Path $StartPath "BI_Platform_Project")) {
        return $StartPath
    }
    
    $currentPath = $StartPath
    for ($i = 0; $i -lt 5; $i++) {
        $parentPath = Split-Path $currentPath -Parent
        if ([string]::IsNullOrEmpty($parentPath) -or $parentPath -eq $currentPath) {
            break
        }
        if (Test-Path (Join-Path $parentPath "BI_Platform_Project")) {
            return $parentPath
        }
        $currentPath = $parentPath
    }
    
    return $null
}

function Get-AzureAccessToken {
    param(
        [string]$TenantId,
        [string]$ClientId,
        [SecureString]$ClientSecret
    )
    
    $body = @{
        grant_type    = "client_credentials"
        client_id     = $ClientId
        client_secret = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
            [Runtime.InteropServices.Marshal]::SecureStringToBSTR($ClientSecret)
        )
        resource      = "https://management.azure.com/"
    }
    
    $tokenUri = "https://login.microsoftonline.com/$TenantId/oauth2/token"
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $tokenUri -Body $body -ContentType "application/x-www-form-urlencoded"
        return $response.access_token
    }
    catch {
        Write-Error "Failed to obtain access token: $_"
        throw
    }
}

function Invoke-FabricCapacitySuspend {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2023-11-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.Fabric/capacities/$CapacityName/suspend?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        
        if ($statusCode -eq 202) {
            Write-Host "  Suspend operation accepted (async). Status: 202 Accepted" -ForegroundColor Yellow
            return @{ StatusCode = 202 }
        }
        elseif ($statusCode -eq 200) {
            Write-Host "  Suspend operation completed. Status: 200 OK" -ForegroundColor Green
            return @{ StatusCode = 200 }
        }
        else {
            Write-Error "Failed to suspend capacity. Status: $statusCode. Error: $($errorBody.error.message)"
            throw
        }
    }
}

function Invoke-FabricCapacityResume {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2023-11-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.Fabric/capacities/$CapacityName/resume?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        
        if ($statusCode -eq 202) {
            Write-Host "  Resume operation accepted (async). Status: 202 Accepted" -ForegroundColor Yellow
            return @{ StatusCode = 202 }
        }
        elseif ($statusCode -eq 200) {
            Write-Host "  Resume operation completed. Status: 200 OK" -ForegroundColor Green
            return @{ StatusCode = 200 }
        }
        else {
            Write-Error "Failed to resume capacity. Status: $statusCode. Error: $($errorBody.error.message)"
            throw
        }
    }
}

function Get-FabricCapacityState {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2023-11-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.Fabric/capacities/$CapacityName?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        
        if ($statusCode -eq 404) {
            Write-Host "  Capacity not found. This may be a Power BI Premium capacity (P/EM SKU) which cannot be managed via REST API." -ForegroundColor Yellow
            return $null
        }
        else {
            Write-Error "Failed to get capacity state. Status: $statusCode. Error: $($errorBody.error.message)"
            throw
        }
    }
}

function Invoke-PowerBIEmbeddedCapacitySuspend {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2021-01-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.PowerBIDedicated/capacities/$CapacityName/suspend?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        Write-Error "Failed to suspend Power BI Embedded capacity. Status: $statusCode. Error: $($errorBody.error.message)"
        throw
    }
}

function Invoke-PowerBIEmbeddedCapacityResume {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2021-01-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.PowerBIDedicated/capacities/$CapacityName/resume?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        Write-Error "Failed to resume Power BI Embedded capacity. Status: $statusCode. Error: $($errorBody.error.message)"
        throw
    }
}

function Get-PowerBIEmbeddedCapacityState {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [string]$AccessToken,
        [string]$ApiVersion = "2021-01-01"
    )
    
    $uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroupName/providers/Microsoft.PowerBIDedicated/capacities/$CapacityName?api-version=$ApiVersion"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers
        return $response
    }
    catch {
        $statusCode = $_.Exception.Response.StatusCode.value__
        $errorBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
        
        if ($statusCode -eq 404) {
            Write-Host "  Capacity not found. This may be a Power BI Premium capacity (P/EM SKU) which cannot be managed via REST API." -ForegroundColor Yellow
            return $null
        }
        else {
            Write-Error "Failed to get capacity state. Status: $statusCode. Error: $($errorBody.error.message)"
            throw
        }
    }
}

#endregion

#region Main Script

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Set-FabricCapacityState (REST API)" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Environment: $Environment" -ForegroundColor Yellow
Write-Host "Action: $Action" -ForegroundColor Yellow
Write-Host "Method: REST API" -ForegroundColor Yellow
Write-Host ""

# Validate workspace config path
if (-not (Test-Path $WorkspaceConfigPath)) {
    Write-Error "Workspace config not found: $WorkspaceConfigPath"
    exit 1
}

# Auto-detect capacity config path if not provided
if ([string]::IsNullOrWhiteSpace($CapacityConfigPath)) {
    $projectRoot = Find-ProjectRoot -StartPath (Split-Path $WorkspaceConfigPath -Parent)
    if ($null -eq $projectRoot) {
        $projectRoot = Find-ProjectRoot -StartPath $PSScriptRoot
    }
    
    if ($null -ne $projectRoot) {
        $CapacityConfigPath = Join-Path $projectRoot "BI_Platform_Project/zz_FabricCapacity/capacity-config.json"
    }
}

if (-not (Test-Path $CapacityConfigPath)) {
    Write-Error "Capacity config not found: $CapacityConfigPath"
    exit 1
}

Write-Host "Loading configurations..." -ForegroundColor Cyan

# Load workspace config
$workspaceConfig = Get-Content $WorkspaceConfigPath -Raw | ConvertFrom-Json

# Get capacity type for environment (e.g., "nonProd" or "prod")
$capacityType = $workspaceConfig.capacity.environmentMapping.$Environment
if ([string]::IsNullOrWhiteSpace($capacityType)) {
    Write-Error "No capacity mapping found for environment '$Environment' in workspace config."
    exit 1
}

Write-Host "  Environment '$Environment' maps to capacity type: $capacityType" -ForegroundColor Gray

# Load capacity config
$capacityConfig = Get-Content $CapacityConfigPath -Raw | ConvertFrom-Json

# Find capacity by name (case-insensitive)
$capacity = $capacityConfig.capacities | Where-Object { $_.name -ieq $capacityType }
if ($null -eq $capacity) {
    Write-Error "Capacity type '$capacityType' not found in capacity-config.json"
    exit 1
}

$capacityId = $capacity.premiumCapacityId
$alwaysUp = $capacity.alwaysUpCapacity
$resourceGroupName = $capacity.resourceGroupName
$capacityName = $capacity.capacityName

Write-Host "  Capacity ID: $capacityId" -ForegroundColor Gray
Write-Host "  Always Up: $alwaysUp" -ForegroundColor Gray
if ($resourceGroupName) {
    Write-Host "  Resource Group: $resourceGroupName" -ForegroundColor Gray
    Write-Host "  Capacity Name: $capacityName" -ForegroundColor Gray
    Write-Host "  Subscription ID: $SubscriptionId" -ForegroundColor Gray
}
Write-Host ""

# Check if capacity is always up
if ($alwaysUp -eq $true) {
    Write-Host "Capacity is configured as 'alwaysUpCapacity = true'." -ForegroundColor Green
    Write-Host "No action required. Exiting successfully." -ForegroundColor Green
    exit 0
}

# Check if pause/resume is supported (requires ResourceGroupName and CapacityName)
if ([string]::IsNullOrWhiteSpace($resourceGroupName) -or [string]::IsNullOrWhiteSpace($capacityName)) {
    Write-Host "ResourceGroupName and/or CapacityName not configured in capacity-config.json." -ForegroundColor Yellow
    Write-Host "Pause/Resume operations require Azure Resource Manager information." -ForegroundColor Yellow
    Write-Host "This typically indicates a Power BI Premium capacity (P/EM SKU) which cannot be paused/resumed." -ForegroundColor Yellow
    Write-Host "Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities support pause/resume operations." -ForegroundColor Yellow
    Write-Host "Skipping capacity management. Deployment will proceed normally." -ForegroundColor Green
    exit 0
}

# Get Azure access token
Write-Host "Obtaining Azure access token..." -ForegroundColor Cyan
try {
    $accessToken = Get-AzureAccessToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
    Write-Host "  Authentication successful." -ForegroundColor Green
}
catch {
    Write-Error "Failed to authenticate to Azure: $_"
    exit 1
}
Write-Host ""

# Determine capacity type (F SKU Fabric or A SKU Embedded)
Write-Host "Detecting capacity type (Microsoft Fabric F SKU or Power BI Embedded A SKU)..." -ForegroundColor Cyan
$capacityObj = $null
$capacityType = $null
$isFabricCapacity = $false

# Try Fabric capacity first (Microsoft Fabric F SKU)
try {
    Write-Host "  Attempting to retrieve as Microsoft Fabric capacity (F SKU)..." -ForegroundColor Gray
    $capacityObj = Get-FabricCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
    if ($null -ne $capacityObj) {
        $capacityType = "Fabric"
        $isFabricCapacity = $true
        Write-Host "  ✓ Found as Microsoft Fabric capacity (F SKU)" -ForegroundColor Green
        Write-Host "    SKU: $($capacityObj.sku.name)" -ForegroundColor Gray
        Write-Host "    State: $($capacityObj.properties.state)" -ForegroundColor Gray
        Write-Host "    Provisioning State: $($capacityObj.properties.provisioningState)" -ForegroundColor Gray
    }
}
catch {
    Write-Host "  Not found as Fabric capacity, trying Power BI Embedded (A SKU)..." -ForegroundColor Gray
    
    # Try Power BI Embedded capacity (A SKU)
    try {
        $capacityObj = Get-PowerBIEmbeddedCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
        if ($null -ne $capacityObj) {
            $capacityType = "Embedded"
            $isFabricCapacity = $false
            Write-Host "  ✓ Found as Power BI Embedded capacity (A SKU)" -ForegroundColor Green
            Write-Host "    SKU: $($capacityObj.sku.name)" -ForegroundColor Gray
            Write-Host "    State: $($capacityObj.properties.state)" -ForegroundColor Gray
            Write-Host "    Tier: $($capacityObj.sku.tier)" -ForegroundColor Gray
        }
    }
    catch {
        $errorMessage = $_.Exception.Message
        
        # Check if this is a "not found" error (likely Premium capacity)
        if ($errorMessage -match "not found" -or $errorMessage -match "does not exist" -or $errorMessage -match "ResourceNotFound" -or $errorMessage -match "404") {
            Write-Host ""
            Write-Host "========================================" -ForegroundColor Yellow
            Write-Host "Capacity Not Found in Azure Resource Manager" -ForegroundColor Yellow
            Write-Host "========================================" -ForegroundColor Yellow
            Write-Host ""
            Write-Host "The capacity '$capacityName' was not found in Azure Resource Manager." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "This typically indicates a Power BI Premium capacity (P/EM SKU) which:" -ForegroundColor Cyan
            Write-Host "  • Is managed through Microsoft 365 (not Azure Resource Manager)" -ForegroundColor White
            Write-Host "  • Cannot be paused or resumed (runs 24/7 with reserved pricing)" -ForegroundColor White
            Write-Host "  • Does not appear as an Azure resource" -ForegroundColor White
            Write-Host ""
            Write-Host "Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities can be paused/resumed." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "Skipping capacity management. Deployment will proceed normally." -ForegroundColor Green
            exit 0
        }
        
        Write-Error "Failed to access capacity resource: $_"
        exit 1
    }
}

if ($null -eq $capacityObj) {
    Write-Host "Capacity not found. Skipping capacity management." -ForegroundColor Yellow
    exit 0
}
Write-Host ""

# Execute action using REST API
try {
    if ($Action -eq "Resume") {
        Write-Host "Resuming capacity..." -ForegroundColor Cyan
        
        # Check current state based on capacity type
        $currentState = if ($isFabricCapacity) { $capacityObj.properties.state } else { $capacityObj.properties.state }
        $isActive = if ($isFabricCapacity) { 
            $currentState -eq "Active" 
        } else { 
            $currentState -eq "Succeeded" -or $currentState -eq "Active" 
        }
        
        if ($isActive) {
            Write-Host "Capacity is already active. No action needed." -ForegroundColor Green
            exit 0
        }
        
        # Resume based on capacity type
        if ($isFabricCapacity) {
            Write-Host "Resuming Microsoft Fabric capacity (F SKU) via REST API..." -ForegroundColor Cyan
            $result = Invoke-FabricCapacityResume -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
        }
        else {
            Write-Host "Resuming Power BI Embedded capacity (A SKU) via REST API..." -ForegroundColor Cyan
            $result = Invoke-PowerBIEmbeddedCapacityResume -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
        }
        
        # Wait for capacity to be active
        Write-Host "Waiting for capacity to resume..." -ForegroundColor Cyan
        $pollIntervalSeconds = 15
        $maxAttempts = ($TimeoutMinutes * 60) / $pollIntervalSeconds
        $attempt = 0
        
        while ($attempt -lt $maxAttempts) {
            Start-Sleep -Seconds $pollIntervalSeconds
            
            # Get updated capacity state based on capacity type
            if ($isFabricCapacity) {
                $capacityObj = Get-FabricCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
                $currentState = if ($capacityObj) { $capacityObj.properties.state } else { $null }
                $targetState = "Active"
            }
            else {
                $capacityObj = Get-PowerBIEmbeddedCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
                $currentState = if ($capacityObj) { $capacityObj.properties.state } else { $null }
                $targetState = "Succeeded"
            }
            
            if ($capacityObj) {
                Write-Host "  Current state: $currentState (attempt $($attempt + 1)/$maxAttempts)" -ForegroundColor Gray
                
                if ($currentState -eq $targetState -or ($currentState -eq "Active" -and -not $isFabricCapacity)) {
                    Write-Host "Capacity resumed successfully." -ForegroundColor Green
                    break
                }
            }
            $attempt++
        }
        
        if ($attempt -ge $maxAttempts) {
            Write-Warning "Timeout: Capacity may not have resumed within $TimeoutMinutes minutes."
        }
    }
    elseif ($Action -eq "Pause") {
        Write-Host "Pausing capacity..." -ForegroundColor Cyan
        
        # Check current state based on capacity type
        $currentState = if ($isFabricCapacity) { $capacityObj.properties.state } else { $capacityObj.properties.state }
        $isPaused = if ($isFabricCapacity) {
            $currentState -eq "Suspended"
        } else {
            $currentState -eq "Paused"
        }
        
        if ($isPaused) {
            Write-Host "Capacity is already paused. No action needed." -ForegroundColor Green
            exit 0
        }
        
        # Pause based on capacity type
        if ($isFabricCapacity) {
            Write-Host "Pausing Microsoft Fabric capacity (F SKU) via REST API..." -ForegroundColor Cyan
            $result = Invoke-FabricCapacitySuspend -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
        }
        else {
            Write-Host "Pausing Power BI Embedded capacity (A SKU) via REST API..." -ForegroundColor Cyan
            $result = Invoke-PowerBIEmbeddedCapacitySuspend -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
        }
        
        # Wait for capacity to be paused
        Write-Host "Waiting for capacity to pause..." -ForegroundColor Cyan
        $pollIntervalSeconds = 15
        $maxAttempts = ($TimeoutMinutes * 60) / $pollIntervalSeconds
        $attempt = 0
        
        while ($attempt -lt $maxAttempts) {
            Start-Sleep -Seconds $pollIntervalSeconds
            
            # Get updated capacity state based on capacity type
            if ($isFabricCapacity) {
                $capacityObj = Get-FabricCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
                $currentState = if ($capacityObj) { $capacityObj.properties.state } else { $null }
                $targetState = "Suspended"
            }
            else {
                $capacityObj = Get-PowerBIEmbeddedCapacityState -SubscriptionId $SubscriptionId -ResourceGroupName $resourceGroupName -CapacityName $capacityName -AccessToken $accessToken
                $currentState = if ($capacityObj) { $capacityObj.properties.state } else { $null }
                $targetState = "Paused"
            }
            
            if ($capacityObj) {
                Write-Host "  Current state: $currentState (attempt $($attempt + 1)/$maxAttempts)" -ForegroundColor Gray
                
                if ($currentState -eq $targetState) {
                    Write-Host "Capacity paused successfully." -ForegroundColor Green
                    break
                }
            }
            $attempt++
        }
        
        if ($attempt -ge $maxAttempts) {
            Write-Warning "Timeout: Capacity may not have paused within $TimeoutMinutes minutes."
        }
    }
    
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "Capacity state change completed successfully!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    exit 0
}
catch {
    $errorMessage = $_.Exception.Message
    
    # Check if this is a permission/authorization error
    if ($errorMessage -match "does not have authorization" -or $errorMessage -match "authorization to perform action" -or $errorMessage -match "403" -or $errorMessage -match "Forbidden") {
        Write-Host ""
        Write-Host "========================================" -ForegroundColor Red
        Write-Host "Authorization Error - Insufficient Permissions" -ForegroundColor Red
        Write-Host "========================================" -ForegroundColor Red
        Write-Host ""
        Write-Host "The Service Principal does not have the required Azure RBAC permissions to manage the capacity." -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Required Permissions:" -ForegroundColor Cyan
        if ($isFabricCapacity) {
            Write-Host "  - Microsoft.Fabric/capacities/read" -ForegroundColor Gray
            Write-Host "  - Microsoft.Fabric/capacities/write" -ForegroundColor Gray
            Write-Host "  - Microsoft.Fabric/capacities/resume/action" -ForegroundColor Gray
            Write-Host "  - Microsoft.Fabric/capacities/suspend/action" -ForegroundColor Gray
        }
        else {
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/read" -ForegroundColor Gray
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/resume/action" -ForegroundColor Gray
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/suspend/action" -ForegroundColor Gray
        }
        Write-Host ""
        Write-Host "To fix this issue, grant the Service Principal one of the following roles:" -ForegroundColor Yellow
        Write-Host "  1. 'Contributor' role on the capacity resource, OR" -ForegroundColor White
        Write-Host "  2. 'Contributor' role on the Resource Group: $resourceGroupName, OR" -ForegroundColor White
        Write-Host "  3. 'Contributor' role on the Subscription" -ForegroundColor White
        Write-Host ""
        Write-Host "Note: For Power BI Premium capacities (P/EM SKU), pause/resume is not supported." -ForegroundColor Yellow
        Write-Host "      Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities can be paused/resumed." -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Error Details: $errorMessage" -ForegroundColor Gray
        Write-Host ""
    }
    else {
        Write-Host ""
        Write-Host "Error Details: $errorMessage" -ForegroundColor Red
    }
    
    $errorMsg = "Failed to $Action capacity: $($_.Exception.Message)"
    Write-Error $errorMsg
    exit 1
}

#endregion

