<#
.SYNOPSIS
    Manages Fabric/Power BI capacity state (Resume/Pause) for deployment pipelines.

.DESCRIPTION
    This script resumes or pauses a Microsoft Fabric (F SKU) or Power BI Embedded (A SKU) capacity based on configuration.
    If alwaysUpCapacity is true, no action is taken.
    Used in deployment pipelines to start capacity before deployment and pause after.
    
    SUPPORTED CAPACITY TYPES:
    - Microsoft Fabric capacities (F SKU) - uses Az.Fabric module
    - Power BI Embedded capacities (A SKU) - uses Az.PowerBIEmbedded module
    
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

.PARAMETER TimeoutMinutes
    Maximum wait time for capacity state change (default: 10).

.EXAMPLE
    .\Set-FabricCapacityState.ps1 -Environment "Dev" -WorkspaceConfigPath "path/to/workspace-config.json" -Action "Resume" -TenantId "xxx" -ClientId "xxx" -ClientSecret $secret

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: PowerShell 5.1 or later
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

# Note: Capacity pause/resume requires Azure PowerShell modules:
# - Az.Accounts (for authentication)
# - Az.Fabric (for Microsoft Fabric F SKU capacities)
# - Az.PowerBIEmbedded (for Power BI Embedded A SKU capacities)
# These should be installed in the pipeline before calling this script.

function Get-CapacityState {
    param(
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [bool]$IsFabricCapacity
    )
    
    try {
        if ($IsFabricCapacity) {
            $capacity = Get-AzFabricCapacity -ResourceGroupName $ResourceGroupName -CapacityName $CapacityName -ErrorAction Stop
            return @{
                State = $capacity.State
                ProvisioningState = $capacity.ProvisioningState
                Capacity = $capacity
            }
        }
        else {
            $capacity = Get-AzPowerBIEmbeddedCapacity -ResourceGroupName $ResourceGroupName -Name $CapacityName -ErrorAction Stop
            return @{
                State = $capacity.State
                ProvisioningState = $capacity.State  # Embedded uses State for both
                Capacity = $capacity
            }
        }
    }
    catch {
        return @{
            State = "Unknown"
            ProvisioningState = "Unknown"
            Capacity = $null
            Error = $_.Exception.Message
        }
    }
}

function Wait-CapacityStableState {
    param(
        [string]$ResourceGroupName,
        [string]$CapacityName,
        [bool]$IsFabricCapacity,
        [int]$PollIntervalSeconds = 20,
        [int]$MaxWaitMinutes = 5
    )
    
    $transitioningStates = @("Resuming", "Pausing", "Suspending", "Scaling", "Updating", "Provisioning")
    $maxAttempts = ($MaxWaitMinutes * 60) / $PollIntervalSeconds
    $attempt = 0
    
    Write-Host "Checking current capacity state..." -ForegroundColor Cyan
    
    while ($attempt -lt $maxAttempts) {
        $stateInfo = Get-CapacityState -ResourceGroupName $ResourceGroupName -CapacityName $CapacityName -IsFabricCapacity $IsFabricCapacity
        $currentState = $stateInfo.State
        
        Write-Host "  Current state: $currentState (check $($attempt + 1))" -ForegroundColor Gray
        
        # Check if in a transitioning state
        $isTransitioning = $transitioningStates | Where-Object { $currentState -like "*$_*" }
        
        if (-not $isTransitioning) {
            Write-Host "  Capacity is in stable state: $currentState" -ForegroundColor Green
            return $stateInfo
        }
        
        Write-Host "  Capacity is transitioning ($currentState). Waiting $PollIntervalSeconds seconds..." -ForegroundColor Yellow
        Start-Sleep -Seconds $PollIntervalSeconds
        $attempt++
    }
    
    Write-Warning "Capacity may still be transitioning after $MaxWaitMinutes minutes. Proceeding anyway..."
    return Get-CapacityState -ResourceGroupName $ResourceGroupName -CapacityName $CapacityName -IsFabricCapacity $IsFabricCapacity
}

#endregion

#region Main Script

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Set-FabricCapacityState" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Environment: $Environment" -ForegroundColor Yellow
Write-Host "Action: $Action" -ForegroundColor Yellow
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

# Authenticate to Azure using shared script
Write-Host "Authenticating to Azure with Service Principal..." -ForegroundColor Cyan

# Determine the path to the shared authentication script
# Use $PSScriptRoot which is more reliable than $MyInvocation.PSCommandPath in pipeline contexts
$scriptLocation = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($scriptLocation)) {
    $scriptLocation = Split-Path -Parent $MyInvocation.MyCommand.Definition
}
if ([string]::IsNullOrWhiteSpace($scriptLocation)) {
    $scriptLocation = Split-Path -Parent $MyInvocation.PSCommandPath
}

Write-Host "  Script location: $scriptLocation" -ForegroundColor Gray

$potentialPaths = @(
    (Join-Path $scriptLocation "Connect-AzureWithServicePrincipal.ps1"),
    (Join-Path (Split-Path $scriptLocation -Parent) "Scripts\Connect-AzureWithServicePrincipal.ps1"),
    (Join-Path (Split-Path $scriptLocation -Parent) "SharedResource\Scripts\Connect-AzureWithServicePrincipal.ps1"),
    (Join-Path $scriptLocation "..\Connect-AzureWithServicePrincipal.ps1")
)

Write-Host "  Searching for authentication script in:" -ForegroundColor Gray
foreach ($path in $potentialPaths) {
    $exists = Test-Path $path
    Write-Host "    - $path (exists: $exists)" -ForegroundColor Gray
}

$authScriptPath = $potentialPaths | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $authScriptPath) {
    throw "Shared authentication script not found. Expected at one of: $($potentialPaths -join ', ')"
}

Write-Host "Using shared authentication script: $authScriptPath" -ForegroundColor Cyan

try {
    & $authScriptPath -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
    
    if ($LASTEXITCODE -ne 0 -and $null -ne $LASTEXITCODE) {
        throw "Authentication script exited with code: $LASTEXITCODE"
    }
    
    Write-Host "  Authentication successful." -ForegroundColor Green
}
catch {
    Write-Error "Failed to authenticate to Azure: $_"
    exit 1
}
Write-Host ""

# Determine capacity SKU type (F SKU Fabric or A SKU Embedded)
Write-Host "Detecting capacity SKU type (Microsoft Fabric F SKU or Power BI Embedded A SKU)..." -ForegroundColor Cyan
$capacityObj = $null
$capacitySkuType = $null
$isFabricCapacity = $false
$capacityFound = $false

# Try Fabric capacity first (Microsoft Fabric F SKU)
try {
    Write-Host "  Attempting to retrieve as Microsoft Fabric capacity (F SKU)..." -ForegroundColor Gray
    $capacityObj = Get-AzFabricCapacity -ResourceGroupName $resourceGroupName -CapacityName $capacityName -ErrorAction Stop
    $capacitySkuType = "Fabric"
    $isFabricCapacity = $true
    $capacityFound = $true
    Write-Host "  [OK] Found as Microsoft Fabric capacity (F SKU)" -ForegroundColor Green
    Write-Host "    SKU: $($capacityObj.SkuName)" -ForegroundColor Gray
    Write-Host "    State: $($capacityObj.State)" -ForegroundColor Gray
    Write-Host "    Provisioning State: $($capacityObj.ProvisioningState)" -ForegroundColor Gray
}
catch {
    Write-Verbose "Fabric capacity detection failed: $($_.Exception.Message)"
    Write-Host "  Not found as Fabric capacity, trying Power BI Embedded (A SKU)..." -ForegroundColor Gray
}

# Try Power BI Embedded capacity (A SKU) if Fabric not found
if (-not $capacityFound) {
    $embeddedCapacityFound = $false
    $errorMessage = $null
    try {
        $capacityObj = Get-AzPowerBIEmbeddedCapacity -ResourceGroupName $resourceGroupName -Name $capacityName -ErrorAction Stop
        $capacitySkuType = "Embedded"
        $isFabricCapacity = $false
        $capacityFound = $true
        $embeddedCapacityFound = $true
        Write-Host "  [OK] Found as Power BI Embedded capacity (A SKU)" -ForegroundColor Green
        Write-Host "    SKU: $($capacityObj.Sku)" -ForegroundColor Gray
        Write-Host "    State: $($capacityObj.State)" -ForegroundColor Gray
        Write-Host "    Tier: $($capacityObj.Tier)" -ForegroundColor Gray
    }
    catch {
        $embeddedError = $_.Exception.Message
        $errorMessage = $embeddedError
    }
    
    # Handle errors if Embedded capacity not found
    if (-not $embeddedCapacityFound -and $errorMessage) {
        # Check if this is a "not found" error (likely Premium capacity)
        if ($errorMessage -match "not found|does not exist|ResourceNotFound|NotFound|NoRegisteredProviderFound") {
            Write-Host ""
            Write-Host "##vso[task.logissue type=warning]Capacity '$capacityName' not found in ARM - assuming Premium P/EM SKU" -ForegroundColor Yellow
            Write-Host "========================================" -ForegroundColor Yellow
            Write-Host "Capacity Not Found in Azure Resource Manager" -ForegroundColor Yellow
            Write-Host "========================================" -ForegroundColor Yellow
            Write-Host ""
            Write-Host "The capacity '$capacityName' was not found in Azure Resource Manager." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "This typically indicates a Power BI Premium capacity (P/EM SKU) which:" -ForegroundColor Cyan
            Write-Host "  - Is managed through Microsoft 365 (not Azure Resource Manager)" -ForegroundColor White
            Write-Host "  - Cannot be paused or resumed (runs 24/7 with reserved pricing)" -ForegroundColor White
            Write-Host "  - Does not appear as an Azure resource" -ForegroundColor White
            Write-Host ""
            Write-Host "Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities can be paused/resumed." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "Skipping capacity management. Deployment will proceed normally." -ForegroundColor Green
            exit 0
        }
        
        # Authorization error handling
        if ($errorMessage -match "does not have authorization|authorization to perform action") {
            Write-Host ""
            Write-Host "##vso[task.logissue type=error]Authorization error - insufficient permissions for capacity '$capacityName'" -ForegroundColor Red
            Write-Host "========================================" -ForegroundColor Red
            Write-Host "Authorization Error - Insufficient Permissions" -ForegroundColor Red
            Write-Host "========================================" -ForegroundColor Red
            Write-Host ""
            Write-Host "The Service Principal does not have the required Azure RBAC permissions." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "Grant the Service Principal 'Contributor' role on:" -ForegroundColor Cyan
            Write-Host "  Resource Group: $resourceGroupName" -ForegroundColor White
            Write-Host "  Capacity: $capacityName" -ForegroundColor White
            Write-Host ""
            Write-Host "PowerShell command (run as Azure Admin):" -ForegroundColor Cyan
            Write-Host '  $spObjectId = (Get-AzADServicePrincipal -DisplayName ''<ServicePrincipalName>'').Id' -ForegroundColor Gray
            $scopePath = "/subscriptions/<SubscriptionId>/resourceGroups/$resourceGroupName/providers/Microsoft.PowerBIDedicated/capacities/$capacityName"
            Write-Host "  New-AzRoleAssignment -ObjectId `$spObjectId -RoleDefinitionName 'Contributor' -Scope `"$scopePath`"" -ForegroundColor Gray
            Write-Host ""
            Write-Host "Note: Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities support pause/resume." -ForegroundColor Yellow
            Write-Host "      Power BI Premium (P/EM SKU) capacities cannot be paused." -ForegroundColor Yellow
            Write-Host ""
            Write-Host "Skipping capacity management. Deployment will proceed normally." -ForegroundColor Green
            exit 0
        }
        
        Write-Host "##vso[task.logissue type=error]Failed to access capacity resource: $errorMessage" -ForegroundColor Red
        Write-Error "Failed to access capacity resource: $errorMessage"
        exit 1
    }
}

# Validate we have a capacity object
if (-not $capacityFound -or $null -eq $capacityObj) {
    Write-Host "Capacity not found. Skipping capacity management." -ForegroundColor Yellow
    exit 0
}

Write-Host ""
Write-Host "Detected capacity SKU type: $capacitySkuType" -ForegroundColor Cyan
Write-Host ""

# Execute action using Azure PowerShell cmdlets
$pollIntervalSeconds = 20  # Poll every 20 seconds

try {
    if ($Action -eq "Resume") {
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host "RESUME CAPACITY OPERATION" -ForegroundColor Cyan
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host ""
        
        # Pre-check: Wait for capacity to be in stable state before proceeding
        $stateInfo = Wait-CapacityStableState -ResourceGroupName $resourceGroupName -CapacityName $capacityName -IsFabricCapacity $isFabricCapacity -PollIntervalSeconds $pollIntervalSeconds
        $currentState = $stateInfo.State
        
        # Check if already active
        $isActive = if ($isFabricCapacity) { 
            $currentState -eq "Active" 
        } else { 
            $currentState -eq "Succeeded" -or $currentState -eq "Active" 
        }
        
        if ($isActive) {
            Write-Host ""
            Write-Host "Capacity is already active (state: $currentState). No action needed." -ForegroundColor Green
            exit 0
        }
        
        Write-Host ""
        Write-Host "Current state: $currentState - Starting resume operation..." -ForegroundColor Yellow
        Write-Host ""
        
        # Resume based on capacity type
        if ($isFabricCapacity) {
            Write-Host "Resuming Microsoft Fabric capacity (F SKU)..." -ForegroundColor Cyan
            Resume-AzFabricCapacity -ResourceGroupName $resourceGroupName -CapacityName $capacityName
        }
        else {
            Write-Host "Resuming Power BI Embedded capacity (A SKU)..." -ForegroundColor Cyan
            Resume-AzPowerBIEmbeddedCapacity -ResourceGroupName $resourceGroupName -Name $capacityName
        }
        
        # Wait for capacity to be active (poll every 20 seconds)
        Write-Host ""
        Write-Host "Waiting for capacity to resume (polling every $pollIntervalSeconds seconds)..." -ForegroundColor Cyan
        $maxAttempts = ($TimeoutMinutes * 60) / $pollIntervalSeconds
        $attempt = 0
        $targetState = if ($isFabricCapacity) { "Active" } else { "Succeeded" }
        
        while ($attempt -lt $maxAttempts) {
            Start-Sleep -Seconds $pollIntervalSeconds
            
            $stateInfo = Get-CapacityState -ResourceGroupName $resourceGroupName -CapacityName $capacityName -IsFabricCapacity $isFabricCapacity
            $currentState = $stateInfo.State
            
            Write-Host "  [$([DateTime]::Now.ToString('HH:mm:ss'))] State: $currentState (check $($attempt + 1)/$maxAttempts)" -ForegroundColor Gray
            
            if ($currentState -eq $targetState -or ($currentState -eq "Active" -and -not $isFabricCapacity)) {
                Write-Host ""
                Write-Host "Capacity resumed successfully!" -ForegroundColor Green
                break
            }
            $attempt++
        }
        
        if ($attempt -ge $maxAttempts) {
            Write-Host "##vso[task.logissue type=error]Timeout: Capacity did not resume within $TimeoutMinutes minutes" -ForegroundColor Red
            Write-Error "Timeout: Capacity did not resume within $TimeoutMinutes minutes. Current state: $currentState"
            exit 1
        }
    }
    elseif ($Action -eq "Pause") {
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host "PAUSE CAPACITY OPERATION" -ForegroundColor Cyan
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host ""
        
        # Pre-check: Wait for capacity to be in stable state before proceeding
        $stateInfo = Wait-CapacityStableState -ResourceGroupName $resourceGroupName -CapacityName $capacityName -IsFabricCapacity $isFabricCapacity -PollIntervalSeconds $pollIntervalSeconds
        $currentState = $stateInfo.State
        
        # Check if already paused
        $isPaused = if ($isFabricCapacity) {
            $currentState -eq "Paused"
        } else {
            $currentState -eq "Paused"
        }
        
        if ($isPaused) {
            Write-Host ""
            Write-Host "Capacity is already paused (state: $currentState). No action needed." -ForegroundColor Green
            exit 0
        }
        
        Write-Host ""
        Write-Host "Current state: $currentState - Starting pause operation..." -ForegroundColor Yellow
        Write-Host ""
        
        # Pause based on capacity type
        if ($isFabricCapacity) {
            Write-Host "Pausing Microsoft Fabric capacity (F SKU)..." -ForegroundColor Cyan
            Suspend-AzFabricCapacity -ResourceGroupName $resourceGroupName -CapacityName $capacityName
        }
        else {
            Write-Host "Pausing Power BI Embedded capacity (A SKU)..." -ForegroundColor Cyan
            Suspend-AzPowerBIEmbeddedCapacity -ResourceGroupName $resourceGroupName -Name $capacityName
        }
        
        # Wait for capacity to be paused (poll every 20 seconds)
        Write-Host ""
        Write-Host "Waiting for capacity to pause (polling every $pollIntervalSeconds seconds)..." -ForegroundColor Cyan
        $maxAttempts = ($TimeoutMinutes * 60) / $pollIntervalSeconds
        $attempt = 0
        $targetState = if ($isFabricCapacity) { "Paused" } else { "Paused" }  # Both Fabric and Embedded use "Paused"
        
        while ($attempt -lt $maxAttempts) {
            Start-Sleep -Seconds $pollIntervalSeconds
            
            $stateInfo = Get-CapacityState -ResourceGroupName $resourceGroupName -CapacityName $capacityName -IsFabricCapacity $isFabricCapacity
            $currentState = $stateInfo.State
            
            Write-Host "  [$([DateTime]::Now.ToString('HH:mm:ss'))] State: $currentState (check $($attempt + 1)/$maxAttempts)" -ForegroundColor Gray
            
            if ($currentState -eq $targetState) {
                Write-Host ""
                Write-Host "Capacity paused successfully!" -ForegroundColor Green
                break
            }
            $attempt++
        }
        
        if ($attempt -ge $maxAttempts) {
            Write-Host "##vso[task.logissue type=error]Timeout: Capacity did not pause within $TimeoutMinutes minutes" -ForegroundColor Red
            Write-Error "Timeout: Capacity did not pause within $TimeoutMinutes minutes. Current state: $currentState"
            exit 1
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
    if ($errorMessage -and ($errorMessage -match "does not have authorization|authorization to perform action")) {
        Write-Host ""
        Write-Host "##vso[task.logissue type=error]Authorization error during capacity $Action operation" -ForegroundColor Red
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
            $providerType = "Microsoft.Fabric"
        }
        else {
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/read" -ForegroundColor Gray
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/resume/action" -ForegroundColor Gray
            Write-Host "  - Microsoft.PowerBIDedicated/capacities/suspend/action" -ForegroundColor Gray
            $providerType = "Microsoft.PowerBIDedicated"
        }
        Write-Host ""
        Write-Host "To fix this issue, grant the Service Principal one of the following roles:" -ForegroundColor Yellow
        Write-Host "  1. 'Contributor' role on the capacity resource, OR" -ForegroundColor White
        Write-Host "  2. 'Contributor' role on the Resource Group: $resourceGroupName, OR" -ForegroundColor White
        Write-Host "  3. 'Contributor' role on the Subscription" -ForegroundColor White
        Write-Host ""
        Write-Host "PowerShell command to grant permissions:" -ForegroundColor Cyan
        $scopePath = "/subscriptions/<SubscriptionId>/resourceGroups/$resourceGroupName/providers/$providerType/capacities/$capacityName"
        Write-Host "  New-AzRoleAssignment -ObjectId <ServicePrincipalObjectId> -RoleDefinitionName Contributor -Scope `"$scopePath`"" -ForegroundColor Gray
        Write-Host ""
        Write-Host "Note: For Power BI Premium capacities (P/EM SKU), pause/resume is not supported." -ForegroundColor Yellow
        Write-Host "      Only Microsoft Fabric (F SKU) and Power BI Embedded (A SKU) capacities can be paused/resumed." -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Error Details: $errorMessage" -ForegroundColor Gray
        Write-Host ""
    }
    else {
        Write-Host ""
        Write-Host "##vso[task.logissue type=error]Unexpected error during capacity operation: $errorMessage" -ForegroundColor Red
        Write-Host "Error Details: $errorMessage" -ForegroundColor Red
    }
    
    $errorMsg = "Failed to $Action capacity: $($_.Exception.Message)"
    Write-Error $errorMsg
    exit 1
}
finally {
    # Disconnect from Azure
    Disconnect-AzAccount -ErrorAction SilentlyContinue | Out-Null
}

#endregion

