<#
.SYNOPSIS
    Connects to Azure using Managed Identity authentication.

.DESCRIPTION
    This script authenticates to Azure using Azure Managed Identity.
    It supports both System Assigned and User Assigned Managed Identities.
    Designed for use in Azure-hosted services like Azure VMs, App Services, and Azure Functions.

.PARAMETER TenantId
    Azure AD Tenant ID. Required for authentication.

.PARAMETER UserAssignedIdentityClientId
    Optional. Client ID of User Assigned Managed Identity. If not provided, uses System Assigned Managed Identity.

.EXAMPLE
    Connect-AzureWithManagedIdentity -TenantId "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    Connect-AzureWithManagedIdentity -TenantId "12345678-1234-1234-1234-123456789012" -UserAssignedIdentityClientId "87654321-4321-4321-4321-210987654321"

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: Az.Accounts PowerShell module
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$UserAssignedIdentityClientId
)

#Requires -Modules @{ModuleName = 'Az.Accounts'; ModuleVersion = '2.0.0'}

$ErrorActionPreference = 'Stop'

try {
    Write-Host "Connecting to Azure using Managed Identity..." -ForegroundColor Cyan

    # Validate we're running in an Azure environment
    $metadataEndpoint = "http://169.254.169.254/metadata/instance?api-version=2021-02-01"
    try {
        $metadataResponse = Invoke-RestMethod -Uri $metadataEndpoint -Method Get -Headers @{Metadata = "true"} -TimeoutSec 2 -ErrorAction Stop
        Write-Verbose "Confirmed running in Azure environment"
    }
    catch {
        Write-Warning "Managed Identity endpoint not accessible. This script is designed for Azure-hosted resources."
        Write-Warning "If running locally, consider using Connect-AzureWithServicePrincipal with service principal credentials."
    }

    # Connect to Azure using Managed Identity
    Write-Verbose "Authenticating to Azure AD using Managed Identity..."
    
    if ($UserAssignedIdentityClientId) {
        Connect-AzAccount -Identity -AccountId $UserAssignedIdentityClientId -TenantId $TenantId | Out-Null
        Write-Verbose "Connected using User Assigned Managed Identity: $UserAssignedIdentityClientId"
    }
    else {
        Connect-AzAccount -Identity -TenantId $TenantId | Out-Null
        Write-Verbose "Connected using System Assigned Managed Identity"
    }

    # Verify connection
    $azContext = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -ne $azContext) {
        Write-Host "Successfully connected to Azure!" -ForegroundColor Green
        Write-Host "Managed Identity Type: $(if ($UserAssignedIdentityClientId) { 'User Assigned' } else { 'System Assigned' })" -ForegroundColor Green
        Write-Host "Tenant ID: $TenantId" -ForegroundColor Green
        Write-Host "Subscription: $($azContext.Subscription.Name) ($($azContext.Subscription.Id))" -ForegroundColor Green
        
        # Try to verify we can list resource groups (confirms permissions)
        try {
            $resourceGroups = Get-AzResourceGroup -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($resourceGroups) {
                Write-Verbose "Connection verified - can access Azure resources"
            }
        }
        catch {
            Write-Warning "Connected but unable to list resource groups. Verify Managed Identity has appropriate Azure RBAC permissions."
        }
    }
    else {
        Write-Warning "Connected but unable to retrieve Azure context. Verify Managed Identity permissions."
    }

    return $true
}
catch {
    Write-Error "Failed to connect to Azure using Managed Identity: $_"
    Write-Error "Error details: $($_.Exception.Message)"
    
    # Provide troubleshooting guidance
    Write-Host "`nTroubleshooting Tips:" -ForegroundColor Yellow
    Write-Host "1. Verify Managed Identity is enabled on the Azure resource" -ForegroundColor Yellow
    Write-Host "2. Ensure the Managed Identity has appropriate Azure RBAC permissions" -ForegroundColor Yellow
    Write-Host "3. Check that the Tenant ID is correct" -ForegroundColor Yellow
    if ($UserAssignedIdentityClientId) {
        Write-Host "4. Verify User Assigned Identity Client ID is correct" -ForegroundColor Yellow
    }
    Write-Host "5. Ensure the script is running in an Azure-hosted environment" -ForegroundColor Yellow
    Write-Host "6. Verify Az.Accounts module is installed (Install-Module -Name Az.Accounts)" -ForegroundColor Yellow
    
    throw
}

