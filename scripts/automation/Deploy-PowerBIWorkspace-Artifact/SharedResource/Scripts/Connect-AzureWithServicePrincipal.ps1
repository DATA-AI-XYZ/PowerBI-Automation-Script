<#
.SYNOPSIS
    Connects to Azure using Service Principal authentication.

.DESCRIPTION
    This script authenticates to Azure using Service Principal credentials.
    Useful for automation scenarios where Managed Identity is not available.
    Credentials should be retrieved from Azure Key Vault or secure storage.

.PARAMETER TenantId
    Azure AD Tenant ID.

.PARAMETER ClientId
    Service Principal Application (Client) ID.

.PARAMETER ClientSecret
    Service Principal Client Secret (SecureString).

.EXAMPLE
    $tenantId = "12345678-1234-1234-1234-123456789012"
    $clientId = "87654321-4321-4321-4321-210987654321"
    $clientSecret = (Get-AzKeyVaultSecret -VaultName "my-keyvault" -Name "sp-secret").SecretValue
    Connect-AzureWithServicePrincipal -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: Az.Accounts PowerShell module
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [SecureString]$ClientSecret
)

#Requires -Modules @{ModuleName = 'Az.Accounts'; ModuleVersion = '2.0.0'}

$ErrorActionPreference = 'Stop'

try {
    Write-Host "Connecting to Azure using Service Principal..." -ForegroundColor Cyan

    # Connect to Azure using Service Principal
    # Create PSCredential with ClientId as username and ClientSecret as password
    $credential = New-Object System.Management.Automation.PSCredential($ClientId, $ClientSecret)

    # Connect using Service Principal authentication
    $context = Connect-AzAccount `
        -ServicePrincipal `
        -Credential $credential `
        -TenantId $TenantId `
        -ErrorAction Stop

    # Verify connection by attempting to get context
    $azContext = Get-AzContext -ErrorAction SilentlyContinue
    if ($null -ne $azContext) {
        Write-Host "Successfully connected to Azure!" -ForegroundColor Green
        Write-Host "Service Principal: $ClientId" -ForegroundColor Green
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
            Write-Warning "Connected but unable to list resource groups. Verify Service Principal has appropriate permissions."
        }
    }
    else {
        Write-Warning "Connected but unable to retrieve Azure context. Verify Service Principal permissions."
    }

    return $true
}
catch {
    Write-Error "Failed to connect to Azure using Service Principal: $_"
    Write-Error "Error details: $($_.Exception.Message)"
    
    Write-Host "`nTroubleshooting Tips:" -ForegroundColor Yellow
    Write-Host "1. Verify Service Principal credentials are correct" -ForegroundColor Yellow
    Write-Host "2. Ensure Service Principal has appropriate Azure RBAC permissions" -ForegroundColor Yellow
    Write-Host "3. Check that the Tenant ID is correct" -ForegroundColor Yellow
    Write-Host "4. Verify Service Principal is not expired or disabled" -ForegroundColor Yellow
    Write-Host "5. Ensure Az.Accounts module is installed (Install-Module -Name Az.Accounts)" -ForegroundColor Yellow
    
    throw
}

