<#
.SYNOPSIS
    Connects to Power BI Service using Service Principal authentication.

.DESCRIPTION
    Alternative authentication method using Service Principal credentials.
    Useful for local development or when Managed Identity is not available.
    Credentials should be retrieved from Azure Key Vault or secure storage.

.PARAMETER TenantId
    Azure AD Tenant ID.

.PARAMETER ClientId
    Service Principal Application (Client) ID.

.PARAMETER ClientSecret
    Service Principal Client Secret.

.EXAMPLE
    $tenantId = "12345678-1234-1234-1234-123456789012"
    $clientId = "87654321-4321-4321-4321-210987654321"
    $clientSecret = (Get-AzKeyVaultSecret -VaultName "my-keyvault" -Name "pbi-sp-secret").SecretValue
    Connect-PowerBIWithServicePrincipal -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: MicrosoftPowerBIMgmt PowerShell module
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

#Requires -Modules @{ModuleName = 'MicrosoftPowerBIMgmt'; ModuleVersion = '1.2.0'}

$ErrorActionPreference = 'Stop'

try {
    Write-Host "Connecting to Power BI Service using Service Principal..." -ForegroundColor Cyan

    # Connect to Power BI Service using Service Principal
    # Create PSCredential with ClientId as username and ClientSecret as password
    $credential = New-Object System.Management.Automation.PSCredential($ClientId, $ClientSecret)

    # Connect using Service Principal authentication
    Connect-PowerBIServiceAccount `
        -ServicePrincipal `
        -Credential $credential `
        -TenantId $TenantId

    # Verify connection
    $workspaces = Get-PowerBIWorkspace -ErrorAction SilentlyContinue
    if ($null -ne $workspaces) {
        Write-Host "Successfully connected to Power BI Service!" -ForegroundColor Green
        Write-Host "Service Principal: $ClientId" -ForegroundColor Green
        Write-Host "Tenant ID: $TenantId" -ForegroundColor Green
        Write-Verbose "Found $($workspaces.Count) accessible workspaces"
    }
    else {
        Write-Warning "Connected but unable to retrieve workspaces. Verify Service Principal has Power BI permissions."
    }

    return $true
}
catch {
    Write-Error "Failed to connect to Power BI Service using Service Principal: $_"
    Write-Error "Error details: $($_.Exception.Message)"
    
    Write-Host "`nTroubleshooting Tips:" -ForegroundColor Yellow
    Write-Host "1. Verify Service Principal credentials are correct" -ForegroundColor Yellow
    Write-Host "2. Ensure Service Principal has Power BI Service permissions" -ForegroundColor Yellow
    Write-Host "3. Check that the Tenant ID is correct" -ForegroundColor Yellow
    Write-Host "4. Verify Service Principal is not expired or disabled" -ForegroundColor Yellow
    
    throw
}

