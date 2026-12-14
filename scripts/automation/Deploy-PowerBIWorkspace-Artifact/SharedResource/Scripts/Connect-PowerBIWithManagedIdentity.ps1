<#
.SYNOPSIS
    Connects to Power BI Service using Azure Managed Identity authentication.

.DESCRIPTION
    This script authenticates to Power BI Service using Azure Managed Identity.
    It supports both System Assigned and User Assigned Managed Identities.
    Designed for use in Azure DevOps pipelines, Azure Functions, and other Azure-hosted services.

.PARAMETER TenantId
    Azure AD Tenant ID. Required for authentication.

.PARAMETER UserAssignedIdentityClientId
    Optional. Client ID of User Assigned Managed Identity. If not provided, uses System Assigned Managed Identity.

.PARAMETER PowerBIResourceId
    Optional. Power BI Service resource ID. Defaults to standard Power BI resource ID.

.EXAMPLE
    Connect-PowerBIWithManagedIdentity -TenantId "12345678-1234-1234-1234-123456789012"

.EXAMPLE
    Connect-PowerBIWithManagedIdentity -TenantId "12345678-1234-1234-1234-123456789012" -UserAssignedIdentityClientId "87654321-4321-4321-4321-210987654321"

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: Az.Accounts, MicrosoftPowerBIMgmt PowerShell modules
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$UserAssignedIdentityClientId,

    [Parameter(Mandatory = $false)]
    [string]$PowerBIResourceId = "https://analysis.windows.net/powerbi/api"
)

#Requires -Modules @{ModuleName = 'Az.Accounts'; ModuleVersion = '2.0.0'}
#Requires -Modules @{ModuleName = 'MicrosoftPowerBIMgmt'; ModuleVersion = '1.2.0'}

$ErrorActionPreference = 'Stop'

<#
.SYNOPSIS
    Gets an access token using Managed Identity
#>
function Get-ManagedIdentityToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ResourceId,

        [Parameter(Mandatory = $false)]
        [string]$UserAssignedIdentityClientId
    )

    try {
        # Determine the endpoint URL based on whether we're using User Assigned or System Assigned Managed Identity
        $endpoint = if ($UserAssignedIdentityClientId) {
            "http://169.254.169.254/metadata/identity/oauth2/token?api-version=2018-02-01&resource=$([System.Web.HttpUtility]::UrlEncode($ResourceId))&client_id=$UserAssignedIdentityClientId"
        }
        else {
            "http://169.254.169.254/metadata/identity/oauth2/token?api-version=2018-02-01&resource=$([System.Web.HttpUtility]::UrlEncode($ResourceId))"
        }

        Write-Verbose "Requesting token from Managed Identity endpoint..."
        Write-Verbose "Endpoint: $endpoint"

        # Request token from Managed Identity endpoint
        $headers = @{
            Metadata = "true"
        }

        $response = Invoke-RestMethod -Uri $endpoint -Method Get -Headers $headers -ErrorAction Stop

        if (-not $response.access_token) {
            throw "Failed to retrieve access token from Managed Identity endpoint"
        }

        Write-Verbose "Successfully retrieved access token"
        return $response.access_token
    }
    catch {
        $errorMessage = "Failed to get Managed Identity token: $_"
        Write-Error $errorMessage
        throw
    }
}

<#
.SYNOPSIS
    Creates a PSCredential object from an access token
#>
function New-PowerBICredentialFromToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$AccessToken
    )

    try {
        # Create a secure string from the access token
        $secureToken = ConvertTo-SecureString -String $AccessToken -AsPlainText -Force

        # Create PSCredential with token as password
        # Note: Power BI uses the token as the password, username can be empty or any value
        $credential = New-Object System.Management.Automation.PSCredential("ManagedIdentity", $secureToken)

        return $credential
    }
    catch {
        Write-Error "Failed to create credential from token: $_"
        throw
    }
}

<#
.SYNOPSIS
    Connects to Power BI Service using Managed Identity
#>
function Connect-PowerBIWithManagedIdentity {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,

        [Parameter(Mandatory = $false)]
        [string]$UserAssignedIdentityClientId,

        [Parameter(Mandatory = $false)]
        [string]$PowerBIResourceId = "https://analysis.windows.net/powerbi/api"
    )

    try {
        Write-Host "Connecting to Power BI Service using Managed Identity..." -ForegroundColor Cyan

        # Validate we're running in an Azure environment
        $metadataEndpoint = "http://169.254.169.254/metadata/instance?api-version=2021-02-01"
        try {
            $metadataResponse = Invoke-RestMethod -Uri $metadataEndpoint -Method Get -Headers @{Metadata = "true"} -TimeoutSec 2 -ErrorAction Stop
            Write-Verbose "Confirmed running in Azure environment"
        }
        catch {
            Write-Warning "Managed Identity endpoint not accessible. This script is designed for Azure-hosted resources."
            Write-Warning "If running locally, consider using Connect-PowerBIServiceAccount with service principal credentials."
        }

        # Get access token using Managed Identity
        Write-Verbose "Retrieving access token for Power BI Service..."
        $accessToken = Get-ManagedIdentityToken -ResourceId $PowerBIResourceId -UserAssignedIdentityClientId $UserAssignedIdentityClientId

        # Alternative approach: Use Az.Accounts module with Managed Identity
        Write-Verbose "Authenticating to Azure AD..."
        
        # Connect to Azure using Managed Identity
        if ($UserAssignedIdentityClientId) {
            Connect-AzAccount -Identity -AccountId $UserAssignedIdentityClientId -TenantId $TenantId | Out-Null
            Write-Verbose "Connected using User Assigned Managed Identity: $UserAssignedIdentityClientId"
        }
        else {
            Connect-AzAccount -Identity -TenantId $TenantId | Out-Null
            Write-Verbose "Connected using System Assigned Managed Identity"
        }

        # Get the access token for Power BI
        $context = Get-AzContext
        $token = [Microsoft.Azure.Commands.Common.Authentication.AzureSession]::Instance.AuthenticationFactory.Authenticate(
            $context.Account,
            $context.Environment,
            $context.Tenant.Id,
            $null,
            [Microsoft.Azure.Commands.Common.Authentication.ShowDialog]::Never,
            $null,
            $PowerBIResourceId
        ).AccessToken

        # Connect to Power BI using the token
        Write-Verbose "Connecting to Power BI Service..."
        
        # Create credential from token
        $secureToken = ConvertTo-SecureString -String $token -AsPlainText -Force
        $credential = New-Object System.Management.Automation.PSCredential("ManagedIdentity", $secureToken)

        # Connect to Power BI Service
        Connect-PowerBIServiceAccount -Credential $credential -TenantId $TenantId

        # Verify connection
        $workspaces = Get-PowerBIWorkspace -ErrorAction SilentlyContinue
        if ($null -ne $workspaces) {
            Write-Host "Successfully connected to Power BI Service!" -ForegroundColor Green
            Write-Host "Managed Identity Type: $(if ($UserAssignedIdentityClientId) { 'User Assigned' } else { 'System Assigned' })" -ForegroundColor Green
            Write-Host "Tenant ID: $TenantId" -ForegroundColor Green
            Write-Verbose "Found $($workspaces.Count) accessible workspaces"
        }
        else {
            Write-Warning "Connected but unable to retrieve workspaces. Verify Managed Identity has Power BI permissions."
        }

        return $true
    }
    catch {
        Write-Error "Failed to connect to Power BI Service using Managed Identity: $_"
        Write-Error "Error details: $($_.Exception.Message)"
        
        # Provide troubleshooting guidance
        Write-Host "`nTroubleshooting Tips:" -ForegroundColor Yellow
        Write-Host "1. Verify Managed Identity is enabled on the Azure resource" -ForegroundColor Yellow
        Write-Host "2. Ensure the Managed Identity has Power BI Service permissions" -ForegroundColor Yellow
        Write-Host "3. Check that the Tenant ID is correct" -ForegroundColor Yellow
        if ($UserAssignedIdentityClientId) {
            Write-Host "4. Verify User Assigned Identity Client ID is correct" -ForegroundColor Yellow
        }
        Write-Host "5. Ensure the script is running in an Azure-hosted environment" -ForegroundColor Yellow
        
        throw
    }
}

# Main execution
try {
    $result = Connect-PowerBIWithManagedIdentity `
        -TenantId $TenantId `
        -UserAssignedIdentityClientId $UserAssignedIdentityClientId `
        -PowerBIResourceId $PowerBIResourceId

    if ($result) {
        Write-Host "`nPower BI authentication completed successfully!" -ForegroundColor Green
    }
}
catch {
    Write-Error "Script execution failed: $_"
    exit 1
}

