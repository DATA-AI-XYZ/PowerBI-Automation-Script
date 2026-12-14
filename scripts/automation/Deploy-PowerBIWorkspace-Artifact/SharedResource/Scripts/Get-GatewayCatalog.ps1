<#
.SYNOPSIS
    Retrieves Power BI gateway information and updates the gateway catalog.

.DESCRIPTION
    Queries the Power BI API to get all gateways, datasources, and users,
    then updates the PBI-Gateway catalog files.

.PARAMETER OutputPath
    Path to the PBI-Gateway folder. Defaults to auto-detect.

.EXAMPLE
    .\Get-GatewayCatalog.ps1
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$OutputPath = "",
    
    [Parameter(Mandatory = $false)]
    [string]$AccessToken = ""
)

$ErrorActionPreference = 'Stop'

# Auto-detect output path
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $scriptDir = $PSScriptRoot
    if (-not [string]::IsNullOrEmpty($scriptDir)) {
        $OutputPath = Join-Path (Split-Path $scriptDir -Parent) "PBI-Gateway"
    }
    else {
        $currentDir = Get-Location
        $OutputPath = Join-Path $currentDir "BI_Platform_Project/SharedResource/PBI-Gateway"
    }
}

# Ensure output directories exist
$catalogPath = Join-Path $OutputPath "Catalog"
if (-not (Test-Path $catalogPath)) {
    New-Item -ItemType Directory -Path $catalogPath -Force | Out-Null
}

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Updating Power BI Gateway Catalog" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Output Path: $OutputPath" -ForegroundColor Yellow

# Helper function for REST API calls
function Invoke-PowerBIApi {
    param(
        [string]$Url,
        [string]$Method = "GET",
        [string]$Token
    )
    $headers = @{
        "Authorization" = "Bearer $Token"
        "Content-Type"  = "application/json"
    }
    Invoke-RestMethod -Uri $Url -Method $Method -Headers $headers
}

try {
    # Check if access token provided
    if ([string]::IsNullOrEmpty($AccessToken)) {
        Write-Host "No access token provided. Please pass -AccessToken parameter." -ForegroundColor Red
        Write-Host "Exiting without changes." -ForegroundColor Yellow
        exit 0
    }

    # Get all gateways
    Write-Host "`nRetrieving gateways..." -ForegroundColor Cyan
    $gatewaysResponse = Invoke-PowerBIApi -Url "https://api.powerbi.com/v1.0/myorg/gateways" -Token $AccessToken
    $gateways = $gatewaysResponse.value
    if (-not $gateways) { $gateways = @() }

    if (-not $gateways -or $gateways.Count -eq 0) {
        Write-Host "No gateways found." -ForegroundColor Yellow
        exit 0
    }

    Write-Host "Found $($gateways.Count) gateway(s)" -ForegroundColor Green

    # Build master gateway list
    $masterGateways = @{
        _description = "Master list of all Power BI gateways - Auto-generated"
        lastUpdated  = (Get-Date -Format "yyyy-MM-ddTHH:mm:ssZ")
        gateways     = @()
    }

    # Process each gateway
    foreach ($gateway in $gateways) {
        Write-Host "`nProcessing gateway: $($gateway.name)" -ForegroundColor Yellow
        
        # Add to master list
        $masterGateways.gateways += @{
            name      = $gateway.name
            gatewayId = $gateway.id
        }

        # Get datasources for this gateway
        $datasources = @()
        try {
            $dsResponse = Invoke-PowerBIApi -Url "https://api.powerbi.com/v1.0/myorg/gateways/$($gateway.id)/datasources" -Token $AccessToken
            foreach ($ds in $dsResponse.value) {
                $datasources += @{
                    datasourceName    = $ds.datasourceName
                    datasourceId      = $ds.id
                    type              = $ds.datasourceType
                    connectionDetails = $ds.connectionDetails
                }
            }
            Write-Host "  Found $($datasources.Count) datasource(s)" -ForegroundColor Green
        }
        catch {
            Write-Warning "  Could not retrieve datasources: $_"
        }

        # Get users for this gateway (requires admin permissions)
        $users = @()
        try {
            # Note: This endpoint may require admin permissions
            $usersResponse = Invoke-PowerBIApi -Url "https://api.powerbi.com/v1.0/myorg/gateways/$($gateway.id)/permissions" -Token $AccessToken
            if ($usersResponse.value) {
                foreach ($user in $usersResponse.value) {
                    $users += @{
                        name = $user.principalId
                        role = $user.allowedDataSourceTypes -join ", "
                    }
                }
            }
            Write-Host "  Found $($users.Count) user(s)" -ForegroundColor Green
        }
        catch {
            Write-Host "  Could not retrieve users (may require admin permissions)" -ForegroundColor Yellow
        }

        # Create gateway catalog file
        $gatewayFileName = "gw_$($gateway.name -replace '[^a-zA-Z0-9-_]', '-').json"
        $gatewayFilePath = Join-Path $catalogPath $gatewayFileName

        $gatewayConfig = @{
            gatewayName = $gateway.name
            gatewayId   = $gateway.id
            type        = $gateway.type
            lastUpdated = (Get-Date -Format "yyyy-MM-ddTHH:mm:ssZ")
            datasources = $datasources
            users       = $users
        }

        $gatewayConfig | ConvertTo-Json -Depth 10 | Set-Content -Path $gatewayFilePath -Force
        Write-Host "  Saved: $gatewayFileName" -ForegroundColor Green
    }

    # Save master gateway list
    $masterPath = Join-Path $OutputPath "_Gateways.json"
    $masterGateways | ConvertTo-Json -Depth 10 | Set-Content -Path $masterPath -Force
    Write-Host "`nSaved master gateway list: _Gateways.json" -ForegroundColor Green

    # Clean up old gateway files that no longer exist
    $existingFiles = Get-ChildItem -Path $catalogPath -Filter "gw_*.json"
    $currentGatewayFiles = $gateways | ForEach-Object { "gw_$($_.name -replace '[^a-zA-Z0-9-_]', '-').json" }
    
    foreach ($file in $existingFiles) {
        if ($file.Name -notin $currentGatewayFiles) {
            Write-Host "Removing obsolete gateway file: $($file.Name)" -ForegroundColor Yellow
            Remove-Item $file.FullName -Force
        }
    }

    Write-Host "`n========================================" -ForegroundColor Green
    Write-Host "Gateway Catalog Updated Successfully!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
}
catch {
    Write-Error "Failed to update gateway catalog: $_"
    exit 1
}

