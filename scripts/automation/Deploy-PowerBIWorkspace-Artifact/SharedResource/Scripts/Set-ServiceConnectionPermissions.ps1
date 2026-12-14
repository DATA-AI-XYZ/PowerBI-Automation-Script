<#
.SYNOPSIS
    Ensures pipelines have access to required service connections.
    
.DESCRIPTION
    This script verifies and grants pipeline access to Azure service connections.
    It can either grant access to all pipelines (recommended for automation) or
    specific pipelines only.
    
.PARAMETER CollectionUri
    Azure DevOps collection URI (from System.TeamFoundationCollectionUri)
    
.PARAMETER Project
    Project name (from System.TeamProject)
    
.PARAMETER ServiceConnectionName
    Name of the service connection (e.g., 'sc-contoso-pbi-dev')
    
.PARAMETER GrantToAllPipelines
    If true, grants access to all pipelines. If false, only grants to specific pipelines.
    Default: true (recommended for automation scenarios)
    
.PARAMETER AccessToken
    System access token (from System.AccessToken)
    
.EXAMPLE
    .\Set-ServiceConnectionPermissions.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject" -ServiceConnectionName "Azure-Connection"
    
.NOTES
    Version: 1.0.0
    Author: Power BI Deployment Team
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$CollectionUri,
    
    [Parameter(Mandatory = $true)]
    [string]$Project,
    
    [Parameter(Mandatory = $true)]
    [string]$ServiceConnectionName,
    
    [Parameter(Mandatory = $false)]
    [bool]$GrantToAllPipelines = $true,
    
    [Parameter(Mandatory = $false)]
    [string]$AccessToken = $env:SYSTEM_ACCESSTOKEN
)

$ErrorActionPreference = 'Stop'

# Extract organization from collection URI
$Organization = $null
if ($CollectionUri -match 'https://dev\.azure\.com/([^/]+)') {
    $Organization = $matches[1].TrimEnd('/')
}
elseif ($CollectionUri -match 'https://([^\.]+)\.visualstudio\.com') {
    $Organization = $matches[1]
}

if (-not $Organization) {
    Write-Error "Could not extract organization name from: $CollectionUri"
    exit 1
}

# Validate access token
if ([string]::IsNullOrWhiteSpace($AccessToken)) {
    Write-Error "System.AccessToken is required. Ensure pipeline has access to OAuth token."
    exit 1
}

# Setup authentication
$base64AuthInfo = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$AccessToken"))
$headers = @{
    Authorization = "Basic $base64AuthInfo"
    "Content-Type" = "application/json"
}

$baseUrl = "https://dev.azure.com/$Organization/$Project"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Service Connection Permissions Check" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Organization: $Organization" -ForegroundColor Yellow
Write-Host "Project: $Project" -ForegroundColor Yellow
Write-Host "Service Connection: $ServiceConnectionName" -ForegroundColor Yellow
Write-Host ""

try {
    # Get service connection by name
    Write-Host "Locating service connection..." -ForegroundColor Cyan
    
    # Try different API endpoints
    $serviceConnection = $null
    $serviceConnectionId = $null
    
    # Try method 1: Query by endpoint name directly (most reliable)
    try {
        $encodedName = [uri]::EscapeDataString($ServiceConnectionName)
        $serviceEndpointsUrl = "$baseUrl/_apis/serviceendpoint/endpoints?endpointNames=$encodedName&api-version=7.1"
        Write-Host "  Trying: Query by name..." -ForegroundColor Gray
        $endpointsResponse = Invoke-RestMethod -Uri $serviceEndpointsUrl -Headers $headers -Method Get -ErrorAction Stop
        
        if ($endpointsResponse.value -and $endpointsResponse.value.Count -gt 0) {
            $serviceConnection = $endpointsResponse.value[0]
            Write-Host "  ✓ Found via name query" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "  Name query failed: $($_.Exception.Message)" -ForegroundColor Gray
    }
    
    # Try method 2: Get all endpoints and filter
    if (-not $serviceConnection) {
        try {
            Write-Host "  Trying: List all endpoints..." -ForegroundColor Gray
            $serviceEndpointsUrl = "$baseUrl/_apis/serviceendpoint/endpoints?api-version=7.1"
            $endpointsResponse = Invoke-RestMethod -Uri $serviceEndpointsUrl -Headers $headers -Method Get -ErrorAction Stop
            
            if ($endpointsResponse.value -and $endpointsResponse.value.Count -gt 0) {
                Write-Host "  Found $($endpointsResponse.value.Count) endpoints, searching for '$ServiceConnectionName'..." -ForegroundColor Gray
                $serviceConnection = $endpointsResponse.value | Where-Object { $_.name -eq $ServiceConnectionName } | Select-Object -First 1
                if ($serviceConnection) {
                    Write-Host "  ✓ Found via list filter" -ForegroundColor Green
                }
            }
        }
        catch {
            Write-Host "  List endpoints failed: $($_.Exception.Message)" -ForegroundColor Gray
        }
    }
    
    # Try method 3: Include failed endpoints
    if (-not $serviceConnection) {
        try {
            Write-Host "  Trying: Include failed endpoints..." -ForegroundColor Gray
            $serviceEndpointsUrl = "$baseUrl/_apis/serviceendpoint/endpoints?includeFailed=true&api-version=7.1"
            $endpointsResponse = Invoke-RestMethod -Uri $serviceEndpointsUrl -Headers $headers -Method Get -ErrorAction Stop
            
            if ($endpointsResponse.value -and $endpointsResponse.value.Count -gt 0) {
                $serviceConnection = $endpointsResponse.value | Where-Object { $_.name -eq $ServiceConnectionName } | Select-Object -First 1
                if ($serviceConnection) {
                    Write-Host "  ✓ Found (may be in failed state)" -ForegroundColor Yellow
                }
            }
        }
        catch {
            Write-Host "  Include failed query failed: $($_.Exception.Message)" -ForegroundColor Gray
        }
    }
    
    if (-not $serviceConnection) {
        Write-Host ""
        Write-Host "##[warning]Service connection '$ServiceConnectionName' not found or not accessible" -ForegroundColor Yellow
        Write-Host ""
        Write-Host "ℹ This is usually OK - the service connection exists but System.AccessToken" -ForegroundColor Cyan
        Write-Host "  doesn't have permission to query it via API. The pipeline can still USE" -ForegroundColor Cyan
        Write-Host "  the service connection if 'Grant access to all pipelines' is enabled." -ForegroundColor Cyan
        Write-Host ""
        Write-Host "To verify manually:" -ForegroundColor Yellow
        Write-Host "  1. Go to Project Settings → Service connections" -ForegroundColor White
        Write-Host "  2. Verify the service connection name is exactly: '$ServiceConnectionName'" -ForegroundColor White
        Write-Host "  3. Click on it → Security → Ensure 'Grant access permission to all pipelines' is enabled" -ForegroundColor White
        Write-Host ""
        Write-Host "✓ Continuing pipeline execution..." -ForegroundColor Green
        return
    }
    
    $serviceConnectionId = $serviceConnection.id
    Write-Host "  ✓ Service Connection ID: $serviceConnectionId" -ForegroundColor Green
    
    # Check current authorization settings
    Write-Host "Checking authorization settings..." -ForegroundColor Cyan
    $authUrl = "$baseUrl/_apis/pipelines/pipelinePermissions/endpoint/$serviceConnectionId`?api-version=7.1-preview.1"
    
    $currentAuth = $null
    try {
        $currentAuth = Invoke-RestMethod -Uri $authUrl -Headers $headers -Method Get -ErrorAction SilentlyContinue
    }
    catch {
        Write-Host "  No existing authorizations found" -ForegroundColor Gray
    }
    
    # Check if "all pipelines" access is already granted
    if ($currentAuth -and $currentAuth.allPipelines -and $currentAuth.allPipelines.authorized) {
        Write-Host "  ✓ All pipelines already have access to service connection" -ForegroundColor Green
        return
    }
    
    if ($GrantToAllPipelines) {
        Write-Host "  ⚠ Granting access to all pipelines..." -ForegroundColor Yellow
        
        # Grant access to all pipelines
        $authBody = @{
            allPipelines = @{
                authorized = $true
                authorizedBy = $null
                authorizedOn = $null
            }
            pipelines = @()
            resource = @{
                id = $serviceConnectionId
                type = "endpoint"
            }
        } | ConvertTo-Json -Depth 10
        
        $patchUrl = "$baseUrl/_apis/pipelines/pipelinePermissions/endpoint/$serviceConnectionId`?api-version=7.1-preview.1"
        Invoke-RestMethod -Uri $patchUrl -Headers $headers -Method Patch -Body $authBody | Out-Null
        
        Write-Host "  ✓ All pipelines granted access to service connection" -ForegroundColor Green
    }
    else {
        Write-Host "  ℹ Grant to all pipelines is disabled" -ForegroundColor Gray
        Write-Host "  Pipelines will need to request access individually" -ForegroundColor Gray
    }
    
    Write-Host ""
}
catch {
    $errorMessage = $_.Exception.Message
    
    # Check if it's a permission error
    if ($errorMessage -match "Access denied" -or $errorMessage -match "403") {
        Write-Warning "Unable to set service connection permissions automatically"
        Write-Host ""
        Write-Host "##[warning]Manual Setup Required:" -ForegroundColor Yellow
        Write-Host "The System.AccessToken doesn't have permission to modify service connection settings." -ForegroundColor Yellow
        Write-Host "Please set permissions manually via Azure DevOps UI:" -ForegroundColor Yellow
        Write-Host "1. Go to Project Settings → Service connections" -ForegroundColor White
        Write-Host "2. Select '$ServiceConnectionName'" -ForegroundColor White
        Write-Host "3. Click on 'Security' or '...' → 'Security'" -ForegroundColor White
        Write-Host "4. Check 'Grant access permission to all pipelines'" -ForegroundColor White
        Write-Host ""
    }
    else {
        Write-Warning "Failed to check/set service connection permissions: $errorMessage"
        Write-Host "Pipeline will continue, but may require manual permission approval." -ForegroundColor Yellow
        Write-Host ""
    }
}

Write-Host "========================================" -ForegroundColor Cyan

