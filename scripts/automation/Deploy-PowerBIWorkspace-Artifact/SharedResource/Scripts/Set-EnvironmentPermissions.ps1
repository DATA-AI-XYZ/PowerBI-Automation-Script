<#
.SYNOPSIS
    Ensures pipelines have access to required Azure DevOps environments.
    
.DESCRIPTION
    This script verifies and grants pipeline access to environments (Dev, Test, Prod).
    It can create environments if they don't exist and grant appropriate permissions.
    
.PARAMETER CollectionUri
    Azure DevOps collection URI (from System.TeamFoundationCollectionUri)
    
.PARAMETER Project
    Project name (from System.TeamProject)
    
.PARAMETER Environments
    Array of environment names to configure (e.g., @('PowerBI-Dev', 'PowerBI-Test', 'PowerBI-Prod'))
    
.PARAMETER CreateIfMissing
    If true, creates environments that don't exist. Default: true
    
.PARAMETER GrantToAllPipelines
    If true, grants access to all pipelines. Default: false (more secure to grant individually)
    
.PARAMETER AccessToken
    System access token (from System.AccessToken)
    
.EXAMPLE
    .\Set-EnvironmentPermissions.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject" -Environments @('PowerBI-Dev','PowerBI-Test','PowerBI-Prod')
    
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
    
    [Parameter(Mandatory = $false)]
    [string[]]$Environments = @('PowerBI-Dev', 'PowerBI-Test', 'PowerBI-Prod', 'PowerBI-Sandbox'),
    
    [Parameter(Mandatory = $false)]
    [bool]$CreateIfMissing = $true,
    
    [Parameter(Mandatory = $false)]
    [bool]$GrantToAllPipelines = $false,
    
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
Write-Host "Environment Permissions Check" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Organization: $Organization" -ForegroundColor Yellow
Write-Host "Project: $Project" -ForegroundColor Yellow
Write-Host "Environments: $($Environments -join ', ')" -ForegroundColor Yellow
Write-Host ""

$createdCount = 0
$configuredCount = 0
$skippedCount = 0

try {
    # Get existing environments
    Write-Host "Checking existing environments..." -ForegroundColor Cyan
    $environmentsUrl = "$baseUrl/_apis/distributedtask/environments?api-version=7.1"
    $existingEnvironmentsResponse = Invoke-RestMethod -Uri $environmentsUrl -Headers $headers -Method Get
    $existingEnvironments = $existingEnvironmentsResponse.value
    
    Write-Host "  Found $($existingEnvironments.Count) existing environment(s)" -ForegroundColor Gray
    
    foreach ($envName in $Environments) {
        Write-Host ""
        Write-Host "--- Processing: $envName ---" -ForegroundColor Cyan
        
        # Check if environment exists
        $environment = $existingEnvironments | Where-Object { $_.name -eq $envName } | Select-Object -First 1
        
        if (-not $environment) {
            if ($CreateIfMissing) {
                Write-Host "  ⚠ Environment not found, creating..." -ForegroundColor Yellow
                
                # Create environment
                $createBody = @{
                    name = $envName
                    description = "Auto-created by workspace monitor pipeline"
                } | ConvertTo-Json
                
                try {
                    $environment = Invoke-RestMethod -Uri $environmentsUrl -Headers $headers -Method Post -Body $createBody
                    Write-Host "  ✓ Environment created (ID: $($environment.id))" -ForegroundColor Green
                    $createdCount++
                }
                catch {
                    Write-Warning "  Failed to create environment '$envName': $($_.Exception.Message)"
                    $skippedCount++
                    continue
                }
            }
            else {
                Write-Warning "  Environment not found and CreateIfMissing is false"
                $skippedCount++
                continue
            }
        }
        else {
            Write-Host "  ✓ Environment exists (ID: $($environment.id))" -ForegroundColor Green
        }
        
        # Get Build Service identity for granting permissions
        Write-Host "  Configuring permissions..." -ForegroundColor Cyan
        
        # Get project ID
        $projectUrl = "$baseUrl/../_apis/projects/$([uri]::EscapeDataString($Project))?api-version=7.1"
        $projectResponse = Invoke-RestMethod -Uri $projectUrl -Headers $headers -Method Get
        $projectId = $projectResponse.id
        
        # Build service identity
        $buildServiceName = "$Project Build Service ($Organization)"
        
        # Environment security namespace
        $environmentSecurityNamespace = "83d4c2e6-e57d-4d6e-892b-b87222b7ad20"
        
        # Permission bits for environments
        # Reference: https://learn.microsoft.com/en-us/azure/devops/organizations/security/namespace-reference
        $permissions = @{
            View = 1
            Manage = 2
            Use = 16  # This is the key permission for pipelines to use environments
        }
        
        # Calculate permission mask (View + Use)
        $allowMask = $permissions["View"] + $permissions["Use"]
        
        # Security token for environment
        $token = "$projectId`.$($environment.id)"
        
        # Get Build Service descriptor - Try multiple patterns
        $buildServiceNames = @(
            "$Project Build Service ($Organization)",
            "Project Collection Build Service ($Organization)",
            "Build Service ($Organization)"
        )
        
        $buildServiceDescriptor = $null
        
        foreach ($bsName in $buildServiceNames) {
            try {
                $identityUrl = "$baseUrl/../_apis/identities?searchFilter=General&filterValue=$([uri]::EscapeDataString($bsName))&api-version=7.1"
                $identityResponse = Invoke-RestMethod -Uri $identityUrl -Headers $headers -Method Get -ErrorAction Stop
                
                if ($identityResponse.count -gt 0) {
                    $buildServiceDescriptor = $identityResponse.value[0].descriptor
                    break
                }
            }
            catch {
                continue
            }
        }
        
        if (-not $buildServiceDescriptor) {
            Write-Warning "  Build Service identity not found with any pattern"
            $skippedCount++
            continue
        }
        
        try {
            
            # Set permissions via ACE
            $ace = @{
                token = $token
                merge = $true
                accessControlEntries = @(
                    @{
                        descriptor = $buildServiceDescriptor
                        allow = $allowMask
                        deny = 0
                    }
                )
            } | ConvertTo-Json -Depth 10
            
            $aclUrl = "https://dev.azure.com/$Organization/_apis/AccessControlEntries/$environmentSecurityNamespace`?api-version=7.1"
            Invoke-RestMethod -Uri $aclUrl -Headers $headers -Method Post -Body $ace | Out-Null
            
            Write-Host "  ✓ Permissions configured (View + Use)" -ForegroundColor Green
            $configuredCount++
            
        }
        catch {
            Write-Warning "  Failed to set permissions: $($_.Exception.Message)"
            Write-Host "  Permissions may need to be granted manually" -ForegroundColor Yellow
            $skippedCount++
        }
    }
    
    # Summary
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Summary" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Created: $createdCount" -ForegroundColor $(if ($createdCount -gt 0) { "Green" } else { "White" })
    Write-Host "Configured: $configuredCount" -ForegroundColor $(if ($configuredCount -gt 0) { "Green" } else { "White" })
    Write-Host "Skipped: $skippedCount" -ForegroundColor $(if ($skippedCount -gt 0) { "Yellow" } else { "White" })
    Write-Host ""
    
    if ($configuredCount -gt 0) {
        Write-Host "✓ Environment permissions configured successfully" -ForegroundColor Green
    }
    
}
catch {
    $errorMessage = $_.Exception.Message
    
    # Check if it's a permission error
    if ($errorMessage -match "Access denied" -or $errorMessage -match "403") {
        Write-Warning "Unable to set environment permissions automatically"
        Write-Host ""
        Write-Host "##[warning]Manual Setup Required:" -ForegroundColor Yellow
        Write-Host "The System.AccessToken doesn't have permission to modify environment settings." -ForegroundColor Yellow
        Write-Host "Please set permissions manually via Azure DevOps UI:" -ForegroundColor Yellow
        Write-Host "1. Go to Pipelines → Environments" -ForegroundColor White
        Write-Host "2. Select each environment (PowerBI-Dev, PowerBI-Test, PowerBI-Prod)" -ForegroundColor White
        Write-Host "3. Go to 'Security' tab" -ForegroundColor White
        Write-Host "4. Add 'Project Collection Build Service' with 'User' role" -ForegroundColor White
        Write-Host ""
    }
    else {
        Write-Warning "Failed to check/set environment permissions: $errorMessage"
        Write-Host "Pipeline will continue, but may require manual environment approval." -ForegroundColor Yellow
        Write-Host ""
    }
}

Write-Host "========================================" -ForegroundColor Cyan

