<#
.SYNOPSIS
    Ensures pipelines have access to required variable groups.
    
.DESCRIPTION
    This script verifies that the Build Service has appropriate access to variable groups
    used by workspace deployment pipelines.
    
.PARAMETER CollectionUri
    Azure DevOps collection URI (from System.TeamFoundationCollectionUri)
    
.PARAMETER Project
    Project name (from System.TeamProject)
    
.PARAMETER VariableGroupNames
    Array of variable group names to check/configure
    
.PARAMETER AccessToken
    System access token (from System.AccessToken)
    
.EXAMPLE
    .\Set-VariableGroupPermissions.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject" -VariableGroupNames @('Contoso-PowerBI-Secrets')
    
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
    [string[]]$VariableGroupNames = @('Contoso-PowerBI-Secrets'),
    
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
Write-Host "Variable Group Permissions Check" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Organization: $Organization" -ForegroundColor Yellow
Write-Host "Project: $Project" -ForegroundColor Yellow
Write-Host "Variable Groups: $($VariableGroupNames -join ', ')" -ForegroundColor Yellow
Write-Host ""

$configuredCount = 0
$skippedCount = 0

try {
    # Get all variable groups
    Write-Host "Checking variable groups..." -ForegroundColor Cyan
    $variableGroupsUrl = "$baseUrl/_apis/distributedtask/variablegroups?api-version=7.1"
    $variableGroupsResponse = Invoke-RestMethod -Uri $variableGroupsUrl -Headers $headers -Method Get
    
    Write-Host "  Found $($variableGroupsResponse.count) variable group(s)" -ForegroundColor Gray
    
    # Get project ID for permission tokens
    $projectUrl = "$baseUrl/../_apis/projects/$([uri]::EscapeDataString($Project))?api-version=7.1"
    $projectResponse = Invoke-RestMethod -Uri $projectUrl -Headers $headers -Method Get
    $projectId = $projectResponse.id
    
    # Get Build Service identity - Try multiple patterns
    $buildServiceNames = @(
        "$Project Build Service ($Organization)",
        "Project Collection Build Service ($Organization)",
        "Build Service ($Organization)"
    )
    
    $buildServiceDescriptor = $null
    
    foreach ($buildServiceName in $buildServiceNames) {
        try {
            $identityUrl = "$baseUrl/../_apis/identities?searchFilter=General&filterValue=$([uri]::EscapeDataString($buildServiceName))&api-version=7.1"
            $identityResponse = Invoke-RestMethod -Uri $identityUrl -Headers $headers -Method Get -ErrorAction Stop
            
            if ($identityResponse.count -gt 0) {
                $buildServiceDescriptor = $identityResponse.value[0].descriptor
                Write-Host "  ✓ Found Build Service: $buildServiceName" -ForegroundColor Green
                break
            }
        }
        catch {
            continue
        }
    }
    
    if (-not $buildServiceDescriptor) {
        Write-Warning "Build Service identity not found with any known pattern"
        Write-Warning "Skipping variable group permission setup"
        return
    }
    
    # Library security namespace
    $librarySecurityNamespace = "83e28ad4-2d72-4ceb-97b0-c7726d5502c3"
    
    # Permission bits for variable groups
    $permissions = @{
        View = 1
        Administer = 2
        Use = 16  # This is the key permission for pipelines to use variable groups
    }
    
    # Calculate permission mask (View + Use)
    $allowMask = $permissions["View"] + $permissions["Use"]
    
    foreach ($vgName in $VariableGroupNames) {
        Write-Host ""
        Write-Host "--- Processing: $vgName ---" -ForegroundColor Cyan
        
        # Find variable group
        $variableGroup = $variableGroupsResponse.value | Where-Object { $_.name -eq $vgName } | Select-Object -First 1
        
        if (-not $variableGroup) {
            Write-Warning "  Variable group '$vgName' not found"
            Write-Host "  Available variable groups:" -ForegroundColor Yellow
            $variableGroupsResponse.value | ForEach-Object { Write-Host "    - $($_.name)" -ForegroundColor Gray }
            $skippedCount++
            continue
        }
        
        Write-Host "  ✓ Variable group found (ID: $($variableGroup.id))" -ForegroundColor Green
        
        # Security token for variable group
        $token = "Library/$projectId/$($variableGroup.id)"
        
        # Check current permissions
        Write-Host "  Checking permissions..." -ForegroundColor Cyan
        $aclGetUrl = "https://dev.azure.com/$Organization/_apis/AccessControlLists/$librarySecurityNamespace`?token=$([uri]::EscapeDataString($token))&api-version=7.1"
        
        $currentPermissions = $null
        try {
            $aclResponse = Invoke-RestMethod -Uri $aclGetUrl -Headers $headers -Method Get
            $currentPermissions = $aclResponse.value.acesDictionary.$buildServiceDescriptor
        }
        catch {
            Write-Host "    No existing permissions found" -ForegroundColor Gray
        }
        
        # Check if required permissions are set
        $hasViewPermission = $currentPermissions -and ($currentPermissions.allow -band $permissions["View"])
        $hasUsePermission = $currentPermissions -and ($currentPermissions.allow -band $permissions["Use"])
        
        if ($hasViewPermission -and $hasUsePermission) {
            Write-Host "  ✓ Permissions already configured (View + Use)" -ForegroundColor Green
            $configuredCount++
            continue
        }
        
        # Set permissions
        Write-Host "  ⚠ Setting permissions..." -ForegroundColor Yellow
        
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
        
        $aclUrl = "https://dev.azure.com/$Organization/_apis/AccessControlEntries/$librarySecurityNamespace`?api-version=7.1"
        
        try {
            Invoke-RestMethod -Uri $aclUrl -Headers $headers -Method Post -Body $ace | Out-Null
            Write-Host "  ✓ Permissions configured (View + Use)" -ForegroundColor Green
            $configuredCount++
        }
        catch {
            Write-Warning "  Failed to set permissions: $($_.Exception.Message)"
            $skippedCount++
        }
    }
    
    # Summary
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Summary" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Configured: $configuredCount" -ForegroundColor $(if ($configuredCount -gt 0) { "Green" } else { "White" })
    Write-Host "Skipped: $skippedCount" -ForegroundColor $(if ($skippedCount -gt 0) { "Yellow" } else { "White" })
    Write-Host ""
    
    if ($configuredCount -gt 0) {
        Write-Host "✓ Variable group permissions configured successfully" -ForegroundColor Green
    }
    
}
catch {
    $errorMessage = $_.Exception.Message
    
    # Check if it's a permission error
    if ($errorMessage -match "Access denied" -or $errorMessage -match "403") {
        Write-Warning "Unable to set variable group permissions automatically"
        Write-Host ""
        Write-Host "##[warning]Manual Setup Required:" -ForegroundColor Yellow
        Write-Host "The System.AccessToken doesn't have permission to modify variable group settings." -ForegroundColor Yellow
        Write-Host "Variable groups usually grant access to Build Service by default." -ForegroundColor Yellow
        Write-Host "If pipelines fail, manually verify:" -ForegroundColor Yellow
        Write-Host "1. Go to Pipelines → Library" -ForegroundColor White
        Write-Host "2. Select variable group (e.g., 'Contoso-PowerBI-Secrets')" -ForegroundColor White
        Write-Host "3. Go to 'Security' tab" -ForegroundColor White
        Write-Host "4. Ensure 'Project Collection Build Service' has 'User' role" -ForegroundColor White
        Write-Host ""
    }
    else {
        Write-Warning "Failed to check/set variable group permissions: $errorMessage"
        Write-Host "Variable groups usually work by default. Monitor pipeline runs for issues." -ForegroundColor Yellow
        Write-Host ""
    }
}

Write-Host "========================================" -ForegroundColor Cyan

