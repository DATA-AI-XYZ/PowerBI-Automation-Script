<#
.SYNOPSIS
    Ensures Build Service has required permissions to manage pipelines.
    
.DESCRIPTION
    This script verifies and sets the following permissions for the Project Collection Build Service:
    - Edit build pipeline (required to update queue property)
    - Delete build pipeline (required to remove orphaned pipelines)
    - Queue builds
    - View build pipeline
    
    This runs automatically as part of the workspace monitor pipeline to ensure
    the Build Service can perform automated pipeline management.
    
.PARAMETER CollectionUri
    Azure DevOps collection URI (from System.TeamFoundationCollectionUri)
    
.PARAMETER Project
    Project name (from System.TeamProject)
    
.PARAMETER AccessToken
    System access token (from System.AccessToken)
    
.EXAMPLE
    .\Set-BuildServicePermissions.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject"
    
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

$baseUrl = "https://dev.azure.com/$Organization"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Build Service Permissions Check" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Organization: $Organization" -ForegroundColor Yellow
Write-Host "Project: $Project" -ForegroundColor Yellow
Write-Host ""

try {
    # Get Project ID
    Write-Host "Getting project information..." -ForegroundColor Cyan
    $projectUrl = "$baseUrl/_apis/projects/$([uri]::EscapeDataString($Project))?api-version=7.1"
    $projectResponse = Invoke-RestMethod -Uri $projectUrl -Headers $headers -Method Get
    $projectId = $projectResponse.id
    Write-Host "  Project ID: $projectId" -ForegroundColor Gray
    
    # Get Build Service Identity - Try multiple methods
    Write-Host "Locating Build Service identity..." -ForegroundColor Cyan
    
    $buildServiceIdentity = $null
    $buildServiceDescriptor = $null
    
    # Method 1: Search using Graph API for Build Service accounts
    Write-Host "  Method 1: Searching via Graph API..." -ForegroundColor Gray
    try {
        $graphSearchUrl = "https://vssps.dev.azure.com/$Organization/_apis/graph/subjectquery?api-version=7.1-preview.1"
        $searchBody = @{
            query = "Build Service"
            subjectKind = @("User")
        } | ConvertTo-Json
        
        $graphResponse = Invoke-RestMethod -Uri $graphSearchUrl -Headers $headers -Method Post -Body $searchBody -ErrorAction Stop
        
        if ($graphResponse.value.Count -gt 0) {
            # Find the most relevant Build Service account
            $buildServiceIdentity = $graphResponse.value | Where-Object { 
                $_.displayName -like "*Build Service*" -and 
                ($_.displayName -like "*$Organization*" -or $_.displayName -like "*$Project*" -or $_.displayName -like "*Collection*")
            } | Select-Object -First 1
            
            if ($buildServiceIdentity) {
                $buildServiceDescriptor = $buildServiceIdentity.descriptor
                Write-Host "  ✓ Found via Graph API: $($buildServiceIdentity.displayName)" -ForegroundColor Green
            }
        }
    }
    catch {
        Write-Host "  Graph API search failed: $($_.Exception.Message)" -ForegroundColor Gray
    }
    
    # Method 2: Try direct identity lookup with known patterns
    if (-not $buildServiceDescriptor) {
        Write-Host "  Method 2: Trying direct identity lookup..." -ForegroundColor Gray
        
        $buildServiceNames = @(
            "Project Collection Build Service ($Organization)",
            "$Project Build Service ($Organization)",
            "Build Service ($Organization)",
            "$Organization Build Service",
            "Project Collection Build Service",
            "$Project Build Service"
        )
        
        foreach ($buildServiceName in $buildServiceNames) {
            Write-Host "    Trying: $buildServiceName" -ForegroundColor Gray
            
            try {
                $identityUrl = "https://vssps.dev.azure.com/$Organization/_apis/identities?searchFilter=General&filterValue=$([uri]::EscapeDataString($buildServiceName))&api-version=7.1"
                $identityResponse = Invoke-RestMethod -Uri $identityUrl -Headers $headers -Method Get -ErrorAction Stop
                
                if ($identityResponse.count -gt 0) {
                    $buildServiceIdentity = $identityResponse.value[0]
                    # Store the identity ID for later conversion to security descriptor
                    $script:buildServiceIdentityId = $buildServiceIdentity.id
                    $buildServiceDescriptor = $buildServiceIdentity.descriptor
                    Write-Host "  ✓ Found: $buildServiceName" -ForegroundColor Green
                    Write-Host "    Identity ID: $($buildServiceIdentity.id)" -ForegroundColor Gray
                    break
                }
            }
            catch {
                continue
            }
        }
    }
    
    # Method 3: Get from Project Collection Build Service Accounts group
    if (-not $buildServiceDescriptor) {
        Write-Host "  Method 3: Searching Build Service Accounts group..." -ForegroundColor Gray
        try {
            $groupsUrl = "https://vssps.dev.azure.com/$Organization/_apis/graph/groups?api-version=7.1-preview.1"
            $groupsResponse = Invoke-RestMethod -Uri $groupsUrl -Headers $headers -Method Get -ErrorAction Stop
            
            $buildServiceGroup = $groupsResponse.value | Where-Object { 
                $_.displayName -eq "Project Collection Build Service Accounts" 
            } | Select-Object -First 1
            
            if ($buildServiceGroup) {
                $membersUrl = "https://vssps.dev.azure.com/$Organization/_apis/graph/memberships/$($buildServiceGroup.descriptor)?direction=down&api-version=7.1-preview.1"
                $membersResponse = Invoke-RestMethod -Uri $membersUrl -Headers $headers -Method Get -ErrorAction Stop
                
                if ($membersResponse.value.Count -gt 0) {
                    $memberDescriptor = $membersResponse.value[0].memberDescriptor
                    $memberUrl = "https://vssps.dev.azure.com/$Organization/_apis/graph/users/$memberDescriptor`?api-version=7.1-preview.1"
                    $memberResponse = Invoke-RestMethod -Uri $memberUrl -Headers $headers -Method Get -ErrorAction Stop
                    
                    $buildServiceDescriptor = $memberResponse.descriptor
                    Write-Host "  ✓ Found via group membership: $($memberResponse.displayName)" -ForegroundColor Green
                }
            }
        }
        catch {
            Write-Host "  Group search failed: $($_.Exception.Message)" -ForegroundColor Gray
        }
    }
    
    if (-not $buildServiceDescriptor) {
        Write-Warning "Build Service identity not found with any method"
        Write-Host ""
        Write-Host "##[warning]Manual Setup Required:" -ForegroundColor Yellow
        Write-Host "Please set Build Service permissions manually via Azure DevOps UI:" -ForegroundColor Yellow
        Write-Host "1. Go to Project Settings → Repositories → Security" -ForegroundColor White
        Write-Host "2. Search for 'Build Service' and add appropriate permissions" -ForegroundColor White
        Write-Host "3. Go to Pipelines → Manage Security and grant Edit/Delete permissions" -ForegroundColor White
        Write-Host ""
        return
    }
    
    # Build Security Namespace (constant across Azure DevOps)
    $buildSecurityNamespace = "33344d9c-fc72-4d6f-aba5-fa317101a7e9"
    
    # Permission bits
    $permissions = @{
        ViewBuilds             = 1
        EditBuildQuality       = 2
        RetainIndefinitely     = 4
        DeleteBuilds           = 8
        ManageBuildQueue       = 16
        DestroyBuilds          = 32
        UpdateBuildInformation = 64
        QueueBuilds            = 128
        ManageBuildQualities   = 256
        StopBuilds             = 512
        ViewBuildDefinition    = 1024
        EditBuildDefinition    = 2048   # Edit build pipeline
        DeleteBuildDefinition  = 4096   # Delete build pipeline
        AdministerBuildPermissions = 8192
    }
    
    # Convert identity to security descriptor format (Microsoft.IdentityModel.Claims.ClaimsIdentity;{id})
    # The ACL API requires a specific descriptor format
    Write-Host "Converting identity to security descriptor..." -ForegroundColor Cyan
    
    $securityDescriptor = $null
    if ($script:buildServiceIdentityId) {
        # Format: Microsoft.IdentityModel.Claims.ClaimsIdentity;{identity-id}
        $securityDescriptor = "Microsoft.IdentityModel.Claims.ClaimsIdentity;$($script:buildServiceIdentityId)"
        Write-Host "  Security Descriptor: $securityDescriptor" -ForegroundColor Gray
    }
    elseif ($buildServiceDescriptor) {
        $securityDescriptor = $buildServiceDescriptor
    }
    
    if (-not $securityDescriptor) {
        Write-Warning "Could not determine security descriptor for Build Service"
        return
    }
    
    # Check current permissions
    Write-Host "Checking current permissions..." -ForegroundColor Cyan
    $token = "$projectId"
    $aclGetUrl = "https://dev.azure.com/$Organization/_apis/AccessControlLists/$buildSecurityNamespace`?token=$([uri]::EscapeDataString($token))&api-version=7.1"
    
    $currentPermissions = $null
    try {
        $aclResponse = Invoke-RestMethod -Uri $aclGetUrl -Headers $headers -Method Get
        $currentPermissions = $aclResponse.value.acesDictionary.$securityDescriptor
    }
    catch {
        Write-Host "  No existing permissions found" -ForegroundColor Gray
    }
    
    # Check if required permissions are set
    $hasEditPermission = $currentPermissions -and ($currentPermissions.allow -band $permissions["EditBuildDefinition"])
    $hasDeletePermission = $currentPermissions -and ($currentPermissions.allow -band $permissions["DeleteBuildDefinition"])
    $hasQueuePermission = $currentPermissions -and ($currentPermissions.allow -band $permissions["QueueBuilds"])
    
    if ($hasEditPermission -and $hasDeletePermission -and $hasQueuePermission) {
        Write-Host "  ✓ All required permissions already set" -ForegroundColor Green
        Write-Host "    - Edit build pipeline: ✓" -ForegroundColor Green
        Write-Host "    - Delete build pipeline: ✓" -ForegroundColor Green
        Write-Host "    - Queue builds: ✓" -ForegroundColor Green
        Write-Host ""
        return
    }
    
    # Set permissions
    Write-Host "  ⚠ Some permissions missing, applying configuration..." -ForegroundColor Yellow
    
    # Calculate required permission mask
    $allowMask = 0
    $allowMask += $permissions["ViewBuilds"]
    $allowMask += $permissions["ViewBuildDefinition"]
    $allowMask += $permissions["EditBuildDefinition"]
    $allowMask += $permissions["DeleteBuildDefinition"]
    $allowMask += $permissions["QueueBuilds"]
    $allowMask += $permissions["UpdateBuildInformation"]
    
    # Construct ACE body
    $aceBody = @{
        token = $token
        merge = $true
        accessControlEntries = @(
            @{
                descriptor = $securityDescriptor
                allow = $allowMask
                deny = 0
            }
        )
    } | ConvertTo-Json -Depth 10
    
    Write-Host "  Applying permissions with token: $token" -ForegroundColor Gray
    
    # Apply permissions
    $aclUrl = "https://dev.azure.com/$Organization/_apis/AccessControlEntries/$buildSecurityNamespace`?api-version=7.1"
    try {
        Invoke-RestMethod -Uri $aclUrl -Headers $headers -Method Post -Body $aceBody | Out-Null
        Write-Host "  ✓ Permissions configured successfully!" -ForegroundColor Green
        Write-Host "    - Edit build pipeline: ✓" -ForegroundColor Green
        Write-Host "    - Delete build pipeline: ✓" -ForegroundColor Green
        Write-Host "    - Queue builds: ✓" -ForegroundColor Green
    }
    catch {
        # If ACL API fails, permissions likely need to be set manually
        Write-Host "  ℹ Could not set permissions via API (this is normal for most organizations)" -ForegroundColor Yellow
        Write-Host "  The Build Service identity was found and should already have basic permissions." -ForegroundColor Yellow
        Write-Host "  If pipeline management fails, set permissions manually in Azure DevOps UI." -ForegroundColor Yellow
    }
    Write-Host ""
}
catch {
    $errorMessage = $_.Exception.Message
    
    # Check if it's a permission error
    if ($errorMessage -match "Access denied" -or $errorMessage -match "403") {
        Write-Warning "Unable to set Build Service permissions automatically"
        Write-Host ""
        Write-Host "##[warning]Manual Setup Required:" -ForegroundColor Yellow
        Write-Host "The System.AccessToken doesn't have permission to modify security settings." -ForegroundColor Yellow
        Write-Host "Please set these permissions manually via Azure DevOps UI:" -ForegroundColor Yellow
        Write-Host "1. Go to Pipelines → Select a pipeline → Click ⋮ (three dots) → Security" -ForegroundColor White
        Write-Host "2. Find 'Project Collection Build Service ($Organization)'" -ForegroundColor White
        Write-Host "3. Set 'Edit build pipeline' to 'Allow'" -ForegroundColor White
        Write-Host "4. Set 'Delete build pipeline' to 'Allow'" -ForegroundColor White
        Write-Host ""
        Write-Host "After setting permissions, the monitor pipeline will work correctly." -ForegroundColor White
        Write-Host ""
    }
    else {
        Write-Warning "Failed to check/set permissions: $errorMessage"
        Write-Host "Pipeline will continue, but automated pipeline management may fail." -ForegroundColor Yellow
        Write-Host ""
    }
}

Write-Host "========================================" -ForegroundColor Cyan

