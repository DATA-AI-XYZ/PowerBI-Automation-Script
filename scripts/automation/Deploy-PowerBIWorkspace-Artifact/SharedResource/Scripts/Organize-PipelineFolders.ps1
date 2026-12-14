<#
.SYNOPSIS
    Organizes Azure DevOps pipelines into folders based on workspace structure.

.DESCRIPTION
    Uses Azure DevOps REST API to create pipeline folders and move pipelines
    into appropriate folders based on their path triggers or naming conventions.

.PARAMETER Organization
    Azure DevOps organization name.

.PARAMETER Project
    Azure DevOps project name.

.PARAMETER PAT
    Personal Access Token with Pipeline permissions (Read & Execute).

.EXAMPLE
    .\Organize-PipelineFolders.ps1 -Organization "myorg" -Project "myproject" -PAT $env:AZURE_DEVOPS_PAT
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Organization,

    [Parameter(Mandatory = $true)]
    [string]$Project,

    [Parameter(Mandatory = $true)]
    [string]$PAT
)

$ErrorActionPreference = "Continue"

# Handle Organization parameter - can be name or full URL
if ($Organization -match "^https://") {
    # Extract org name from URL like https://dev.azure.com/ORGNAME/
    $Organization = ($Organization -replace "https://dev.azure.com/", "" -replace "/$", "").Split("/")[0]
}

# Azure DevOps REST API base URL
$BaseUrl = "https://dev.azure.com/$Organization/$Project/_apis"
$ApiVersion = "api-version=7.1-preview.2"

# Create authorization header (supports both Bearer token and PAT)
$Headers = @{
    Authorization = "Bearer $PAT"
    "Content-Type" = "application/json"
}

# Dynamically detect workspace folders from repository
function Get-WorkspaceFolders {
    param([string]$RepoRoot)
    
    $biPlatformPath = Join-Path $RepoRoot "BI_Platform_Project"
    if (-not (Test-Path $biPlatformPath)) {
        # Try relative path if running from different location
        $biPlatformPath = "BI_Platform_Project"
    }
    
    $workspaces = @{}
    
    # Get all BI-* workspace folders
    if (Test-Path $biPlatformPath) {
        Get-ChildItem -Path $biPlatformPath -Directory | Where-Object { 
            $_.Name -match "^BI-" -and $_.Name -ne "BI_Platform_Project"
        } | ForEach-Object {
            $workspaces[$_.Name] = @($_.Name)
        }
    }
    
    # Add standard folders
    $workspaces["SharedResource"] = @("SharedResource", "PipelineTemplates", "Modules", "Scripts")
    $workspaces["_Shared"] = @("catalog", "monitor", "gateway")
    
    return $workspaces
}

# Get folder mappings dynamically
$RepoRoot = if ($env:BUILD_SOURCESDIRECTORY) { $env:BUILD_SOURCESDIRECTORY } else { (Get-Location).Path }
$FolderMappings = Get-WorkspaceFolders -RepoRoot $RepoRoot

Write-Host "Detected workspaces: $($FolderMappings.Keys -join ', ')" -ForegroundColor Cyan

function Get-AllPipelines {
    # Pipelines API uses different version than folders
    $url = "$BaseUrl/pipelines?api-version=7.1"
    $response = Invoke-RestMethod -Uri $url -Headers $Headers -Method Get
    return $response.value
}

function Get-PipelineFolders {
    $url = "$BaseUrl/build/folders?$ApiVersion"
    try {
        $response = Invoke-RestMethod -Uri $url -Headers $Headers -Method Get
        return $response.value
    }
    catch {
        return @()
    }
}

function New-PipelineFolder {
    param([string]$FolderPath)
    
    # Use Build Folders API with preview version
    $encodedPath = [System.Web.HttpUtility]::UrlEncode($FolderPath)
    $url = "$BaseUrl/build/folders?path=$encodedPath&$ApiVersion"
    $body = @{ 
        path = $FolderPath
        description = "Auto-created folder for pipeline organization"
    } | ConvertTo-Json
    
    Write-Host "  Creating folder: $FolderPath" -ForegroundColor Yellow
    Write-Host "  URL: $url" -ForegroundColor Gray
    
    try {
        $response = Invoke-RestMethod -Uri $url -Headers $Headers -Method Put -Body $body
        Write-Host "  Created folder: $FolderPath" -ForegroundColor Green
        return $response
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) {
            $statusCode = $_.Exception.Response.StatusCode.value__
        }
        if ($statusCode -eq 409) {
            Write-Host "  Folder already exists: $FolderPath" -ForegroundColor Cyan
        }
        else {
            Write-Warning "  Failed to create folder '$FolderPath': $($_.Exception.Message)"
            if ($_.ErrorDetails.Message) {
                Write-Host "  Error details: $($_.ErrorDetails.Message)" -ForegroundColor Red
            }
        }
    }
}

function Move-PipelineToFolder {
    param(
        [int]$PipelineId,
        [string]$PipelineName,
        [string]$TargetFolder
    )
    
    # Use Build Definitions API with standard version
    $url = "$BaseUrl/build/definitions/$PipelineId`?api-version=7.1"
    
    try {
        # Get current definition first
        $definition = Invoke-RestMethod -Uri $url -Headers $Headers -Method Get
        
        # Skip if already in target folder
        if ($definition.path -eq $TargetFolder) {
            Write-Host "  Pipeline '$PipelineName' already in folder: $TargetFolder" -ForegroundColor Cyan
            return $definition
        }
        
        $definition.path = $TargetFolder
        
        # Update definition with new path
        $body = $definition | ConvertTo-Json -Depth 20
        $response = Invoke-RestMethod -Uri $url -Headers $Headers -Method Put -Body $body
        Write-Host "  Moved pipeline '$PipelineName' to folder: $TargetFolder" -ForegroundColor Green
        return $response
    }
    catch {
        $statusCode = $null
        if ($_.Exception.Response) {
            $statusCode = $_.Exception.Response.StatusCode.value__
        }
        
        if ($statusCode -eq 403) {
            Write-Warning "  Failed to move pipeline '$PipelineName': Permission denied (403)"
            Write-Host ""
            Write-Host "  ##[warning]MANUAL SETUP REQUIRED:" -ForegroundColor Yellow
            Write-Host "  The Build Service needs 'Edit build definition' permission." -ForegroundColor Yellow
            Write-Host "  To fix this:" -ForegroundColor Yellow
            Write-Host "  1. Go to Azure DevOps -> Pipelines -> All Pipelines" -ForegroundColor White
            Write-Host "  2. Click '...' next to any pipeline -> Manage security" -ForegroundColor White
            Write-Host "  3. Find 'PowerBI-Deployment Build Service (D8A-AI-XYZ-LTD)'" -ForegroundColor White
            Write-Host "  4. Set 'Edit build definition' to 'Allow'" -ForegroundColor White
            Write-Host ""
            $script:PermissionErrorShown = $true
        }
        else {
            Write-Warning "  Failed to move pipeline '$PipelineName': $($_.Exception.Message)"
        }
    }
}

function Get-TargetFolder {
    param([object]$Pipeline)
    
    $name = $Pipeline.name
    $nameLower = $name.ToLower()
    $path = if ($Pipeline.configuration.path) { $Pipeline.configuration.path.ToLower() } else { "" }
    
    # Check for semantic model pipelines - put them in their parent workspace folder
    # Pattern: "PowerBI-SemanticModel-Deployment - ModelName"
    if ($name -match "^PowerBI-SemanticModel-Deployment - ") {
        # Find which workspace this semantic model belongs to by checking the YAML path
        $yamlPath = if ($Pipeline.configuration.path) { $Pipeline.configuration.path } else { "" }
        
        # Extract workspace from YAML path (e.g., BI_Platform_Project/Contoso-Marketing/Analog_Report/pipelines/...)
        if ($yamlPath -match "BI_Platform_Project/(BI-[^/]+)/") {
            $workspaceName = $matches[1]
            if ($FolderMappings.ContainsKey($workspaceName)) {
                return "/$workspaceName"
            }
        }
        
        # Fallback: check pipeline name against workspace folders
        foreach ($folder in $FolderMappings.Keys) {
            if ($folder -match "^BI-" -and $path -match $folder.ToLower()) {
                return "/$folder"
            }
        }
    }
    
    # Check workspace deployment pipelines
    foreach ($folder in $FolderMappings.Keys) {
        foreach ($keyword in $FolderMappings[$folder]) {
            if ($nameLower -match $keyword.ToLower() -or $path -match $keyword.ToLower()) {
                return "/$folder"
            }
        }
    }
    
    return $null
}

# Main execution
Write-Host "=== Azure DevOps Pipeline Folder Organizer ===" -ForegroundColor Cyan
Write-Host "Organization: $Organization"
Write-Host "Project: $Project"
Write-Host ""

# Get pipelines first to determine which folders are needed
Write-Host "Fetching pipelines..." -ForegroundColor Cyan
$pipelines = Get-AllPipelines
Write-Host "Found $($pipelines.Count) pipelines"
Write-Host ""

# Determine which folders have matching pipelines
$foldersWithPipelines = @{}
foreach ($pipeline in $pipelines) {
    $targetFolder = Get-TargetFolder -Pipeline $pipeline
    if ($targetFolder) {
        $folderName = $targetFolder.TrimStart("/")
        $foldersWithPipelines[$folderName] = $true
    }
}

Write-Host "Folders with active pipelines: $($foldersWithPipelines.Keys -join ', ')" -ForegroundColor Cyan
Write-Host ""

# Only create folders that have matching pipelines
Write-Host "Creating pipeline folders..." -ForegroundColor Cyan
foreach ($folder in $FolderMappings.Keys) {
    if ($foldersWithPipelines.ContainsKey($folder)) {
        New-PipelineFolder -FolderPath "/$folder"
    }
    else {
        Write-Host "  Skipping folder '/$folder' - no matching pipelines" -ForegroundColor Gray
    }
}
Write-Host ""

Write-Host "Organizing pipelines..." -ForegroundColor Cyan
foreach ($pipeline in $pipelines) {
    $targetFolder = Get-TargetFolder -Pipeline $pipeline
    
    if ($targetFolder) {
        Move-PipelineToFolder -PipelineId $pipeline.id -PipelineName $pipeline.name -TargetFolder $targetFolder
    }
    else {
        Write-Host "Skipped '$($pipeline.name)' - no matching folder rule" -ForegroundColor Gray
    }
}

# Cleanup empty folders
Write-Host ""
Write-Host "Cleaning up empty folders..." -ForegroundColor Cyan
$existingFolders = Get-PipelineFolders
foreach ($folder in $existingFolders) {
    if ($folder.path -eq "\" -or $folder.path -eq "/") { continue }
    
    $folderName = $folder.path.TrimStart("/\")
    
    # Check if any pipeline is in this folder
    $pipelinesInFolder = $pipelines | Where-Object {
        $targetFolder = Get-TargetFolder -Pipeline $_
        $targetFolder -and $targetFolder.TrimStart("/") -eq $folderName
    }
    
    if (-not $pipelinesInFolder -or $pipelinesInFolder.Count -eq 0) {
        # Delete empty folder
        $encodedPath = [System.Web.HttpUtility]::UrlEncode($folder.path)
        $url = "$BaseUrl/build/folders?path=$encodedPath&$ApiVersion"
        try {
            Invoke-RestMethod -Uri $url -Headers $Headers -Method Delete
            Write-Host "  Deleted empty folder: $($folder.path)" -ForegroundColor Yellow
        }
        catch {
            Write-Host "  Could not delete folder '$($folder.path)': $($_.Exception.Message)" -ForegroundColor Gray
        }
    }
}

Write-Host ""
Write-Host "=== Organization Complete ===" -ForegroundColor Green

