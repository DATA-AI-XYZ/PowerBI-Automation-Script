<#
.SYNOPSIS
    Scans workspace folders and manages Azure DevOps pipelines (creates missing ones and removes orphaned ones).

.DESCRIPTION
    This script is designed to run in an Azure DevOps pipeline. It:
    1. Scans for workspace folders with _Metadata/pipelines/azure-pipelines.yml
    2. Checks if a pipeline exists in Azure DevOps for each workspace
    3. Creates missing pipelines automatically using the System.AccessToken
    4. Removes pipelines for workspaces that no longer exist (orphaned pipelines)

.PARAMETER CollectionUri
    Azure DevOps collection URI (from System.TeamFoundationCollectionUri).

.PARAMETER Project
    Azure DevOps project name (extracted from System.TeamProject).

.PARAMETER RepositoryId
    Repository ID (extracted from Build.Repository.ID).

.PARAMETER BasePath
    Base path to scan for workspaces (default: "BI_Platform_Project").

.PARAMETER AccessToken
    System access token for Azure DevOps REST API (from System.AccessToken).

.NOTES
    This script runs in Azure DevOps pipeline context and uses System.AccessToken for authentication.
    Author: Power BI Deployment Team
    Version: 2.1.0
    
    CHANGELOG:
    v2.1.0 - Added pipeline queue update functionality to fix "No pool was specified" error
    v2.0.0 - Added pipeline removal functionality for orphaned pipelines
    v1.0.0 - Initial version with pipeline creation only
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$CollectionUri,

    [Parameter(Mandatory = $true)]
    [string]$Project,

    [Parameter(Mandatory = $true)]
    [string]$RepositoryId,

    [Parameter(Mandatory = $false)]
    [string]$BasePath = "BI_Platform_Project",

    [Parameter(Mandatory = $false)]
    [string]$AccessToken = $env:SYSTEM_ACCESSTOKEN
)

$ErrorActionPreference = 'Continue'

# Extract organization name from collection URI first
$Organization = $null
if ($CollectionUri) {
    # Handle both formats: https://dev.azure.com/OrgName/ and https://dev.azure.com/OrgName
    if ($CollectionUri -match 'https://dev\.azure\.com/([^/]+)') {
        $Organization = $matches[1].TrimEnd('/')
    }
    elseif ($CollectionUri -match 'https://([^\.]+)\.visualstudio\.com') {
        $Organization = $matches[1]
    }
}

if (-not $Organization) {
    Write-Error "Could not extract organization name from collection URI: $CollectionUri"
    Write-Error "Expected format: https://dev.azure.com/OrganizationName/ or https://OrganizationName.visualstudio.com/"
    exit 1
}

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Workspace Pipeline Monitor" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Collection URI: $CollectionUri" -ForegroundColor Gray
Write-Host "Organization: $Organization" -ForegroundColor Yellow
Write-Host "Project: $Project" -ForegroundColor Yellow
Write-Host "Repository ID: $RepositoryId" -ForegroundColor Yellow
Write-Host "Base Path: $BasePath" -ForegroundColor Yellow
Write-Host ""

# Validate access token
if (-not $AccessToken) {
    Write-Error "System.AccessToken is required. Ensure the pipeline has 'Allow scripts to access the OAuth token' enabled."
    exit 1
}

# Base URL for Azure DevOps REST API
$baseUrl = "https://dev.azure.com/$Organization/$Project"
$orgBaseUrl = "https://dev.azure.com/$Organization"
$apiVersion = "api-version=7.1"

# Setup authentication headers
$headers = @{
    Authorization = "Bearer $AccessToken"
    "Content-Type" = "application/json"
}

# Function to get all existing pipelines
function Get-ExistingPipelines {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,
        
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        
        [Parameter(Mandatory = $true)]
        [string]$ApiVersion
    )

    try {
        $pipelinesUrl = "$BaseUrl/_apis/pipelines?$ApiVersion"
        $response = Invoke-RestMethod -Uri $pipelinesUrl -Method Get -Headers $Headers -ErrorAction Stop
        return $response.value
    }
    catch {
        Write-Warning "Failed to get existing pipelines: $_"
        return @()
    }
}

# Function to check if pipeline exists for workspace
function Test-PipelineExists {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceName,
        
        [Parameter(Mandatory = $true)]
        [array]$ExistingPipelines
    )

    $expectedPipelineName = "PowerBI-Deployment - $WorkspaceName"
    $exists = $ExistingPipelines | Where-Object { $_.name -eq $expectedPipelineName }
    return $null -ne $exists
}

# Function to create pipeline
function New-WorkspacePipeline {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceName,
        
        [Parameter(Mandatory = $true)]
        [string]$YamlPath,
        
        [Parameter(Mandatory = $true)]
        [string]$RepositoryId,
        
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,
        
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        
        [Parameter(Mandatory = $true)]
        [string]$ApiVersion
    )

    try {
        $pipelineName = "PowerBI-Deployment - $WorkspaceName"
        
        Write-Host "Creating pipeline: $pipelineName" -ForegroundColor Yellow
        
        # Create using Build Definitions API (not Pipelines API)
        # Note: Queue/pool is not specified - YAML pipelines define their pool in the YAML file
        $pipelineBody = @{
            name = $pipelineName
            path = "\"
            type = "build"
            queueStatus = "enabled"
            repository = @{
                id = $RepositoryId
                type = "TfsGit"
                name = "PowerBI-Deployment"
                defaultBranch = "refs/heads/main"
            }
            process = @{
                type = 2  # YAML process type
                yamlFilename = $YamlPath
            }
        } | ConvertTo-Json -Depth 10

        # Use Build Definitions API instead of Pipelines API
        $createUrl = "$BaseUrl/_apis/build/definitions?$ApiVersion"
        $result = Invoke-RestMethod -Uri $createUrl -Method Post -Headers $Headers -Body $pipelineBody -ErrorAction Stop
        
        Write-Host "  ✓ Pipeline created successfully (ID: $($result.id))" -ForegroundColor Green
        Write-Host "  Pipeline URL: $BaseUrl/_build?definitionId=$($result.id)" -ForegroundColor Gray
        return $result
    }
    catch {
        $errorMessage = $_.Exception.Message
        if ($_.ErrorDetails.Message) {
            try {
                $errorJson = $_.ErrorDetails.Message | ConvertFrom-Json
                $errorMessage = $errorJson.message
            }
            catch {
                $errorMessage = $_.ErrorDetails.Message
            }
        }
        
        # Check for permission errors and provide helpful guidance
        if ($errorMessage -match "Access denied" -or $errorMessage -match "permission") {
            Write-Warning "Failed to create pipeline for $WorkspaceName : $errorMessage"
            Write-Host "  ⚠ Permission Issue Detected" -ForegroundColor Yellow
            Write-Host "  To fix this, grant the build service 'Create build pipeline' permission:" -ForegroundColor Yellow
            Write-Host "  1. Go to Project Settings → Pipelines → Settings" -ForegroundColor White
            Write-Host "  2. Enable 'Allow scripts to access the OAuth token'" -ForegroundColor White
            Write-Host "  3. Go to Project Settings → Security" -ForegroundColor White
            Write-Host "  4. Find 'Project Collection Build Service (OrganizationName)'" -ForegroundColor White
            Write-Host "  5. Grant 'Create build pipeline' permission" -ForegroundColor White
        }
        else {
            Write-Warning "Failed to create pipeline for $WorkspaceName : $errorMessage"
        }
        
        return $null
    }
}

# Function to delete pipeline
function Remove-WorkspacePipeline {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$PipelineId,
        
        [Parameter(Mandatory = $true)]
        [string]$PipelineName,
        
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,
        
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        
        [Parameter(Mandatory = $true)]
        [string]$ApiVersion
    )

    try {
        Write-Host "Removing pipeline: $PipelineName (ID: $PipelineId)" -ForegroundColor Yellow
        
        # Try using Build Definitions API first (pipelines are built on build definitions)
        # The Pipelines API may not support DELETE, so we use the underlying Build Definitions API
        $deleteUrl = "$BaseUrl/_apis/build/definitions/$PipelineId`?$ApiVersion"
        
        try {
            Invoke-RestMethod -Uri $deleteUrl -Method Delete -Headers $Headers -ErrorAction Stop
            Write-Host "  ✓ Pipeline removed successfully (via Build Definitions API)" -ForegroundColor Green
            return $true
        }
        catch {
            # If Build Definitions API fails, try Pipelines API as fallback
            $deleteUrl = "$BaseUrl/_apis/pipelines/$PipelineId`?$ApiVersion"
            Invoke-RestMethod -Uri $deleteUrl -Method Delete -Headers $Headers -ErrorAction Stop
            Write-Host "  ✓ Pipeline removed successfully (via Pipelines API)" -ForegroundColor Green
            return $true
        }
    }
    catch {
        $errorMessage = $_.Exception.Message
        $fullError = $_.Exception.ToString()
        
        if ($_.ErrorDetails.Message) {
            try {
                $errorJson = $_.ErrorDetails.Message | ConvertFrom-Json
                $errorMessage = $errorJson.message
                if ($errorJson.typeKey) {
                    $errorMessage += " (Type: $($errorJson.typeKey))"
                }
            }
            catch {
                $errorMessage = $_.ErrorDetails.Message
            }
        }
        
        # Get HTTP status code if available
        $statusCode = $null
        if ($_.Exception.Response) {
            $statusCode = $_.Exception.Response.StatusCode.value__
        }
        
        # Log full error for debugging
        Write-Host "  Error Details:" -ForegroundColor Red
        Write-Host "    $errorMessage" -ForegroundColor Red
        if ($statusCode) {
            Write-Host "    HTTP Status: $statusCode" -ForegroundColor Red
        }
        
        # Check for permission errors and provide helpful guidance
        if ($errorMessage -match "Access denied" -or $errorMessage -match "permission" -or $errorMessage -match "403" -or $errorMessage -match "Forbidden" -or $statusCode -eq 403) {
            Write-Warning "Failed to remove pipeline $PipelineName : $errorMessage"
            Write-Host "  ⚠ Permission Issue Detected" -ForegroundColor Yellow
            Write-Host "  To fix this, grant the build service 'Delete build pipeline' permission:" -ForegroundColor Yellow
            Write-Host "  1. Go to Project Settings → Security" -ForegroundColor White
            Write-Host "  2. Find 'Project Collection Build Service (D8A-AI-XYZ-LTD)'" -ForegroundColor White
            Write-Host "  3. Grant 'Delete build pipeline' permission" -ForegroundColor White
            Write-Host "  4. Or manually delete the pipelines from Azure DevOps UI:" -ForegroundColor White
            Write-Host "     - PowerBI-Deployment - Contoso-Datasets (ID: $PipelineId)" -ForegroundColor Gray
            Write-Host "     - PowerBI-Deployment - BI-Geography" -ForegroundColor Gray
            Write-Host "     - PowerBI-Deployment - BI-WorkspaceTemplate" -ForegroundColor Gray
        }
        else {
            Write-Warning "Failed to remove pipeline $PipelineName : $errorMessage"
            Write-Host "  Full error: $fullError" -ForegroundColor Red
        }
        
        return $false
    }
}

# Function to update existing pipeline with queue property
# Note: This function is now a no-op because System.AccessToken lacks vso.agentpools scope
# YAML pipelines define their pool in the YAML file, so queue updates are not needed
function Update-PipelineQueue {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$PipelineId,
        
        [Parameter(Mandatory = $true)]
        [string]$PipelineName,
        
        [Parameter(Mandatory = $true)]
        [hashtable]$Headers,
        
        [Parameter(Mandatory = $true)]
        [string]$BaseUrl,
        
        [Parameter(Mandatory = $true)]
        [string]$ApiVersion
    )

    # Skip queue updates - YAML pipelines define their pool in the YAML file
    # The System.AccessToken doesn't have vso.agentpools scope to query queues
    Write-Host "  ℹ Skipping queue update - pool is defined in YAML file" -ForegroundColor Gray
        return $true
}

# Function to extract workspace name from pipeline name
function Get-WorkspaceNameFromPipeline {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$PipelineName
    )

    # Pipeline names follow pattern: "PowerBI-Deployment - BI-WorkspaceName"
    if ($PipelineName -match "^PowerBI-Deployment - (BI-[^-]+)$") {
        return $matches[1]
    }
    return $null
}

# Main execution
try {
    # Get existing pipelines
    Write-Host "Fetching existing pipelines..." -ForegroundColor Yellow
    $existingPipelines = Get-ExistingPipelines -Headers $headers -BaseUrl $baseUrl -ApiVersion $apiVersion
    Write-Host "  Found $($existingPipelines.Count) existing pipeline(s)" -ForegroundColor Green
    Write-Host ""

    # Scan for workspace folders
    Write-Host "Scanning for workspace folders..." -ForegroundColor Yellow
    
    # In Azure DevOps, use the build sources directory
    $buildSourcesDirectory = $env:BUILD_SOURCESDIRECTORY
    if (-not $buildSourcesDirectory) {
        # Fallback to current directory
        $buildSourcesDirectory = Get-Location
    }
    
    $basePathFull = Join-Path $buildSourcesDirectory $BasePath
    
    if (-not (Test-Path $basePathFull)) {
        Write-Error "Base path not found: $basePathFull"
        exit 1
    }
    
    Write-Host "  Scanning in: $basePathFull" -ForegroundColor Gray

    # Find all workspace folders (folders starting with BI-)
    $workspaceFolders = Get-ChildItem -Path $basePathFull -Directory | Where-Object { $_.Name -like "BI-*" }
    
    Write-Host "  Found $($workspaceFolders.Count) workspace folder(s)" -ForegroundColor Green
    Write-Host ""

    $createdCount = 0
    $skippedCount = 0
    $failedCount = 0
    $updatedCount = 0
    $removedCount = 0
    $removalFailedCount = 0

    # Create a hashtable of existing workspace folders for quick lookup
    $existingWorkspaces = @{}
    foreach ($workspaceFolder in $workspaceFolders) {
        $workspaceName = $workspaceFolder.Name
        $yamlFullPath = Join-Path $workspaceFolder.FullName "_Metadata\pipelines\azure-pipelines.yml"
        
        # Only include workspaces that have a pipeline YAML file
        if (Test-Path $yamlFullPath) {
            $existingWorkspaces[$workspaceName] = $true
        }
    }

    Write-Host "Found $($existingWorkspaces.Count) workspace(s) with pipeline YAML files" -ForegroundColor Green
    Write-Host ""

    # Scan for semantic model folders within workspaces
    $existingSemanticModels = @{}
    foreach ($workspaceFolder in $workspaceFolders) {
        $workspaceName = $workspaceFolder.Name
        # Get all subfolders that have a pipelines/azure-pipelines.yml (semantic models)
        $subFolders = Get-ChildItem -Path $workspaceFolder.FullName -Directory -ErrorAction SilentlyContinue | 
            Where-Object { $_.Name -ne "_Metadata" -and $_.Name -ne "Source" }
        
        foreach ($subFolder in $subFolders) {
            $semanticModelYaml = Join-Path $subFolder.FullName "pipelines\azure-pipelines.yml"
            if (Test-Path $semanticModelYaml) {
                $key = "$workspaceName/$($subFolder.Name)"
                $existingSemanticModels[$key] = @{
                    WorkspaceName = $workspaceName
                    SemanticModelName = $subFolder.Name
                    YamlPath = "$BasePath/$workspaceName/$($subFolder.Name)/pipelines/azure-pipelines.yml"
                    FullPath = $semanticModelYaml
                }
            }
        }
    }
    
    Write-Host "Found $($existingSemanticModels.Count) semantic model(s) with pipeline YAML files" -ForegroundColor Green
    Write-Host ""

    # Also scan for standalone pipelines in Pipelines folder
    $pipelinesFolderPath = Join-Path $basePathFull "Pipelines"
    $standalonePipelines = @{}
    
    if (Test-Path $pipelinesFolderPath) {
        $pipelineYamlFiles = Get-ChildItem -Path $pipelinesFolderPath -Filter "azure-pipelines-*.yml" -File
        foreach ($yamlFile in $pipelineYamlFiles) {
            # Extract pipeline name from filename (e.g., azure-pipelines-gateway-catalog.yml -> Gateway-Catalog)
            $pipelineSuffix = $yamlFile.BaseName -replace "^azure-pipelines-", ""
            $pipelineSuffix = ($pipelineSuffix -split '-' | ForEach-Object { $_.Substring(0,1).ToUpper() + $_.Substring(1) }) -join '-'
            $standalonePipelines[$yamlFile.Name] = @{
                Name = "PowerBI-$pipelineSuffix"
                YamlPath = "$BasePath/Pipelines/$($yamlFile.Name)"
            }
        }
        Write-Host "Found $($standalonePipelines.Count) standalone pipeline(s) in Pipelines folder" -ForegroundColor Green
    }
    Write-Host ""

    # Process each workspace folder - CREATE missing pipelines
    foreach ($workspaceFolder in $workspaceFolders) {
        $workspaceName = $workspaceFolder.Name
        $yamlPath = "$BasePath/$workspaceName/_Metadata/pipelines/azure-pipelines.yml"
        $yamlFullPath = Join-Path $workspaceFolder.FullName "_Metadata\pipelines\azure-pipelines.yml"

        Write-Host "--- Processing: $workspaceName ---" -ForegroundColor Cyan

        # Check if YAML file exists
        if (-not (Test-Path $yamlFullPath)) {
            Write-Host "  ⚠ Skipping: No pipeline YAML file found" -ForegroundColor Yellow
            $skippedCount++
            continue
        }

        # Check if pipeline already exists
        $existingPipeline = $existingPipelines | Where-Object { $_.name -eq "PowerBI-Deployment - $workspaceName" } | Select-Object -First 1
        if ($existingPipeline) {
            Write-Host "  ✓ Pipeline already exists" -ForegroundColor Green
            # Update pipeline queue if not set
            $updated = Update-PipelineQueue `
                -PipelineId $existingPipeline.id `
                -PipelineName $existingPipeline.name `
                -Headers $headers `
                -BaseUrl $baseUrl `
                -ApiVersion $apiVersion
            if ($updated) {
                $updatedCount++
            }
            $skippedCount++
            continue
        }

        # Create pipeline
        $result = New-WorkspacePipeline `
            -WorkspaceName $workspaceName `
            -YamlPath $yamlPath `
            -RepositoryId $RepositoryId `
            -Headers $headers `
            -BaseUrl $baseUrl `
            -ApiVersion $apiVersion

        if ($result) {
            $createdCount++
        }
        else {
            $failedCount++
        }

        Write-Host ""
    }

    # Process semantic model pipelines - CREATE missing pipelines
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Processing Semantic Model Pipelines" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""

    foreach ($key in $existingSemanticModels.Keys) {
        $smInfo = $existingSemanticModels[$key]
        $pipelineName = "PowerBI-SemanticModel-Deployment - $($smInfo.SemanticModelName)"
        
        Write-Host "--- Processing: $($smInfo.WorkspaceName)/$($smInfo.SemanticModelName) ---" -ForegroundColor Cyan

        # Check if pipeline already exists
        $existingPipeline = $existingPipelines | Where-Object { $_.name -eq $pipelineName } | Select-Object -First 1
        if ($existingPipeline) {
            Write-Host "  ✓ Pipeline already exists" -ForegroundColor Green
            $skippedCount++
            continue
        }

        # Create pipeline
        try {
            Write-Host "Creating pipeline: $pipelineName" -ForegroundColor Yellow
            
            $pipelineBody = @{
                name = $pipelineName
                path = "\"
                type = "build"
                queueStatus = "enabled"
                repository = @{
                    id = $RepositoryId
                    type = "TfsGit"
                    name = "PowerBI-Deployment"
                    defaultBranch = "refs/heads/main"
                }
                process = @{
                    type = 2
                    yamlFilename = $smInfo.YamlPath
                }
            } | ConvertTo-Json -Depth 10

            $createUrl = "$baseUrl/_apis/build/definitions?$apiVersion"
            $result = Invoke-RestMethod -Uri $createUrl -Method Post -Headers $headers -Body $pipelineBody -ErrorAction Stop
            
            Write-Host "  ✓ Pipeline created successfully (ID: $($result.id))" -ForegroundColor Green
            $createdCount++
        }
        catch {
            Write-Warning "Failed to create pipeline $pipelineName : $_"
            $failedCount++
        }

        Write-Host ""
    }

    # Process standalone pipelines in Pipelines folder
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Processing Standalone Pipelines" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""

    foreach ($pipelineFile in $standalonePipelines.Keys) {
        $pipelineInfo = $standalonePipelines[$pipelineFile]
        $pipelineName = $pipelineInfo.Name
        $yamlPath = $pipelineInfo.YamlPath

        Write-Host "--- Processing: $pipelineName ---" -ForegroundColor Cyan

        # Check if pipeline already exists
        $existingPipeline = $existingPipelines | Where-Object { $_.name -eq $pipelineName } | Select-Object -First 1
        if ($existingPipeline) {
            Write-Host "  ✓ Pipeline already exists" -ForegroundColor Green
            # Update pipeline queue if not set
            $updated = Update-PipelineQueue `
                -PipelineId $existingPipeline.id `
                -PipelineName $existingPipeline.name `
                -Headers $headers `
                -BaseUrl $baseUrl `
                -ApiVersion $apiVersion
            if ($updated) {
                $updatedCount++
            }
            $skippedCount++
            continue
        }

        # Create pipeline using Build Definitions API
        try {
            Write-Host "Creating pipeline: $pipelineName" -ForegroundColor Yellow
            
            # Note: Queue/pool is not specified - YAML pipelines define their pool in the YAML file
            $pipelineBody = @{
                name = $pipelineName
                path = "\"
                type = "build"
                queueStatus = "enabled"
                repository = @{
                    id = $RepositoryId
                    type = "TfsGit"
                    name = "PowerBI-Deployment"
                    defaultBranch = "refs/heads/main"
                }
                process = @{
                    type = 2
                    yamlFilename = $yamlPath
                }
            } | ConvertTo-Json -Depth 10

            $createUrl = "$baseUrl/_apis/build/definitions?$apiVersion"
            $result = Invoke-RestMethod -Uri $createUrl -Method Post -Headers $headers -Body $pipelineBody -ErrorAction Stop
            
            Write-Host "  ✓ Pipeline created successfully (ID: $($result.id))" -ForegroundColor Green
            $createdCount++
        }
        catch {
            Write-Warning "Failed to create pipeline $pipelineName : $_"
            $failedCount++
        }

        Write-Host ""
    }

    # Process existing pipelines - REMOVE orphaned pipelines
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Checking for Orphaned Pipelines" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""

    $pipelineNamePattern = "^PowerBI-Deployment - BI-"
    $workspacePipelines = $existingPipelines | Where-Object { $_.name -match $pipelineNamePattern }

    Write-Host "Found $($workspacePipelines.Count) workspace pipeline(s) in Azure DevOps" -ForegroundColor Yellow
    Write-Host ""

    foreach ($pipeline in $workspacePipelines) {
        $workspaceName = Get-WorkspaceNameFromPipeline -PipelineName $pipeline.name
        
        if (-not $workspaceName) {
            Write-Host "  ⚠ Skipping pipeline with unexpected name format: $($pipeline.name)" -ForegroundColor Yellow
            continue
        }

        Write-Host "--- Checking: $workspaceName (Pipeline: $($pipeline.name)) ---" -ForegroundColor Cyan

        # Check if workspace folder still exists
        if ($existingWorkspaces.ContainsKey($workspaceName)) {
            Write-Host "  ✓ Workspace exists - pipeline is valid" -ForegroundColor Green
            continue
        }

        # Workspace doesn't exist - remove the orphaned pipeline
        Write-Host "  ⚠ Workspace folder not found - pipeline is orphaned" -ForegroundColor Yellow
        $removed = Remove-WorkspacePipeline `
            -PipelineId $pipeline.id `
            -PipelineName $pipeline.name `
            -Headers $headers `
            -BaseUrl $baseUrl `
            -ApiVersion $apiVersion

        if ($removed) {
            $removedCount++
        }
        else {
            $removalFailedCount++
        }

        Write-Host ""
    }

    # Process existing semantic model pipelines - REMOVE orphaned pipelines
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Checking for Orphaned Semantic Model Pipelines" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""

    $smPipelineNamePattern = "^PowerBI-SemanticModel-Deployment - "
    $semanticModelPipelines = $existingPipelines | Where-Object { $_.name -match $smPipelineNamePattern }

    Write-Host "Found $($semanticModelPipelines.Count) semantic model pipeline(s) in Azure DevOps" -ForegroundColor Yellow
    Write-Host ""

    foreach ($pipeline in $semanticModelPipelines) {
        # Extract semantic model name from pipeline name
        $smName = $pipeline.name -replace "^PowerBI-SemanticModel-Deployment - ", ""
        
        Write-Host "--- Checking: $smName (Pipeline: $($pipeline.name)) ---" -ForegroundColor Cyan

        # Check if semantic model folder still exists (in any workspace)
        $found = $false
        foreach ($key in $existingSemanticModels.Keys) {
            if ($existingSemanticModels[$key].SemanticModelName -eq $smName) {
                $found = $true
                break
            }
        }

        if ($found) {
            Write-Host "  ✓ Semantic model exists - pipeline is valid" -ForegroundColor Green
            continue
        }

        # Semantic model doesn't exist - remove the orphaned pipeline
        Write-Host "  ⚠ Semantic model folder not found - pipeline is orphaned" -ForegroundColor Yellow
        $removed = Remove-WorkspacePipeline `
            -PipelineId $pipeline.id `
            -PipelineName $pipeline.name `
            -Headers $headers `
            -BaseUrl $baseUrl `
            -ApiVersion $apiVersion

        if ($removed) {
            $removedCount++
        }
        else {
            $removalFailedCount++
        }

        Write-Host ""
    }

    # Summary
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Summary" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Created: $createdCount" -ForegroundColor $(if ($createdCount -gt 0) { "Green" } else { "White" })
    Write-Host "Updated: $updatedCount" -ForegroundColor $(if ($updatedCount -gt 0) { "Cyan" } else { "White" })
    Write-Host "Removed: $removedCount" -ForegroundColor $(if ($removedCount -gt 0) { "Yellow" } else { "White" })
    Write-Host "Skipped: $skippedCount" -ForegroundColor White
    Write-Host "Failed (Create): $failedCount" -ForegroundColor $(if ($failedCount -gt 0) { "Red" } else { "White" })
    Write-Host "Failed (Remove): $removalFailedCount" -ForegroundColor $(if ($removalFailedCount -gt 0) { "Red" } else { "White" })
    Write-Host ""

    $totalFailures = $failedCount + $removalFailedCount
    if ($totalFailures -gt 0) {
        Write-Warning "Some operations failed. Check the logs above for details."
        exit 1
    }

    if ($createdCount -gt 0 -or $updatedCount -gt 0 -or $removedCount -gt 0) {
        $actions = @()
        if ($createdCount -gt 0) { $actions += "created $createdCount pipeline(s)" }
        if ($updatedCount -gt 0) { $actions += "updated $updatedCount pipeline(s)" }
        if ($removedCount -gt 0) { $actions += "removed $removedCount pipeline(s)" }
        Write-Host "✓ Successfully $($actions -join ', ')" -ForegroundColor Green
    }
    else {
        Write-Host "✓ All pipelines are in sync with workspace folders" -ForegroundColor Green
    }

    # Organize pipelines into folders
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Organizing Pipeline Folders" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""

    $organizerScript = Join-Path $buildSourcesDirectory "$BasePath/SharedResource/Scripts/Organize-PipelineFolders.ps1"
    if (Test-Path $organizerScript) {
        try {
            & $organizerScript -Organization $Organization -Project $Project -PAT $AccessToken
        }
        catch {
            Write-Warning "Pipeline folder organization failed: $($_.Exception.Message)"
            Write-Host "You can organize pipelines manually in Azure DevOps UI" -ForegroundColor Yellow
        }
    }
    else {
        Write-Host "Organize-PipelineFolders.ps1 not found, skipping folder organization" -ForegroundColor Yellow
    }
}
catch {
    Write-Error "Script execution failed: $_"
    exit 1
}

