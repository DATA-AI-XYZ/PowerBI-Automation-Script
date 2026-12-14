<#
.SYNOPSIS
    Creates a semantic model folder structure with template configuration files.

.DESCRIPTION
    This script creates a complete folder structure for a Power BI semantic model deployment,
    including all required directories, configuration JSON files, and pipeline template.
    The structure follows the Power BI CI/CD semantic model deployment pattern:
    
    BI_Platform_Project/{WorkspaceName}/{SemanticModelName}/
    ├── Source/                          # Source files (.PBIX or .BIM)
    ├── _Metadata/                       # Configuration files
    │   ├── semantic-model-config.json   # Base config (includes workspacePrefix and enableRefresh)
    │   ├── datasetrefresh.json
    │   ├── parameters.json
    │   └── {Environment}-permissions.json
    └── pipelines/
        └── azure-pipelines.yml

.PARAMETER WorkspaceName
    Name of the parent workspace folder (e.g., "Contoso-Marketing").

.PARAMETER SemanticModelName
    Name of the semantic model (e.g., "SalesAnalytics").

.PARAMETER ProjectRoot
    Root path of the project containing BI_Platform_Project folder.
    If not specified, the script auto-detects the project root by:
    1. Looking for BI_Platform_Project in the current directory
    2. Looking for BI_Platform_Project in parent directories (up to 5 levels)
    3. Looking relative to the script location

.PARAMETER Description
    Optional description for the semantic model.

.PARAMETER DisplayName
    Optional display name for the semantic model (defaults to SemanticModelName).

.PARAMETER Force
    Overwrite existing files if they already exist.

.EXAMPLE
    .\New-SemanticModelStructure.ps1 -WorkspaceName "Contoso-Marketing" -SemanticModelName "SalesAnalytics"
    
    Creates a new semantic model structure for "SalesAnalytics" under the "Contoso-Marketing" workspace.
    Auto-detects the project root.

.EXAMPLE
    .\New-SemanticModelStructure.ps1 -WorkspaceName "Contoso-Marketing" -SemanticModelName "FinanceModel" -Description "Financial reporting model" -DisplayName "Finance Model"
    
    Creates a semantic model with custom description and display name.

.EXAMPLE
    .\New-SemanticModelStructure.ps1 -WorkspaceName "Contoso-Marketing" -SemanticModelName "SalesAnalytics" -ProjectRoot "C:\Projects\PowerBI-Deployment"
    
    Creates a semantic model with an explicit project root path.

.NOTES
    Author: Power BI Deployment Team
    Version: 1.1.0
    Requires: PowerShell 5.1 or later
    
    This script creates template files that need to be customized before use.
    Review and update all JSON configuration files with appropriate values.
    
    The script can be run from any directory - it will auto-detect the project root.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$WorkspaceName,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$SemanticModelName,

    [Parameter(Mandatory = $false)]
    [string]$ProjectRoot = "",

    [Parameter(Mandatory = $false)]
    [string]$Description = "",

    [Parameter(Mandatory = $false)]
    [string]$DisplayName = "",

    [Parameter(Mandatory = $false)]
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# Function to find project root containing BI_Platform_Project
function Find-ProjectRoot {
    param([string]$StartPath)
    
    # Check current directory first
    if (Test-Path (Join-Path $StartPath "BI_Platform_Project")) {
        return $StartPath
    }
    
    # Check parent directories (up to 5 levels)
    $currentPath = $StartPath
    for ($i = 0; $i -lt 5; $i++) {
        $parentPath = Split-Path $currentPath -Parent
        if ([string]::IsNullOrEmpty($parentPath) -or $parentPath -eq $currentPath) {
            break
        }
        if (Test-Path (Join-Path $parentPath "BI_Platform_Project")) {
            return $parentPath
        }
        $currentPath = $parentPath
    }
    
    return $null
}

# Auto-detect project root if not provided
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    Write-Host "Auto-detecting project root..." -ForegroundColor Cyan
    
    # Try current directory first
    $ProjectRoot = Find-ProjectRoot -StartPath (Get-Location).Path
    
    # If not found, try script location
    if ($null -eq $ProjectRoot) {
        $scriptDir = $PSScriptRoot
        if (-not [string]::IsNullOrEmpty($scriptDir)) {
            $ProjectRoot = Find-ProjectRoot -StartPath $scriptDir
        }
    }
    
    if ($null -eq $ProjectRoot) {
        Write-Error "Could not auto-detect project root. Please provide -ProjectRoot parameter or run from the project directory."
        exit 1
    }
    
    Write-Host "Found project root: $ProjectRoot" -ForegroundColor Green
}

# Validate project root exists
if (-not (Test-Path $ProjectRoot)) {
    Write-Error "Project root does not exist: $ProjectRoot"
    exit 1
}

# Construct base path
$BasePath = Join-Path $ProjectRoot "BI_Platform_Project"
if (-not (Test-Path $BasePath)) {
    Write-Error "BI_Platform_Project folder does not exist in: $ProjectRoot"
    exit 1
}

# Set display name if not provided
if ([string]::IsNullOrWhiteSpace($DisplayName)) {
    $DisplayName = $SemanticModelName
}

# Validate workspace folder exists
$workspacePath = Join-Path $BasePath $WorkspaceName
if (-not (Test-Path $workspacePath)) {
    Write-Error "Workspace folder does not exist: $workspacePath. Please create the workspace first or verify the WorkspaceName parameter."
    exit 1
}

# Read workspace-config.json to get the Prod naming convention
$workspaceConfigPath = Join-Path $workspacePath "_Metadata/workspace-config.json"
$workspaceProdName = $WorkspaceName  # Default fallback
if (Test-Path $workspaceConfigPath) {
    try {
        $workspaceConfig = Get-Content $workspaceConfigPath -Raw | ConvertFrom-Json
        if ($workspaceConfig.namingConvention.format.Prod) {
            $workspaceProdName = $workspaceConfig.namingConvention.format.Prod
            Write-Host "Found workspace Prod name: $workspaceProdName" -ForegroundColor Green
        }
    }
    catch {
        Write-Warning "Could not read workspace-config.json, using folder name as prefix: $WorkspaceName"
    }
}
else {
    Write-Warning "workspace-config.json not found, using folder name as prefix: $WorkspaceName"
}

# Validate workspace has _Metadata folder
$workspaceMetadataPath = Join-Path $workspacePath "_Metadata"
if (-not (Test-Path $workspaceMetadataPath)) {
    Write-Error "Workspace _Metadata folder does not exist: $workspaceMetadataPath. Please ensure the workspace is properly configured."
    exit 1
}

# Construct semantic model path
$semanticModelPath = Join-Path $workspacePath $SemanticModelName

# Check if semantic model folder already exists
if ((Test-Path $semanticModelPath) -and -not $Force) {
    Write-Error "Semantic model folder already exists: $semanticModelPath. Use -Force to overwrite existing files."
    exit 1
}

try {
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Creating Semantic Model Structure" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Workspace: $WorkspaceName" -ForegroundColor Yellow
    Write-Host "Semantic Model: $SemanticModelName" -ForegroundColor Yellow
    Write-Host "Base Path: $BasePath" -ForegroundColor Yellow
    Write-Host "Target Path: $semanticModelPath" -ForegroundColor Yellow
    Write-Host ""

    # Create main semantic model directory
    if (-not (Test-Path $semanticModelPath)) {
        Write-Host "Creating semantic model directory..." -ForegroundColor Green
        New-Item -ItemType Directory -Path $semanticModelPath -Force | Out-Null
    }
    else {
        Write-Host "Semantic model directory already exists. Continuing..." -ForegroundColor Yellow
    }

    # Create Source directory
    $sourcePath = Join-Path $semanticModelPath "Source"
    if (-not (Test-Path $sourcePath)) {
        Write-Host "Creating Source directory..." -ForegroundColor Green
        New-Item -ItemType Directory -Path $sourcePath -Force | Out-Null
        
        # Create README in Source directory
        $sourceReadme = @"
# Source Files

Place your semantic model source files in this directory:
- .PBIX files (Power BI Desktop files)
- .BIM files (Tabular Model files)

The deployment pipeline will automatically detect the file format and deploy accordingly.

Example:
- $SemanticModelName.pbix
- $SemanticModelName.bim
"@
        Set-Content -Path (Join-Path $sourcePath "README.md") -Value $sourceReadme -Force
    }

    # Create ModelSrc directory (for pbi-tools extracted content)
    $modelSrcPath = Join-Path $semanticModelPath "ModelSrc"
    if (-not (Test-Path $modelSrcPath)) {
        Write-Host "Creating ModelSrc directory..." -ForegroundColor Green
        New-Item -ItemType Directory -Path $modelSrcPath -Force | Out-Null
        
        # Create README in ModelSrc directory
        $modelSrcReadme = @"
# ModelSrc - Extracted PBIX Content

This folder contains the extracted content from the PBIX file, generated automatically by the CI/CD pipeline using pbi-tools.

## Purpose

- **Version Control**: See line-by-line differences when the PBIX changes
- **Code Review**: Review model and report changes in pull requests
- **Audit Trail**: Track exactly what changed in each commit

## Contents

When a PBIX file is committed, the pipeline extracts:
- **Model/**: Data model definition (tables, relationships, measures, DAX)
- **Report/**: Report pages, visuals, and layout
- **DiagramLayout.json**: Model diagram positions
- **Connections.json**: Data source connections

## Important

- **Do NOT manually edit** files in this folder
- Files are auto-generated and committed by the pipeline
- Changes here are overwritten on each PBIX update

## How It Works

1. Developer commits PBIX to Source/ folder
2. Pipeline runs pbi-tools to extract PBIX content
3. Extracted files are committed to ModelSrc/
4. Azure DevOps shows diffs for review
"@
        Set-Content -Path (Join-Path $modelSrcPath "README.md") -Value $modelSrcReadme -Force
    }

    # Create _Metadata directory
    $metadataPath = Join-Path $semanticModelPath "_Metadata"
    if (-not (Test-Path $metadataPath)) {
        Write-Host "Creating _Metadata directory..." -ForegroundColor Green
        New-Item -ItemType Directory -Path $metadataPath -Force | Out-Null
    }

    # Create pipelines directory
    $pipelinesPath = Join-Path $semanticModelPath "pipelines"
    if (-not (Test-Path $pipelinesPath)) {
        Write-Host "Creating pipelines directory..." -ForegroundColor Green
        New-Item -ItemType Directory -Path $pipelinesPath -Force | Out-Null
    }

    Write-Host ""
    Write-Host "Creating configuration files..." -ForegroundColor Cyan

    # Create semantic-model-config.json
    $semanticModelConfig = @{
        semanticModelName = $SemanticModelName
        workspacePrefix   = $workspaceProdName
        displayName       = $DisplayName
        description       = $Description
        type              = "semanticModel"
        environments      = @("Sandbox", "Dev", "Test", "Prod")
        parentWorkspace   = $WorkspaceName
        fileFormat        = ""  # Will be auto-detected from Source folder
        settings = @{
            enableRefresh = $true
        }
    } | ConvertTo-Json -Depth 10

    $configPath = Join-Path $metadataPath "semantic-model-config.json"
    if (-not (Test-Path $configPath) -or $Force) {
        Set-Content -Path $configPath -Value $semanticModelConfig -Force
        Write-Host "  Created: semantic-model-config.json" -ForegroundColor Green
    }
    else {
        Write-Host "  Skipped: semantic-model-config.json (already exists)" -ForegroundColor Yellow
    }

    # Create datasetrefresh.json
    $refreshConfig = @{
        jsonBody = @{
            value = @{
                days            = @("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
                times           = @("02:00", "08:00", "14:00", "20:00")
                localTimeZoneId = "UTC"
            }
        }
    } | ConvertTo-Json -Depth 10

    $refreshPath = Join-Path $metadataPath "datasetrefresh.json"
    if (-not (Test-Path $refreshPath) -or $Force) {
        Set-Content -Path $refreshPath -Value $refreshConfig -Force
        Write-Host "  Created: datasetrefresh.json" -ForegroundColor Green
    }
    else {
        Write-Host "  Skipped: datasetrefresh.json (already exists)" -ForegroundColor Yellow
    }

    # Create parameters.json
    $parametersConfig = @{
        _description = "Semantic model parameters for environment-specific configuration"
        parameters   = @(
            @{
                name  = "ServerName"
                value = "your-server.database.windows.net"
            }
            @{
                name  = "DatabaseName"
                value = "your-database"
            }
        )
    } | ConvertTo-Json -Depth 10

    $parametersPath = Join-Path $metadataPath "parameters.json"
    if (-not (Test-Path $parametersPath) -or $Force) {
        Set-Content -Path $parametersPath -Value $parametersConfig -Force
        Write-Host "  Created: parameters.json" -ForegroundColor Green
    }
    else {
        Write-Host "  Skipped: parameters.json (already exists)" -ForegroundColor Yellow
    }

    # Create environment-specific permissions files
    # Note: Gateway configurations are managed centrally in SharedResource/PBI-Gateway/
    $environments = @("Sandbox", "Dev", "Test", "Prod")
    foreach ($env in $environments) {
        # Create {Environment}-permissions.json
        $permissionsConfig = @{
            _permissionDefinitions = @{
                _comment     = "Power BI Semantic Model Permissions (per Microsoft Learn documentation)"
                permissions  = @{
                    Read    = "View reports and query data from the semantic model"
                    Build   = "Create new reports, Analyze in Excel, query via XMLA endpoint"
                    Reshare = "Share the semantic model with other users"
                    Write   = "Republish, edit via XMLA, trigger refresh, edit settings"
                }
                _note = "Owner is not a permission but a role - has all permissions plus can configure scheduled refresh and credentials"
            }
            environment = $env
            permissions = @(
                @{
                    principal  = "user@example.com"
                    permission = "Write"
                    type       = "User"
                }
            )
        } | ConvertTo-Json -Depth 10

        $permissionsPath = Join-Path $metadataPath "$env-permissions.json"
        if (-not (Test-Path $permissionsPath) -or $Force) {
            Set-Content -Path $permissionsPath -Value $permissionsConfig -Force
            Write-Host "  Created: $env-permissions.json" -ForegroundColor Green
        }
        else {
            Write-Host "  Skipped: $env-permissions.json (already exists)" -ForegroundColor Yellow
        }
    }

    # Create azure-pipelines.yml
    $pipelineYaml = @"
# Power BI Semantic Model Deployment Pipeline - $SemanticModelName
# This pipeline uses the centralized semantic-model-deploy-pipeline.yml template
# All pipeline logic is managed centrally for easy updates across all semantic models
#
# To update pipeline behavior for all semantic models, edit:
# BI_Platform_Project/SharedResource/PipelineTemplates/semantic-model-deploy-pipeline.yml
#
# NOTE: This pipeline ONLY triggers on changes to this specific semantic model.
# Changes to SharedResource will NOT trigger this pipeline automatically.
# If SharedResource templates are updated, manually trigger this pipeline to pick up changes.

name: 'PowerBI-SemanticModel-Deployment - $SemanticModelName'

trigger:
  branches:
    include:
    - main
    - develop
  paths:
    include:
    - BI_Platform_Project/$WorkspaceName/$SemanticModelName/_Metadata/**

pr:
  branches:
    include:
    - main
    - develop
  paths:
    include:
    - BI_Platform_Project/$WorkspaceName/$SemanticModelName/_Metadata/**

variables:
- group: Contoso-PowerBI-Secrets # Contains TenantId, KeyVaultName, ServiceConnectionName, ResourceGroupName

# Pool definition required for Azure DevOps validation
# Note: Template stages will use their own pool definitions, but root-level pool is needed for validation
pool:
  vmImage: 'windows-latest'

stages:
- template: /BI_Platform_Project/SharedResource/PipelineTemplates/semantic-model-deploy-pipeline.yml
  parameters:
    WorkspaceName: '$WorkspaceName'
    SemanticModelName: '$SemanticModelName'
    SemanticModelFolderPath: 'BI_Platform_Project/$WorkspaceName/$SemanticModelName'
    UseManagedIdentity: false # Set to true only if using self-hosted Azure VM agents with Managed Identity
    SkipCapacityAssignment: false
"@

    $pipelinePath = Join-Path $pipelinesPath "azure-pipelines.yml"
    if (-not (Test-Path $pipelinePath) -or $Force) {
        Set-Content -Path $pipelinePath -Value $pipelineYaml -Force
        Write-Host "  Created: pipelines/azure-pipelines.yml" -ForegroundColor Green
    }
    else {
        Write-Host "  Skipped: pipelines/azure-pipelines.yml (already exists)" -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "Semantic Model Structure Created Successfully!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "Next Steps:" -ForegroundColor Cyan
    Write-Host "1. Place your semantic model file (.PBIX or .BIM) in the Source/ directory" -ForegroundColor Yellow
    Write-Host "2. Review and update all configuration files in _Metadata/ directory:" -ForegroundColor Yellow
    Write-Host "   - semantic-model-config.json (base configuration with workspacePrefix and enableRefresh)" -ForegroundColor Gray
    Write-Host "   - datasetrefresh.json (refresh schedule)" -ForegroundColor Gray
    Write-Host "   - {Environment}-permissions.json (environment-specific permissions)" -ForegroundColor Gray
    Write-Host "3. Review the pipeline configuration in pipelines/azure-pipelines.yml" -ForegroundColor Yellow
    Write-Host "4. Commit the changes to trigger the deployment pipeline" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "Semantic Model Path: $semanticModelPath" -ForegroundColor Cyan
}
catch {
    Write-Error "Failed to create semantic model structure: $_"
    Write-Error "Error details: $($_.Exception.Message)"
    if ($_.Exception.InnerException) {
        Write-Error "Inner exception: $($_.Exception.InnerException.Message)"
    }
    exit 1
}

