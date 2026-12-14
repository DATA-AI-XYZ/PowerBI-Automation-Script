<#
.SYNOPSIS
    Creates a new Power BI workspace folder structure from template.

.DESCRIPTION
    This script creates a complete workspace folder structure by copying from
    zz_ProjectTemplate/WorkspaceTemplate and replacing template values with
    the new workspace name.

.PARAMETER WorkspaceName
    Name of the new workspace (e.g., "Contoso-Finance"). Spaces will be replaced with hyphens.

.PARAMETER ProjectRoot
    Root path of the project containing BI_Platform_Project folder.
    If not specified, the script auto-detects the project root.

.PARAMETER Force
    Overwrite existing files if they already exist.

.EXAMPLE
    .\New-WorkspaceStructure.ps1
    
    Prompts for WorkspaceName and creates the workspace structure.

.EXAMPLE
    .\New-WorkspaceStructure.ps1 -WorkspaceName "Contoso-Finance"
    
    Creates workspace structure for "Contoso-Finance".

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: PowerShell 5.1 or later
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$WorkspaceName = "",

    [Parameter(Mandatory = $false)]
    [string]$ProjectRoot = "",

    [Parameter(Mandatory = $false)]
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# Template placeholder name
$TemplateName = "Contoso-Sales"

function Find-ProjectRoot {
    param([string]$StartPath)
    
    if (Test-Path (Join-Path $StartPath "BI_Platform_Project")) {
        return $StartPath
    }
    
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

function Format-Name {
    param([string]$Name)
    return $Name.Trim() -replace '\s+', '-'
}

# Auto-detect project root if not provided
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    Write-Host "Auto-detecting project root..." -ForegroundColor Cyan
    
    $ProjectRoot = Find-ProjectRoot -StartPath (Get-Location).Path
    
    if ($null -eq $ProjectRoot) {
        $scriptDir = $PSScriptRoot
        if (-not [string]::IsNullOrEmpty($scriptDir)) {
            $ProjectRoot = Find-ProjectRoot -StartPath $scriptDir
        }
    }
    
    if ($null -eq $ProjectRoot) {
        Write-Error "Could not auto-detect project root. Please provide -ProjectRoot parameter."
        exit 1
    }
    
    Write-Host "Found project root: $ProjectRoot" -ForegroundColor Green
}

# Validate project root
if (-not (Test-Path $ProjectRoot)) {
    Write-Error "Project root does not exist: $ProjectRoot"
    exit 1
}

$BasePath = Join-Path $ProjectRoot "BI_Platform_Project"
if (-not (Test-Path $BasePath)) {
    Write-Error "BI_Platform_Project folder does not exist in: $ProjectRoot"
    exit 1
}

# Validate template exists
$TemplatePath = Join-Path $BasePath "zz_ProjectTemplate/WorkspaceTemplate/$TemplateName"
if (-not (Test-Path $TemplatePath)) {
    Write-Error "Template not found: $TemplatePath"
    exit 1
}

# Prompt for WorkspaceName if not provided
if ([string]::IsNullOrWhiteSpace($WorkspaceName)) {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Create New Workspace Structure" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""
    $WorkspaceName = Read-Host "Enter Workspace Name (spaces will be replaced with hyphens)"
    
    if ([string]::IsNullOrWhiteSpace($WorkspaceName)) {
        Write-Error "Workspace name cannot be empty."
        exit 1
    }
}

# Format workspace name (replace spaces with hyphens)
$WorkspaceName = Format-Name -Name $WorkspaceName

Write-Host ""
Write-Host "Workspace Name: $WorkspaceName" -ForegroundColor Yellow

# Check if workspace already exists
$TargetPath = Join-Path $BasePath $WorkspaceName
if ((Test-Path $TargetPath) -and -not $Force) {
    Write-Error "Workspace already exists: $TargetPath. Use -Force to overwrite."
    exit 1
}

try {
    Write-Host ""
    Write-Host "Creating workspace structure..." -ForegroundColor Cyan
    
    # Create target workspace directory
    if (-not (Test-Path $TargetPath)) {
        New-Item -ItemType Directory -Path $TargetPath -Force | Out-Null
        Write-Host "  Created: $WorkspaceName/" -ForegroundColor Green
    }
    
    # Create _Metadata directory
    $TargetMetadataPath = Join-Path $TargetPath "_Metadata"
    if (-not (Test-Path $TargetMetadataPath)) {
        New-Item -ItemType Directory -Path $TargetMetadataPath -Force | Out-Null
        Write-Host "  Created: $WorkspaceName/_Metadata/" -ForegroundColor Green
    }
    
    # Create pipelines directory
    $TargetPipelinesPath = Join-Path $TargetMetadataPath "pipelines"
    if (-not (Test-Path $TargetPipelinesPath)) {
        New-Item -ItemType Directory -Path $TargetPipelinesPath -Force | Out-Null
        Write-Host "  Created: $WorkspaceName/_Metadata/pipelines/" -ForegroundColor Green
    }
    
    # Copy and transform workspace-config.json
    $SourceConfigPath = Join-Path $TemplatePath "_Metadata/workspace-config.json"
    $TargetConfigPath = Join-Path $TargetMetadataPath "workspace-config.json"
    
    $configContent = Get-Content $SourceConfigPath -Raw
    $configContent = $configContent -replace $TemplateName, $WorkspaceName
    Set-Content -Path $TargetConfigPath -Value $configContent -Force
    Write-Host "  Created: workspace-config.json" -ForegroundColor Green
    
    # Copy and transform member files
    $memberFiles = @("Dev-members.json", "Test-members.json", "Sandbox-members.json", "Prod-members.json")
    foreach ($memberFile in $memberFiles) {
        $SourceMemberPath = Join-Path $TemplatePath "_Metadata/$memberFile"
        $TargetMemberPath = Join-Path $TargetMetadataPath $memberFile
        
        if (Test-Path $SourceMemberPath) {
            $memberContent = Get-Content $SourceMemberPath -Raw
            $memberContent = $memberContent -replace $TemplateName, $WorkspaceName
            Set-Content -Path $TargetMemberPath -Value $memberContent -Force
            Write-Host "  Created: $memberFile" -ForegroundColor Green
        }
    }
    
    # Copy and transform pipeline file
    $SourcePipelinePath = Join-Path $TemplatePath "_Metadata/pipelines/azure-pipelines.yml"
    $TargetPipelinePath = Join-Path $TargetPipelinesPath "azure-pipelines.yml"
    
    if (Test-Path $SourcePipelinePath) {
        $pipelineContent = Get-Content $SourcePipelinePath -Raw
        $pipelineContent = $pipelineContent -replace $TemplateName, $WorkspaceName
        Set-Content -Path $TargetPipelinePath -Value $pipelineContent -Force
        Write-Host "  Created: pipelines/azure-pipelines.yml" -ForegroundColor Green
    }
    
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "Workspace Structure Created Successfully!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "Workspace Path: $TargetPath" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Next Steps:" -ForegroundColor Cyan
    Write-Host "1. Review and update workspace-config.json" -ForegroundColor Yellow
    Write-Host "2. Update member files with appropriate users" -ForegroundColor Yellow
    Write-Host "3. Use New-DatasetStructure.ps1 to add datasets" -ForegroundColor Yellow
    Write-Host "4. Commit changes to trigger deployment pipeline" -ForegroundColor Yellow
}
catch {
    Write-Error "Failed to create workspace structure: $_"
    exit 1
}

