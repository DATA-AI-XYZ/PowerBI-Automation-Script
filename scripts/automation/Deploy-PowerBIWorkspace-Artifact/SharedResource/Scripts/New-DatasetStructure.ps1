<#
.SYNOPSIS
    Creates a new Power BI dataset/semantic model folder structure from template.

.DESCRIPTION
    This script creates a complete dataset folder structure by copying from
    zz_ProjectTemplate/DatasetTemplate and replacing template values with
    the new dataset and workspace names. If the workspace doesn't exist,
    it will be created automatically.

.PARAMETER WorkspaceName
    Name of the target workspace (e.g., "Contoso-Finance"). Spaces will be replaced with hyphens.

.PARAMETER DatasetName
    Name of the new dataset (e.g., "Sales-Report"). Spaces will be replaced with hyphens.

.PARAMETER SourceType
    Type of source file: "PBIX" or "BIM" (Tabular Editor).

.PARAMETER ProjectRoot
    Root path of the project containing BI_Platform_Project folder.
    If not specified, the script auto-detects the project root.

.PARAMETER Force
    Overwrite existing files if they already exist.

.EXAMPLE
    .\New-DatasetStructure.ps1
    
    Prompts for WorkspaceName, DatasetName, and SourceType.

.EXAMPLE
    .\New-DatasetStructure.ps1 -WorkspaceName "Contoso-Finance" -DatasetName "Sales-Report" -SourceType "BIM"
    
    Creates dataset structure with BIM file.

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
    [string]$DatasetName = "",

    [Parameter(Mandatory = $false)]
    [ValidateSet("PBIX", "BIM", "")]
    [string]$SourceType = "",

    [Parameter(Mandatory = $false)]
    [string]$ProjectRoot = "",

    [Parameter(Mandatory = $false)]
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# Template placeholder names
$TemplateWorkspaceName = "Contoso-Sales"
$TemplateDatasetName = "Digital_Report"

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

# Validate dataset template exists
$DatasetTemplatePath = Join-Path $BasePath "zz_ProjectTemplate/DatasetTemplate/$TemplateDatasetName"
if (-not (Test-Path $DatasetTemplatePath)) {
    Write-Error "Dataset template not found: $DatasetTemplatePath"
    exit 1
}

# Prompt for inputs if not provided
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Create New Dataset Structure" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

if ([string]::IsNullOrWhiteSpace($WorkspaceName)) {
    $WorkspaceName = Read-Host "Enter Workspace Name (spaces will be replaced with hyphens)"
    if ([string]::IsNullOrWhiteSpace($WorkspaceName)) {
        Write-Error "Workspace name cannot be empty."
        exit 1
    }
}

if ([string]::IsNullOrWhiteSpace($DatasetName)) {
    $DatasetName = Read-Host "Enter Dataset Name (spaces will be replaced with hyphens)"
    if ([string]::IsNullOrWhiteSpace($DatasetName)) {
        Write-Error "Dataset name cannot be empty."
        exit 1
    }
}

if ([string]::IsNullOrWhiteSpace($SourceType)) {
    Write-Host ""
    Write-Host "Select Source Type:" -ForegroundColor Yellow
    Write-Host "  1. PBIX (Power BI Desktop)" -ForegroundColor Gray
    Write-Host "  2. BIM (Tabular Editor / TE3)" -ForegroundColor Gray
    Write-Host ""
    $choice = Read-Host "Enter choice (1 or 2)"
    
    switch ($choice) {
        "1" { $SourceType = "PBIX" }
        "2" { $SourceType = "BIM" }
        default {
            Write-Error "Invalid choice. Please enter 1 or 2."
            exit 1
        }
    }
}

# Format names (replace spaces with hyphens)
$WorkspaceName = Format-Name -Name $WorkspaceName
$DatasetName = Format-Name -Name $DatasetName

Write-Host ""
Write-Host "Workspace Name: $WorkspaceName" -ForegroundColor Yellow
Write-Host "Dataset Name: $DatasetName" -ForegroundColor Yellow
Write-Host "Source Type: $SourceType" -ForegroundColor Yellow

# Check if workspace exists, create if not
$WorkspacePath = Join-Path $BasePath $WorkspaceName
if (-not (Test-Path $WorkspacePath)) {
    Write-Host ""
    Write-Host "Workspace does not exist. Creating workspace structure..." -ForegroundColor Cyan
    
    # Call New-WorkspaceStructure.ps1
    $WorkspaceScriptPath = Join-Path $PSScriptRoot "New-WorkspaceStructure.ps1"
    if (-not (Test-Path $WorkspaceScriptPath)) {
        Write-Error "New-WorkspaceStructure.ps1 not found at: $WorkspaceScriptPath"
        exit 1
    }
    
    & $WorkspaceScriptPath -WorkspaceName $WorkspaceName -ProjectRoot $ProjectRoot -Force:$Force
    
    if ($LASTEXITCODE -ne 0) {
        Write-Error "Failed to create workspace structure."
        exit 1
    }
}

# Check if dataset already exists
$DatasetPath = Join-Path $WorkspacePath $DatasetName
if ((Test-Path $DatasetPath) -and -not $Force) {
    Write-Error "Dataset already exists: $DatasetPath. Use -Force to overwrite."
    exit 1
}

try {
    Write-Host ""
    Write-Host "Creating dataset structure..." -ForegroundColor Cyan
    
    # Create target dataset directory
    if (-not (Test-Path $DatasetPath)) {
        New-Item -ItemType Directory -Path $DatasetPath -Force | Out-Null
        Write-Host "  Created: $DatasetName/" -ForegroundColor Green
    }
    
    # Create _Metadata directory
    $TargetMetadataPath = Join-Path $DatasetPath "_Metadata"
    if (-not (Test-Path $TargetMetadataPath)) {
        New-Item -ItemType Directory -Path $TargetMetadataPath -Force | Out-Null
        Write-Host "  Created: $DatasetName/_Metadata/" -ForegroundColor Green
    }
    
    # Create pipelines directory
    $TargetPipelinesPath = Join-Path $DatasetPath "pipelines"
    if (-not (Test-Path $TargetPipelinesPath)) {
        New-Item -ItemType Directory -Path $TargetPipelinesPath -Force | Out-Null
        Write-Host "  Created: $DatasetName/pipelines/" -ForegroundColor Green
    }
    
    # Create Source directory
    $TargetSourcePath = Join-Path $DatasetPath "Source"
    if (-not (Test-Path $TargetSourcePath)) {
        New-Item -ItemType Directory -Path $TargetSourcePath -Force | Out-Null
        Write-Host "  Created: $DatasetName/Source/" -ForegroundColor Green
    }
    
    # Copy and transform semantic-model-config.json
    $SourceConfigPath = Join-Path $DatasetTemplatePath "_Metadata/semantic-model-config.json"
    $TargetConfigPath = Join-Path $TargetMetadataPath "semantic-model-config.json"
    
    $configContent = Get-Content $SourceConfigPath -Raw
    $configContent = $configContent -replace $TemplateDatasetName, $DatasetName
    $configContent = $configContent -replace $TemplateWorkspaceName, $WorkspaceName
    Set-Content -Path $TargetConfigPath -Value $configContent -Force
    Write-Host "  Created: semantic-model-config.json" -ForegroundColor Green
    
    # Copy and transform permission files
    $permissionFiles = @("Dev-permissions.json", "Test-permissions.json", "Sandbox-permissions.json", "Prod-permissions.json")
    foreach ($permFile in $permissionFiles) {
        $SourcePermPath = Join-Path $DatasetTemplatePath "_Metadata/$permFile"
        $TargetPermPath = Join-Path $TargetMetadataPath $permFile
        
        if (Test-Path $SourcePermPath) {
            $permContent = Get-Content $SourcePermPath -Raw
            $permContent = $permContent -replace $TemplateDatasetName, $DatasetName
            $permContent = $permContent -replace $TemplateWorkspaceName, $WorkspaceName
            Set-Content -Path $TargetPermPath -Value $permContent -Force
            Write-Host "  Created: $permFile" -ForegroundColor Green
        }
    }
    
    # Copy parameters.json
    $SourceParamsPath = Join-Path $DatasetTemplatePath "_Metadata/parameters.json"
    $TargetParamsPath = Join-Path $TargetMetadataPath "parameters.json"
    
    if (Test-Path $SourceParamsPath) {
        $paramsContent = Get-Content $SourceParamsPath -Raw
        $paramsContent = $paramsContent -replace $TemplateDatasetName, $DatasetName
        $paramsContent = $paramsContent -replace $TemplateWorkspaceName, $WorkspaceName
        Set-Content -Path $TargetParamsPath -Value $paramsContent -Force
        Write-Host "  Created: parameters.json" -ForegroundColor Green
    }
    
    # Copy datasetrefresh.json
    $SourceRefreshPath = Join-Path $DatasetTemplatePath "_Metadata/datasetrefresh.json"
    $TargetRefreshPath = Join-Path $TargetMetadataPath "datasetrefresh.json"
    
    if (Test-Path $SourceRefreshPath) {
        Copy-Item -Path $SourceRefreshPath -Destination $TargetRefreshPath -Force
        Write-Host "  Created: datasetrefresh.json" -ForegroundColor Green
    }
    
    # Copy and transform azure-pipelines.yml
    $SourcePipelinePath = Join-Path $DatasetTemplatePath "pipelines/azure-pipelines.yml"
    $TargetPipelinePath = Join-Path $TargetPipelinesPath "azure-pipelines.yml"
    
    if (Test-Path $SourcePipelinePath) {
        $pipelineContent = Get-Content $SourcePipelinePath -Raw
        $pipelineContent = $pipelineContent -replace $TemplateDatasetName, $DatasetName
        $pipelineContent = $pipelineContent -replace $TemplateWorkspaceName, $WorkspaceName
        Set-Content -Path $TargetPipelinePath -Value $pipelineContent -Force
        Write-Host "  Created: pipelines/azure-pipelines.yml" -ForegroundColor Green
    }
    
    # Create source file based on SourceType
    if ($SourceType -eq "PBIX") {
        # Create placeholder PBIX file
        $PbixPath = Join-Path $TargetSourcePath "$DatasetName.pbix"
        [byte[]]$emptyBytes = @()
        [System.IO.File]::WriteAllBytes($PbixPath, $emptyBytes)
        Write-Host "  Created: Source/$DatasetName.pbix (placeholder)" -ForegroundColor Green
    }
    elseif ($SourceType -eq "BIM") {
        # Copy and rename BIM file from template
        $SourceBimPath = Join-Path $DatasetTemplatePath "Source/$TemplateDatasetName.BIM"
        $TargetBimPath = Join-Path $TargetSourcePath "$DatasetName.BIM"
        
        if (Test-Path $SourceBimPath) {
            Copy-Item -Path $SourceBimPath -Destination $TargetBimPath -Force
            Write-Host "  Created: Source/$DatasetName.BIM" -ForegroundColor Green
        }
        else {
            # Create empty BIM file if template doesn't exist
            Set-Content -Path $TargetBimPath -Value "" -Force
            Write-Host "  Created: Source/$DatasetName.BIM (empty)" -ForegroundColor Green
        }
    }
    
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host "Dataset Structure Created Successfully!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "Dataset Path: $DatasetPath" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Next Steps:" -ForegroundColor Cyan
    Write-Host "1. Replace the placeholder source file with your actual .$SourceType file" -ForegroundColor Yellow
    Write-Host "2. Review and update semantic-model-config.json" -ForegroundColor Yellow
    Write-Host "3. Update permission files with appropriate users" -ForegroundColor Yellow
    Write-Host "4. Configure parameters.json and datasetrefresh.json" -ForegroundColor Yellow
    Write-Host "5. Commit changes to trigger deployment pipeline" -ForegroundColor Yellow
}
catch {
    Write-Error "Failed to create dataset structure: $_"
    exit 1
}

