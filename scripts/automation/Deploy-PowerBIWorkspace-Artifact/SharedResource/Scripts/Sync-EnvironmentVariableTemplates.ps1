<#
.SYNOPSIS
    Generates per-environment Azure DevOps variable template files from devops-environments.yml.

.DESCRIPTION
    Reads the single source of truth (zz_DevOps-Config/devops-environments.yml) and generates
    the per-environment variable template files used by the workspace deployment pipeline stages.

    This eliminates manual duplication and prevents configuration drift between the central
    config and the pipeline variable files.

    Generated files:
      SharedResource/PipelineTemplates/Variables/sandbox-variables.yml
      SharedResource/PipelineTemplates/Variables/dev-variables.yml
      SharedResource/PipelineTemplates/Variables/test-variables.yml
      SharedResource/PipelineTemplates/Variables/prod-variables.yml

.PARAMETER EnvironmentConfigPath
    Path to devops-environments.yml. Auto-detected from the repository root if not provided.

.PARAMETER OutputDirectory
    Path to the Variables output directory. Auto-detected if not provided.

.PARAMETER SourcesDirectory
    Build sources directory. Defaults to $env:BUILD_SOURCESDIRECTORY or auto-detects from .git root.

.PARAMETER Force
    Overwrite files even if content is identical.

.EXAMPLE
    .\Sync-EnvironmentVariableTemplates.ps1
    # Auto-detects paths and regenerates all variable files

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$EnvironmentConfigPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputDirectory,

    [Parameter(Mandatory = $false)]
    [string]$SourcesDirectory,

    [Parameter(Mandatory = $false)]
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# ============================================================================
# Dot-source dependencies
# ============================================================================
. "$PSScriptRoot\Ensure-YamlModule.ps1"

# ============================================================================
# Path Resolution
# ============================================================================
# Resolve repository root
if ([string]::IsNullOrWhiteSpace($SourcesDirectory)) {
    $SourcesDirectory = $env:BUILD_SOURCESDIRECTORY
}
if ([string]::IsNullOrWhiteSpace($SourcesDirectory)) {
    # Walk up from script location to find .git root
    $searchDir = $PSScriptRoot
    while ($searchDir -and -not (Test-Path (Join-Path $searchDir '.git'))) {
        $searchDir = Split-Path $searchDir -Parent
    }
    if ($searchDir) {
        $SourcesDirectory = $searchDir
    }
    else {
        throw "Could not auto-detect repository root. Provide -SourcesDirectory."
    }
}

$basePath = Join-Path $SourcesDirectory 'PowerBI-Deployment'
if (-not (Test-Path $basePath)) {
    throw "PowerBI-Deployment folder not found at: $basePath"
}

# Resolve environment config path
if ([string]::IsNullOrWhiteSpace($EnvironmentConfigPath)) {
    $EnvironmentConfigPath = Join-Path $basePath 'zz_DevOps-Config/devops-environments.yml'
}
if (-not (Test-Path $EnvironmentConfigPath)) {
    throw "Environment config file not found: $EnvironmentConfigPath"
}

# Resolve output directory
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $basePath 'SharedResource/PipelineTemplates/Variables'
}
if (-not (Test-Path $OutputDirectory)) {
    throw "Output directory not found: $OutputDirectory"
}

# ============================================================================
# Header
# ============================================================================
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Sync Environment Variable Templates" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Environment Config: $EnvironmentConfigPath" -ForegroundColor Yellow
Write-Host "Output Directory:   $OutputDirectory" -ForegroundColor Yellow
Write-Host ""

# ============================================================================
# Load and Validate Configuration
# ============================================================================
Write-Host "Loading configuration..." -ForegroundColor Yellow

$configContent = Get-Content $EnvironmentConfigPath -Raw -ErrorAction Stop
$config = ConvertFrom-Yaml $configContent

if (-not $config.ContainsKey('environments')) {
    throw "Missing required key 'environments' in $EnvironmentConfigPath"
}

$environments = $config['environments']
$requiredFields = @('name', 'serviceConnection', 'keyVaultName', 'resourceGroupName')

foreach ($envKey in $environments.Keys) {
    $envConfig = $environments[$envKey]
    foreach ($field in $requiredFields) {
        if (-not $envConfig.ContainsKey($field) -or [string]::IsNullOrWhiteSpace($envConfig[$field])) {
            throw "Environment '$envKey' missing required field '$field' in $EnvironmentConfigPath"
        }
    }
}

Write-Host "  Loaded $($environments.Count) environment(s): $($environments.Keys -join ', ')" -ForegroundColor Green

# ============================================================================
# Environment Display Metadata
# ============================================================================
$envDisplayInfo = @{
    'sandbox' = @{ Label = 'Sandbox';    Description = 'Sandbox environment configuration' }
    'dev'     = @{ Label = 'Dev';        Description = 'Development environment configuration' }
    'test'    = @{ Label = 'Test';       Description = 'Test/UAT environment configuration' }
    'prod'    = @{ Label = 'Prod';       Description = 'Production environment configuration' }
}

# ============================================================================
# Generate Variable Template Content
# ============================================================================
function Build-VariableTemplateContent {
    param(
        [string]$EnvironmentKey,
        [hashtable]$EnvConfig
    )

    $display = $envDisplayInfo[$EnvironmentKey]
    if (-not $display) {
        $display = @{ Label = $EnvironmentKey; Description = "$EnvironmentKey environment configuration" }
    }

    $label = $display.Label
    $description = $display.Description
    $envName = $EnvConfig['name']
    $serviceConnection = $EnvConfig['serviceConnection']
    $keyVaultName = $EnvConfig['keyVaultName']
    $resourceGroupName = $EnvConfig['resourceGroupName']

    $content = @"
# ============================================================================
# AUTO-GENERATED - DO NOT EDIT DIRECTLY
# Source: zz_DevOps-Config/devops-environments.yml
# Script: SharedResource/Scripts/Sync-EnvironmentVariableTemplates.ps1
# To modify values, edit devops-environments.yml and re-run the sync script.
# ============================================================================
#
# $label Environment Variables
# $description
#
# Usage: Include in $label deploy stage variables section:
#   variables:
#   - template: /PowerBI-Deployment/SharedResource/PipelineTemplates/Variables/$EnvironmentKey-variables.yml

variables:
  - name: EnvironmentName
    value: '$envName'
  - name: ServiceConnectionName
    value: '$serviceConnection'
  - name: KeyVaultName
    value: '$keyVaultName'
  - name: ResourceGroupName
    value: '$resourceGroupName'
"@

    return $content
}

# ============================================================================
# Generate and Write Files
# ============================================================================
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Generating Variable Templates" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

$results = @{
    Created   = @()
    Updated   = @()
    Unchanged = @()
}

foreach ($envKey in @('sandbox', 'dev', 'test', 'prod')) {
    if (-not $environments.ContainsKey($envKey)) {
        Write-Warning "Environment '$envKey' not found in config, skipping."
        continue
    }

    $envConfig = $environments[$envKey]
    $fileName = "$envKey-variables.yml"
    $filePath = Join-Path $OutputDirectory $fileName

    # Generate new content
    $newContent = Build-VariableTemplateContent -EnvironmentKey $envKey -EnvConfig $envConfig
    # Normalize line endings to LF
    $newContent = $newContent -replace "`r`n", "`n"
    # Ensure trailing newline
    if (-not $newContent.EndsWith("`n")) {
        $newContent += "`n"
    }

    # Compare with existing
    $fileExists = Test-Path $filePath
    $contentChanged = $true

    if ($fileExists -and -not $Force) {
        $existingContent = [System.IO.File]::ReadAllText($filePath)
        $existingContent = $existingContent -replace "`r`n", "`n"
        if ($existingContent -eq $newContent) {
            $contentChanged = $false
        }
    }

    if (-not $fileExists) {
        [System.IO.File]::WriteAllText($filePath, $newContent, [System.Text.UTF8Encoding]::new($false))
        Write-Host "  [CREATED] $fileName" -ForegroundColor Green
        $results.Created += $fileName
    }
    elseif ($contentChanged) {
        # Show what changed
        if ($fileExists) {
            $existingContent = [System.IO.File]::ReadAllText($filePath)
            $oldLines = ($existingContent -replace "`r`n", "`n").Split("`n") | Where-Object { $_ -match "^\s+-\s+name:\s+" -or $_ -match "^\s+value:\s+" }
            $newLines = ($newContent).Split("`n") | Where-Object { $_ -match "^\s+-\s+name:\s+" -or $_ -match "^\s+value:\s+" }

            # Parse old variables into a hashtable
            $oldVars = @{}
            for ($i = 0; $i -lt $oldLines.Count; $i += 2) {
                if ($i + 1 -lt $oldLines.Count) {
                    $varName = ($oldLines[$i] -replace ".*name:\s*'?([^']+)'?.*", '$1').Trim()
                    $varValue = ($oldLines[$i + 1] -replace ".*value:\s*'?([^']*)'?.*", '$1').Trim()
                    $oldVars[$varName] = $varValue
                }
            }

            # Parse new variables into a hashtable
            $newVars = @{}
            for ($i = 0; $i -lt $newLines.Count; $i += 2) {
                if ($i + 1 -lt $newLines.Count) {
                    $varName = ($newLines[$i] -replace ".*name:\s*'?([^']+)'?.*", '$1').Trim()
                    $varValue = ($newLines[$i + 1] -replace ".*value:\s*'?([^']*)'?.*", '$1').Trim()
                    $newVars[$varName] = $varValue
                }
            }

            # Report changes
            foreach ($key in $newVars.Keys) {
                if (-not $oldVars.ContainsKey($key)) {
                    Write-Host "    + $key = '$($newVars[$key])'" -ForegroundColor Green
                }
                elseif ($oldVars[$key] -ne $newVars[$key]) {
                    Write-Host "    ~ $key`: '$($oldVars[$key])' -> '$($newVars[$key])'" -ForegroundColor Yellow
                }
            }
            foreach ($key in $oldVars.Keys) {
                if (-not $newVars.ContainsKey($key)) {
                    Write-Host "    - $key (removed)" -ForegroundColor Red
                }
            }
        }

        [System.IO.File]::WriteAllText($filePath, $newContent, [System.Text.UTF8Encoding]::new($false))
        Write-Host "  [UPDATED] $fileName" -ForegroundColor Yellow
        $results.Updated += $fileName
    }
    else {
        Write-Host "  [UNCHANGED] $fileName" -ForegroundColor Gray
        $results.Unchanged += $fileName
    }
}

# ============================================================================
# Summary
# ============================================================================
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Summary" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Created:   $($results.Created.Count)" -ForegroundColor Green
Write-Host "  Updated:   $($results.Updated.Count)" -ForegroundColor Yellow
Write-Host "  Unchanged: $($results.Unchanged.Count)" -ForegroundColor Gray
Write-Host "========================================" -ForegroundColor Cyan

# Return summary for programmatic use
return [PSCustomObject]@{
    Created   = $results.Created
    Updated   = $results.Updated
    Unchanged = $results.Unchanged
}
