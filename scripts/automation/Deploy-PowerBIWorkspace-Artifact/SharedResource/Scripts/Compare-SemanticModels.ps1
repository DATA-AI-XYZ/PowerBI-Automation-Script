<#
.SYNOPSIS
    Compares two .bim (Tabular Model) files and generates a diff report.

.PARAMETER SourceBimPath
    Path to the source (PR branch) .bim file.

.PARAMETER TargetBimPath
    Path to the target (main branch) .bim file.

.PARAMETER OutputReportPath
    Path where the markdown diff report will be saved.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourceBimPath,

    [Parameter(Mandatory = $true)]
    [string]$TargetBimPath,

    [Parameter(Mandatory = $false)]
    [string]$OutputReportPath = "model-diff-report.md"
)

$ErrorActionPreference = 'Stop'

function Get-ModelObjects {
    param([PSCustomObject]$Model)
    
    $objects = @{
        Tables = @()
        Measures = @()
        Columns = @()
        Relationships = @()
        Roles = @()
    }
    
    if ($Model.model.tables) {
        foreach ($table in $Model.model.tables) {
            $objects.Tables += $table.name
            
            if ($table.columns) {
                foreach ($col in $table.columns) {
                    $objects.Columns += "$($table.name).$($col.name)"
                }
            }
            
            if ($table.measures) {
                foreach ($measure in $table.measures) {
                    $objects.Measures += "$($table.name).$($measure.name)"
                }
            }
        }
    }
    
    if ($Model.model.relationships) {
        foreach ($rel in $Model.model.relationships) {
            $objects.Relationships += "$($rel.fromTable).$($rel.fromColumn) -> $($rel.toTable).$($rel.toColumn)"
        }
    }
    
    if ($Model.model.roles) {
        foreach ($role in $Model.model.roles) {
            $objects.Roles += $role.name
        }
    }
    
    return $objects
}

function Compare-Arrays {
    param(
        [string[]]$Source,
        [string[]]$Target
    )
    
    $added = $Source | Where-Object { $_ -notin $Target }
    $removed = $Target | Where-Object { $_ -notin $Source }
    
    return @{
        Added = $added
        Removed = $removed
    }
}

# Load BIM files
Write-Host "Loading source BIM: $SourceBimPath" -ForegroundColor Cyan
$sourceModel = Get-Content $SourceBimPath -Raw | ConvertFrom-Json

Write-Host "Loading target BIM: $TargetBimPath" -ForegroundColor Cyan
$targetModel = Get-Content $TargetBimPath -Raw | ConvertFrom-Json

# Extract objects
$sourceObjects = Get-ModelObjects -Model $sourceModel
$targetObjects = Get-ModelObjects -Model $targetModel

# Compare each category
$tablesDiff = Compare-Arrays -Source $sourceObjects.Tables -Target $targetObjects.Tables
$measuresDiff = Compare-Arrays -Source $sourceObjects.Measures -Target $targetObjects.Measures
$columnsDiff = Compare-Arrays -Source $sourceObjects.Columns -Target $targetObjects.Columns
$relsDiff = Compare-Arrays -Source $sourceObjects.Relationships -Target $targetObjects.Relationships
$rolesDiff = Compare-Arrays -Source $sourceObjects.Roles -Target $targetObjects.Roles

# Generate report
$report = @"
# Semantic Model Diff Report

**Generated:** $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")

## Summary

| Category | Added | Removed |
|----------|-------|---------|
| Tables | $($tablesDiff.Added.Count) | $($tablesDiff.Removed.Count) |
| Columns | $($columnsDiff.Added.Count) | $($columnsDiff.Removed.Count) |
| Measures | $($measuresDiff.Added.Count) | $($measuresDiff.Removed.Count) |
| Relationships | $($relsDiff.Added.Count) | $($relsDiff.Removed.Count) |
| Roles | $($rolesDiff.Added.Count) | $($rolesDiff.Removed.Count) |

"@

# Tables
if ($tablesDiff.Added -or $tablesDiff.Removed) {
    $report += "`n## Tables`n"
    if ($tablesDiff.Added) {
        $report += "`n### Added`n"
        $tablesDiff.Added | ForEach-Object { $report += "- ``$_```n" }
    }
    if ($tablesDiff.Removed) {
        $report += "`n### Removed (Breaking Change)`n"
        $tablesDiff.Removed | ForEach-Object { $report += "- ``$_```n" }
    }
}

# Columns
if ($columnsDiff.Added -or $columnsDiff.Removed) {
    $report += "`n## Columns`n"
    if ($columnsDiff.Added) {
        $report += "`n### Added`n"
        $columnsDiff.Added | ForEach-Object { $report += "- ``$_```n" }
    }
    if ($columnsDiff.Removed) {
        $report += "`n### Removed (Breaking Change)`n"
        $columnsDiff.Removed | ForEach-Object { $report += "- ``$_```n" }
    }
}

# Measures
if ($measuresDiff.Added -or $measuresDiff.Removed) {
    $report += "`n## Measures`n"
    if ($measuresDiff.Added) {
        $report += "`n### Added`n"
        $measuresDiff.Added | ForEach-Object { $report += "- ``$_```n" }
    }
    if ($measuresDiff.Removed) {
        $report += "`n### Removed`n"
        $measuresDiff.Removed | ForEach-Object { $report += "- ``$_```n" }
    }
}

# Relationships
if ($relsDiff.Added -or $relsDiff.Removed) {
    $report += "`n## Relationships`n"
    if ($relsDiff.Added) {
        $report += "`n### Added`n"
        $relsDiff.Added | ForEach-Object { $report += "- ``$_```n" }
    }
    if ($relsDiff.Removed) {
        $report += "`n### Removed (Breaking Change)`n"
        $relsDiff.Removed | ForEach-Object { $report += "- ``$_```n" }
    }
}

# Roles
if ($rolesDiff.Added -or $rolesDiff.Removed) {
    $report += "`n## Roles`n"
    if ($rolesDiff.Added) {
        $report += "`n### Added`n"
        $rolesDiff.Added | ForEach-Object { $report += "- ``$_```n" }
    }
    if ($rolesDiff.Removed) {
        $report += "`n### Removed`n"
        $rolesDiff.Removed | ForEach-Object { $report += "- ``$_```n" }
    }
}

# Check for breaking changes
$hasBreakingChanges = ($tablesDiff.Removed.Count -gt 0) -or ($columnsDiff.Removed.Count -gt 0) -or ($relsDiff.Removed.Count -gt 0)

if ($hasBreakingChanges) {
    $report += "`n---`n`n**WARNING: Breaking changes detected. Review carefully before merging.**`n"
}

# Write report
$report | Out-File -FilePath $OutputReportPath -Encoding UTF8
Write-Host "Diff report saved to: $OutputReportPath" -ForegroundColor Green

if ($hasBreakingChanges) {
    Write-Host "WARNING: Breaking changes detected!" -ForegroundColor Yellow
}

