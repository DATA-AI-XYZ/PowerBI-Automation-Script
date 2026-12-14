<#
.SYNOPSIS
    Exports Power BI workspaces to Excel and generates migration files for CI/CD deployment system.

.DESCRIPTION
    This script connects to Power BI service, retrieves all accessible workspaces, exports them to Excel,
    and automatically generates workspace configuration JSON files, member JSON files, and Azure pipeline
    YAML files for migrating existing workspaces to the CI/CD deployment system.

.PARAMETER OutputPath
    Optional. Custom output path for the Excel export file. Defaults to script directory.

.PARAMETER WorkspaceFilter
    Optional. Filter workspaces by name pattern (supports wildcards).

.PARAMETER SkipExisting
    Optional. Skip workspaces that already have configuration files.

.PARAMETER BackupExisting
    Optional. Backup existing files before overwriting.

.PARAMETER WhatIf
    Optional. Preview actions without executing.

.PARAMETER TenantId
    Optional. Azure AD Tenant ID for Service Principal authentication.

.PARAMETER ClientId
    Optional. Service Principal Application (Client) ID.

.PARAMETER ClientSecret
    Optional. Service Principal Client Secret (SecureString).

.EXAMPLE
    .\Export-PowerBIWorkspacesForMigration.ps1
    Exports all workspaces using interactive login.

.EXAMPLE
    .\Export-PowerBIWorkspacesForMigration.ps1 -WorkspaceFilter "BI-*" -BackupExisting
    Exports only workspaces matching "BI-*" pattern and backs up existing files.

.EXAMPLE
    .\Export-PowerBIWorkspacesForMigration.ps1 -WhatIf
    Preview what would be generated without actually creating files.

.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
    Requires: MicrosoftPowerBIMgmt PowerShell module (v1.2.0+)
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $false)]
    [string]$OutputPath,

    [Parameter(Mandatory = $false)]
    [string]$WorkspaceFilter,

    [Parameter(Mandatory = $false)]
    [switch]$SkipExisting,

    [Parameter(Mandatory = $false)]
    [switch]$BackupExisting,

    [Parameter(Mandatory = $false)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$ClientId,

    [Parameter(Mandatory = $false)]
    [SecureString]$ClientSecret
)

$ErrorActionPreference = 'Stop'

# Script root directory
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
# BI_Platform_Project root (parent of Scripts)
$projectRoot = Split-Path -Parent $scriptRoot
# Template paths
$pipelineTemplatePath = Join-Path $projectRoot "SharedResource/PipelineTemplates/workspace-pipeline-template.yml"

# Default output path
if (-not $OutputPath) {
    $OutputPath = $scriptRoot
}

# Ensure output path exists
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

#region Helper Functions

function Test-PowerBIModule {
    <#
    .SYNOPSIS
        Checks if MicrosoftPowerBIMgmt module is installed.
    #>
    $module = Get-Module -ListAvailable -Name MicrosoftPowerBIMgmt
    if (-not $module) {
        Write-Error "MicrosoftPowerBIMgmt module is not installed. Please install it using: Install-Module -Name MicrosoftPowerBIMgmt -Scope CurrentUser"
        return $false
    }
    $requiredVersion = [version]"1.2.0"
    $installedVersion = [version]$module.Version
    if ($installedVersion -lt $requiredVersion) {
        Write-Warning "MicrosoftPowerBIMgmt module version $($module.Version) is installed, but version $requiredVersion or higher is recommended."
    }
    return $true
}

function Connect-PowerBIService {
    <#
    .SYNOPSIS
        Connects to Power BI service using the shared Connect-PowerBIWithServicePrincipal script or interactive authentication.
    #>
    param(
        [string]$TenantId,
        [string]$ClientId,
        [SecureString]$ClientSecret
    )

    try {
        Write-Host "Connecting to Power BI Service..." -ForegroundColor Cyan

        if ($TenantId -and $ClientId -and $ClientSecret) {
            # Service Principal authentication using shared script
            Write-Host "Using Service Principal authentication..." -ForegroundColor Cyan
            
            # Determine the path to the shared authentication script
            $scriptLocation = Split-Path -Parent $MyInvocation.PSCommandPath
            $potentialPaths = @(
                (Join-Path $scriptLocation "Connect-PowerBIWithServicePrincipal.ps1"),
                (Join-Path (Split-Path $scriptLocation -Parent) "SharedResource\Scripts\Connect-PowerBIWithServicePrincipal.ps1"),
                (Join-Path $scriptLocation "..\Connect-PowerBIWithServicePrincipal.ps1")
            )
            
            $authScriptPath = $potentialPaths | Where-Object { Test-Path $_ } | Select-Object -First 1
            
            if (-not $authScriptPath) {
                throw "Shared authentication script not found. Expected at one of: $($potentialPaths -join ', ')"
            }

            Write-Host "Using shared authentication script: $authScriptPath" -ForegroundColor Cyan
            & $authScriptPath -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
            
            if ($LASTEXITCODE -ne 0 -and $null -ne $LASTEXITCODE) {
                throw "Authentication failed with exit code: $LASTEXITCODE"
            }
            
            return $true
        }
        else {
            # Interactive authentication (fallback for local development only)
            Write-Host "Using interactive authentication (Service Principal credentials not provided)..." -ForegroundColor Yellow
            Write-Warning "Interactive authentication is only suitable for local development. For automation, provide Service Principal credentials."
            
            Connect-PowerBIServiceAccount
            
            # Verify connection
            $workspaces = Get-PowerBIWorkspace -ErrorAction SilentlyContinue
            if ($null -ne $workspaces) {
                Write-Host "Successfully connected to Power BI Service!" -ForegroundColor Green
                Write-Host "Found $($workspaces.Count) accessible workspace(s)" -ForegroundColor Green
                return $true
            }
            else {
                Write-Warning "Connected but unable to retrieve workspaces. Verify permissions."
                return $false
            }
        }
    }
    catch {
        Write-Error "Failed to connect to Power BI Service: $_"
        throw
    }
}

function Get-WorkspaceBaseName {
    <#
    .SYNOPSIS
        Extracts base workspace name and detects environment from workspace name.
    #>
    param(
        [string]$WorkspaceName
    )

    $baseName = $WorkspaceName
    $environment = "Prod"

    # Check for environment suffixes
    if ($WorkspaceName -match '\[Dev\]$') {
        $baseName = $WorkspaceName -replace ' \[Dev\]$', ''
        $environment = "Dev"
    }
    elseif ($WorkspaceName -match '\[Test\]$') {
        $baseName = $WorkspaceName -replace ' \[Test\]$', ''
        $environment = "Test"
    }
    elseif ($WorkspaceName -match '\[Sandbox\]$') {
        $baseName = $WorkspaceName -replace ' \[Sandbox\]$', ''
        $environment = "Sandbox"
    }

    return @{
        BaseName = $baseName
        Environment = $environment
    }
}

function Get-PowerBIWorkspaceMembers {
    <#
    .SYNOPSIS
        Retrieves members and their roles for a Power BI workspace.
    #>
    param(
        [string]$WorkspaceId
    )

    try {
        $access = Get-PowerBIWorkspaceAccess -Scope Organization -Id $WorkspaceId -ErrorAction SilentlyContinue
        if ($null -eq $access) {
            return @()
        }

        $members = @()
        foreach ($item in $access) {
            if ($item.PrincipalType -eq "User" -or $item.PrincipalType -eq "Group") {
                $role = $item.AccessRight
                # Map Power BI roles to standard roles
                switch ($role) {
                    "Admin" { $mappedRole = "Admin" }
                    "Member" { $mappedRole = "Member" }
                    "Contributor" { $mappedRole = "Contributor" }
                    "Viewer" { $mappedRole = "Viewer" }
                    default { $mappedRole = $role }
                }

                $members += @{
                    Name = $item.Identifier
                    Role = $mappedRole
                    PrincipalType = $item.PrincipalType
                }
            }
        }

        return $members
    }
    catch {
        Write-Warning "Failed to retrieve members for workspace $WorkspaceId : $_"
        return @()
    }
}

function Export-ToExcel {
    <#
    .SYNOPSIS
        Exports workspace and member data to Excel file.
    #>
    param(
        [array]$Workspaces,
        [array]$Members,
        [string]$OutputPath
    )

    $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $excelPath = Join-Path $OutputPath "PowerBI-Workspaces-Export-$timestamp.xlsx"

    try {
        # Try using ImportExcel module first
        if (Get-Module -ListAvailable -Name ImportExcel) {
            Write-Host "Using ImportExcel module for Excel export..." -ForegroundColor Cyan

            $Workspaces | Export-Excel -Path $excelPath -WorksheetName "Workspaces" -AutoSize -FreezeTopRow -BoldTopRow
            $Members | Export-Excel -Path $excelPath -WorksheetName "Members" -AutoSize -FreezeTopRow -BoldTopRow

            Write-Host "Excel file exported: $excelPath" -ForegroundColor Green
            return $excelPath
        }
        # Fallback to CSV if ImportExcel is not available
        else {
            Write-Warning "ImportExcel module not found. Exporting to CSV files instead."
            $csvWorkspacesPath = Join-Path $OutputPath "PowerBI-Workspaces-Export-$timestamp-Workspaces.csv"
            $csvMembersPath = Join-Path $OutputPath "PowerBI-Workspaces-Export-$timestamp-Members.csv"

            $Workspaces | Export-Csv -Path $csvWorkspacesPath -NoTypeInformation -Encoding UTF8
            $Members | Export-Csv -Path $csvMembersPath -NoTypeInformation -Encoding UTF8

            Write-Host "CSV files exported:" -ForegroundColor Green
            Write-Host "  Workspaces: $csvWorkspacesPath" -ForegroundColor Green
            Write-Host "  Members: $csvMembersPath" -ForegroundColor Green
            return @($csvWorkspacesPath, $csvMembersPath)
        }
    }
    catch {
        Write-Error "Failed to export to Excel/CSV: $_"
        throw
    }
}

function Test-ValidJson {
    <#
    .SYNOPSIS
        Validates JSON string before writing to file.
    #>
    param(
        [string]$JsonString
    )

    try {
        $null = $JsonString | ConvertFrom-Json
        return $true
    }
    catch {
        Write-Warning "Invalid JSON structure: $_"
        return $false
    }
}

function New-WorkspaceConfigJson {
    <#
    .SYNOPSIS
        Generates workspace-config.json file.
    #>
    param(
        [string]$WorkspaceFolderPath,
        [hashtable]$WorkspaceData,
        [hashtable]$Environments,
        [hashtable]$CapacityMapping
    )

    $configPath = Join-Path $WorkspaceFolderPath "workspace-config.json"

    try {
        # Build naming convention format
        $namingFormat = @{}
        $baseName = $WorkspaceData.BaseName

        foreach ($env in @("Sandbox", "Dev", "Test", "Prod")) {
            if ($Environments.ContainsKey($env)) {
                if ($env -eq "Prod") {
                    $namingFormat[$env] = $baseName
                }
                else {
                    $namingFormat[$env] = "$baseName [$env]"
                }
            }
        }

        # Build capacity configuration
        $capacityConfig = @{
            environmentMapping = @{}
            prod = @{}
            nonProd = @{}
        }

        foreach ($env in $Environments.Keys) {
            $capacityType = if ($env -eq "Prod") { "prod" } else { "nonProd" }
            $capacityConfig.environmentMapping[$env] = $capacityType

            if ($CapacityMapping.ContainsKey($capacityType)) {
                if (-not $capacityConfig[$capacityType].ContainsKey("premiumCapacityId")) {
                    $capacityConfig[$capacityType]["premiumCapacityId"] = $CapacityMapping[$capacityType]
                }
            }
        }

        # Create configuration object
        $configObject = @{
            namingConvention = @{
                format = $namingFormat
            }
            workspaceName = $baseName
            type = $WorkspaceData.Type
            description = $WorkspaceData.Description
            displayName = $WorkspaceData.DisplayName
            environments = $Environments.Keys | Sort-Object
            capacity = $capacityConfig
        }

        # Convert to JSON
        $config = $configObject | ConvertTo-Json -Depth 10

        # Validate JSON before writing
        if (-not (Test-ValidJson -JsonString $config)) {
            throw "Generated invalid JSON for workspace-config.json"
        }

        # Write to file
        if ($PSCmdlet.ShouldProcess("Config file at $configPath", "Create")) {
            $config | Out-File -FilePath $configPath -Encoding UTF8 -Force
            Write-Host "  ✓ Created workspace-config.json" -ForegroundColor Green
        }

        return $configPath
    }
    catch {
        Write-Error "Failed to create workspace-config.json for $baseName : $_"
        return $null
    }
}

function New-EnvironmentMembersJson {
    <#
    .SYNOPSIS
        Generates environment-specific member JSON files.
    #>
    param(
        [string]$WorkspaceFolderPath,
        [string]$Environment,
        [array]$Members
    )

    $memberPath = Join-Path $WorkspaceFolderPath "$Environment-members.json"

    try {
        $roleDefinitions = @{
            _comment = "Power BI Workspace Role Hierarchy and Permissions"
            hierarchy = "Admin > Member > Contributor > Viewer"
            roles = @{
                Admin = "Full control - Can manage workspace settings, members, and all content"
                Member = "Content management + sharing - Can edit, publish, and share content"
                Contributor = "Content editing - Can publish and update reports/datasets"
                Viewer = "Read-only - Can view reports and dashboards only"
            }
        }

        $memberObjects = @()
        foreach ($member in $Members) {
            if ($member.Name) {
                $memberObjects += @{
                    name = $member.Name
                    roles = $member.Role
                }
            }
        }

        $memberConfigObject = @{
            _roleDefinitions = $roleDefinitions
            environment = $Environment
            members = $memberObjects
        }

        $memberConfig = $memberConfigObject | ConvertTo-Json -Depth 10

        # Validate JSON before writing
        if (-not (Test-ValidJson -JsonString $memberConfig)) {
            throw "Generated invalid JSON for $Environment-members.json"
        }

        if ($PSCmdlet.ShouldProcess("Member file at $memberPath", "Create")) {
            $memberConfig | Out-File -FilePath $memberPath -Encoding UTF8 -Force
            Write-Host "  ✓ Created $Environment-members.json ($($memberObjects.Count) member(s))" -ForegroundColor Green
        }

        return $memberPath
    }
    catch {
        Write-Error "Failed to create $Environment-members.json : $_"
        return $null
    }
}

function New-PipelineYaml {
    <#
    .SYNOPSIS
        Generates Azure pipeline YAML file from template.
    #>
    param(
        [string]$WorkspaceFolderPath,
        [string]$BaseName,
        [string]$TemplatePath
    )

    try {
        $pipelineDir = Join-Path $WorkspaceFolderPath "pipelines"
        if (-not (Test-Path $pipelineDir)) {
            New-Item -ItemType Directory -Path $pipelineDir -Force | Out-Null
        }

        $pipelinePath = Join-Path $pipelineDir "azure-pipelines.yml"

        if (-not (Test-Path $TemplatePath)) {
            Write-Warning "Pipeline template not found at $TemplatePath. Skipping pipeline generation."
            return $null
        }

        # Read template
        $templateContent = Get-Content $TemplatePath -Raw -ErrorAction Stop

        # Sanitize base name for folder paths (remove special characters)
        $folderName = $BaseName -replace '[<>:"/\\|?*]', '-'

        # Replace placeholders
        $pipelineContent = $templateContent `
            -replace '\{WorkspaceName\}', $BaseName `
            -replace '\{WorkspaceFolderName\}', $folderName `
            -replace '\{ConfigFileName\}', 'workspace-config.json'

        if ($PSCmdlet.ShouldProcess("Pipeline file at $pipelinePath", "Create")) {
            $pipelineContent | Out-File -FilePath $pipelinePath -Encoding UTF8 -Force
            Write-Host "  ✓ Created azure-pipelines.yml" -ForegroundColor Green
        }

        return $pipelinePath
    }
    catch {
        Write-Error "Failed to create azure-pipelines.yml for $BaseName : $_"
        return $null
    }
}

function Backup-ExistingFiles {
    <#
    .SYNOPSIS
        Backs up existing files before overwriting.
    #>
    param(
        [string]$WorkspaceFolderPath
    )

    $backupDir = Join-Path $WorkspaceFolderPath "_backup"
    $timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $timestampedBackupDir = Join-Path $backupDir $timestamp

    if (-not (Test-Path $timestampedBackupDir)) {
        New-Item -ItemType Directory -Path $timestampedBackupDir -Force | Out-Null
    }

    $filesToBackup = @(
        "workspace-config.json",
        "Sandbox-members.json",
        "Dev-members.json",
        "Test-members.json",
        "Prod-members.json",
        "pipelines/azure-pipelines.yml"
    )

    foreach ($file in $filesToBackup) {
        $sourcePath = Join-Path $WorkspaceFolderPath $file
        if (Test-Path $sourcePath) {
            $destPath = Join-Path $timestampedBackupDir $file
            $destDir = Split-Path $destPath -Parent
            if (-not (Test-Path $destDir)) {
                New-Item -ItemType Directory -Path $destDir -Force | Out-Null
            }
            Copy-Item -Path $sourcePath -Destination $destPath -Force
            Write-Host "  ✓ Backed up $file" -ForegroundColor Yellow
        }
    }

    Write-Host "  Backup created at: $timestampedBackupDir" -ForegroundColor Yellow
}

#endregion

#region Main Script

# Check prerequisites
Write-Host "Checking prerequisites..." -ForegroundColor Cyan
if (-not (Test-PowerBIModule)) {
    exit 1
}

# Connect to Power BI
if (-not (Connect-PowerBIService -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret)) {
    exit 1
}

# Retrieve all workspaces
Write-Host "`nRetrieving Power BI workspaces..." -ForegroundColor Cyan
try {
    $allWorkspaces = Get-PowerBIWorkspace -Scope Organization -All
    Write-Host "Retrieved $($allWorkspaces.Count) workspace(s)" -ForegroundColor Green
}
catch {
    Write-Error "Failed to retrieve workspaces: $_"
    exit 1
}

# Apply filter if specified
if ($WorkspaceFilter) {
    $allWorkspaces = $allWorkspaces | Where-Object { $_.Name -like $WorkspaceFilter }
    Write-Host "Filtered to $($allWorkspaces.Count) workspace(s) matching '$WorkspaceFilter'" -ForegroundColor Green
}

if ($allWorkspaces.Count -eq 0) {
    Write-Warning "No workspaces found to export."
    exit 0
}

# Process workspaces
Write-Host "`nProcessing workspaces..." -ForegroundColor Cyan
$workspaceData = @()
$memberData = @()
$workspaceGroups = @{}

foreach ($workspace in $allWorkspaces) {
    Write-Host "Processing: $($workspace.Name)" -ForegroundColor Cyan

    # Skip deleted workspaces
    if ($workspace.State -eq "Deleted") {
        Write-Host "  ⚠ Skipping deleted workspace" -ForegroundColor Yellow
        continue
    }

    # Extract base name and environment
    $nameInfo = Get-WorkspaceBaseName -WorkspaceName $workspace.Name
    $baseName = $nameInfo.BaseName
    $environment = $nameInfo.Environment

    # Group workspaces by base name
    if (-not $workspaceGroups.ContainsKey($baseName)) {
        $workspaceGroups[$baseName] = @{
            BaseName = $baseName
            Workspaces = @()
            AllMembers = @{}
            Type = "combined"  # Default, can be overridden
            Description = ""
            DisplayName = $baseName
        }
    }

    # Add workspace to group
    $workspaceGroups[$baseName].Workspaces += @{
        Id = $workspace.Id
        Name = $workspace.Name
        Environment = $environment
        CapacityId = $workspace.CapacityId
        State = $workspace.State
        IsReadOnly = $workspace.IsReadOnly
        Type = $workspace.Type
        Description = if ($workspace.Description) { $workspace.Description } else { "" }
    }

    # Update group metadata from production workspace if available
    if ($environment -eq "Prod") {
        $workspaceGroups[$baseName].Description = if ($workspace.Description) { $workspace.Description } else { "" }
        $workspaceGroups[$baseName].DisplayName = if ($workspace.Name) { $workspace.Name } else { $baseName }
    }

    # Collect workspace data for Excel
    $workspaceData += [PSCustomObject]@{
        WorkspaceID = $workspace.Id
        BaseName = $baseName
        Name = $workspace.Name
        Description = if ($workspace.Description) { $workspace.Description } else { "" }
        Type = $workspace.Type
        State = $workspace.State
        CapacityID = if ($workspace.CapacityId) { $workspace.CapacityId } else { "" }
        DisplayName = if ($workspace.Name) { $workspace.Name } else { $baseName }
        Environment = $environment
        IsReadOnly = $workspace.IsReadOnly
    }

    # Retrieve members
    Write-Host "  Retrieving members..." -ForegroundColor Gray
    try {
        $members = Get-PowerBIWorkspaceMembers -WorkspaceId $workspace.Id

        # Store members by environment
        if (-not $workspaceGroups[$baseName].AllMembers.ContainsKey($environment)) {
            $workspaceGroups[$baseName].AllMembers[$environment] = @()
        }
        $workspaceGroups[$baseName].AllMembers[$environment] = $members

        # Collect member data for Excel
        foreach ($member in $members) {
            if ($member.Name) {
                $memberData += [PSCustomObject]@{
                    BaseName = $baseName
                    Environment = $environment
                    MemberEmail = $member.Name
                    Role = $member.Role
                    PrincipalType = $member.PrincipalType
                }
            }
        }

        Write-Host "  ✓ Processed ($($members.Count) member(s))" -ForegroundColor Green
    }
    catch {
        Write-Warning "  Failed to retrieve members for workspace $($workspace.Name): $_"
        # Continue processing even if members can't be retrieved
        if (-not $workspaceGroups[$baseName].AllMembers.ContainsKey($environment)) {
            $workspaceGroups[$baseName].AllMembers[$environment] = @()
        }
    }
}

# Export to Excel
Write-Host "`nExporting to Excel..." -ForegroundColor Cyan
$exportPath = Export-ToExcel -Workspaces $workspaceData -Members $memberData -OutputPath $OutputPath

# Generate files for each workspace group
Write-Host "`nGenerating configuration files..." -ForegroundColor Cyan

foreach ($baseName in $workspaceGroups.Keys) {
    $group = $workspaceGroups[$baseName]
    Write-Host "`nProcessing workspace group: $baseName" -ForegroundColor Cyan

    # Determine workspace folder name (sanitize for file system)
    $folderName = $baseName -replace '[<>:"/\\|?*]', '-'
    $workspaceFolderPath = Join-Path $projectRoot "BI_Platform_Project\$folderName\_Metadata"

    # Check if workspace already exists
    if (Test-Path $workspaceFolderPath) {
        if ($SkipExisting) {
            Write-Host "  ⚠ Skipping existing workspace (SkipExisting specified)" -ForegroundColor Yellow
            continue
        }

        if ($BackupExisting) {
            Write-Host "  Creating backup..." -ForegroundColor Yellow
            Backup-ExistingFiles -WorkspaceFolderPath $workspaceFolderPath
        }
        else {
            $confirmation = Read-Host "  Workspace folder already exists. Overwrite? (Y/N)"
            if ($confirmation -ne "Y" -and $confirmation -ne "y") {
                Write-Host "  ⚠ Skipping workspace" -ForegroundColor Yellow
                continue
            }
        }
    }

    # Create folder structure
    if (-not (Test-Path $workspaceFolderPath)) {
        New-Item -ItemType Directory -Path $workspaceFolderPath -Force | Out-Null
        Write-Host "  ✓ Created folder structure" -ForegroundColor Green
    }

    # Build capacity mapping
    $capacityMapping = @{}
    foreach ($ws in $group.Workspaces) {
        if ($ws.CapacityId) {
            $capacityType = if ($ws.Environment -eq "Prod") { "prod" } else { "nonProd" }
            if (-not $capacityMapping.ContainsKey($capacityType)) {
                $capacityMapping[$capacityType] = $ws.CapacityId
            }
        }
    }

    # Determine workspace type (use most common type or default to "combined")
    $workspaceTypes = $group.Workspaces | ForEach-Object { $_.Type }
    $mostCommonType = $workspaceTypes | Group-Object | Sort-Object Count -Descending | Select-Object -First 1
    if ($mostCommonType) {
        $typeMapping = @{
            "Workspace" = "combined"
            "PersonalGroup" = "report"
            "Group" = "dataset"
        }
        $group.Type = if ($typeMapping.ContainsKey($mostCommonType.Name)) {
            $typeMapping[$mostCommonType.Name]
        } else {
            "combined"
        }
    }

    # Build environments hashtable (all environments from workspaces, not just those with members)
    $allEnvironmentsHash = @{}
    foreach ($ws in $group.Workspaces) {
        if (-not $allEnvironmentsHash.ContainsKey($ws.Environment)) {
            $allEnvironmentsHash[$ws.Environment] = $true
        }
    }

    # Generate workspace-config.json
    Write-Host "  Generating workspace-config.json..." -ForegroundColor Gray
    $configResult = New-WorkspaceConfigJson `
        -WorkspaceFolderPath $workspaceFolderPath `
        -WorkspaceData $group `
        -Environments $allEnvironmentsHash `
        -CapacityMapping $capacityMapping

    if (-not $configResult) {
        Write-Warning "  Failed to generate workspace-config.json. Skipping remaining files for this workspace."
        continue
    }

    # Generate member JSON files for each environment
    # Get all environments from workspaces (not just those with members)
    $allEnvironments = $group.Workspaces | ForEach-Object { $_.Environment } | Select-Object -Unique | Sort-Object
    
    foreach ($env in $allEnvironments) {
        Write-Host "  Generating $env-members.json..." -ForegroundColor Gray
        $members = if ($group.AllMembers.ContainsKey($env)) { $group.AllMembers[$env] } else { @() }
        
        $memberResult = New-EnvironmentMembersJson `
            -WorkspaceFolderPath $workspaceFolderPath `
            -Environment $env `
            -Members $members

        if (-not $memberResult) {
            Write-Warning "  Failed to generate $env-members.json"
        }
    }

    # Generate pipeline YAML
    Write-Host "  Generating azure-pipelines.yml..." -ForegroundColor Gray
    $pipelineResult = New-PipelineYaml `
        -WorkspaceFolderPath $workspaceFolderPath `
        -BaseName $baseName `
        -TemplatePath $pipelineTemplatePath

    if (-not $pipelineResult) {
        Write-Warning "  Failed to generate azure-pipelines.yml"
    }

    Write-Host "  ✓ Completed workspace group: $baseName" -ForegroundColor Green
}

Write-Host "`n✓ Migration script completed successfully!" -ForegroundColor Green
Write-Host "  Excel export: $exportPath" -ForegroundColor Green
Write-Host "  Workspace folders created in: $projectRoot\BI_Platform_Project\" -ForegroundColor Green

#endregion

