# SemanticModelManager.psm1
# PowerShell module for managing Power BI semantic models from JSON configurations

#Requires -Modules @{ModuleName = 'MicrosoftPowerBIMgmt'; ModuleVersion = '1.2.0'}

<#
.SYNOPSIS
    SemanticModelManager - PowerShell module for deploying Power BI semantic models
    
.DESCRIPTION
    This module provides functions to deploy, configure, and manage Power BI semantic models
    based on JSON configuration files. Supports PBIX and BIM file formats, parameter updates,
    refresh schedules, and permission management.
    
.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
#>

$script:ModuleVersion = '1.0.0'
$script:SupportedPermissions = @('Read', 'Build', 'Reshare', 'Write')

<#
.SYNOPSIS
    Reads a semantic model configuration from JSON files
    
.PARAMETER ConfigPath
    Path to the semantic model _Metadata folder
    
.EXAMPLE
    $config = Read-SemanticModelConfig -ConfigPath ".\Contoso-Marketing\SalesModel\_Metadata"
#>
function Read-SemanticModelConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath
    )
    
    try {
        $configFile = Join-Path $ConfigPath "semantic-model-config.json"
        if (-not (Test-Path $configFile)) {
            throw "Configuration file not found: $configFile"
        }
        
        $config = Get-Content $configFile -Raw | ConvertFrom-Json
        
        # Load parameters.json
        $parametersFile = Join-Path $ConfigPath "parameters.json"
        if (Test-Path $parametersFile) {
            $config | Add-Member -MemberType NoteProperty -Name 'parametersConfig' -Value (Get-Content $parametersFile -Raw | ConvertFrom-Json)
        }
        
        # Load datasetrefresh.json
        $refreshFile = Join-Path $ConfigPath "datasetrefresh.json"
        if (Test-Path $refreshFile) {
            $config | Add-Member -MemberType NoteProperty -Name 'refreshConfig' -Value (Get-Content $refreshFile -Raw | ConvertFrom-Json)
        }
        
        Write-Verbose "Successfully loaded semantic model configuration: $($config.semanticModelName)"
        return $config
    }
    catch {
        Write-Error "Failed to read semantic model configuration: $_"
        throw
    }
}

<#
.SYNOPSIS
    Reads environment-specific permissions from JSON file
    
.PARAMETER ConfigPath
    Path to the semantic model _Metadata folder
    
.PARAMETER Environment
    Target environment (Sandbox, Dev, Test, Prod)
    
.EXAMPLE
    $permissions = Read-SemanticModelPermissions -ConfigPath ".\Contoso-Marketing\SalesModel\_Metadata" -Environment "Prod"
#>
function Read-SemanticModelPermissions {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment
    )
    
    try {
        $permissionsFile = Join-Path $ConfigPath "$Environment-permissions.json"
        if (-not (Test-Path $permissionsFile)) {
            Write-Warning "Permissions file not found: $permissionsFile"
            return $null
        }
        
        $permissions = Get-Content $permissionsFile -Raw | ConvertFrom-Json
        return $permissions
    }
    catch {
        Write-Error "Failed to read permissions configuration: $_"
        throw
    }
}

<#
.SYNOPSIS
    Gets the target workspace name for deployment
    
.PARAMETER Config
    Semantic model configuration object
    
.PARAMETER Environment
    Target environment
    
.EXAMPLE
    $workspaceName = Get-TargetWorkspaceName -Config $config -Environment "Prod"
#>
function Get-TargetWorkspaceName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment
    )
    
    $baseWorkspaceName = $Config.workspacePrefix
    
    switch ($Environment) {
        'Prod' { return $baseWorkspaceName }
        'Sandbox' { return "$baseWorkspaceName [Sandbox]" }
        'Dev' { return "$baseWorkspaceName [Dev]" }
        'Test' { return "$baseWorkspaceName [Test]" }
    }
}

<#
.SYNOPSIS
    Detects the semantic model file format (PBIX or BIM)
    
.PARAMETER SourcePath
    Path to the Source folder containing the model file
    
.EXAMPLE
    $fileInfo = Get-SemanticModelFile -SourcePath ".\Contoso-Marketing\SalesModel\Source"
#>
function Get-SemanticModelFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePath
    )
    
    try {
        # Look for PBIX file first
        $pbixFile = Get-ChildItem -Path $SourcePath -Filter "*.pbix" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($pbixFile) {
            return @{
                FilePath = $pbixFile.FullName
                FileName = $pbixFile.Name
                Format   = 'PBIX'
            }
        }
        
        # Look for BIM file
        $bimFile = Get-ChildItem -Path $SourcePath -Filter "*.bim" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($bimFile) {
            return @{
                FilePath = $bimFile.FullName
                FileName = $bimFile.Name
                Format   = 'BIM'
            }
        }
        
        throw "No semantic model file (.pbix or .bim) found in: $SourcePath"
    }
    catch {
        Write-Error "Failed to detect semantic model file: $_"
        throw
    }
}

<#
.SYNOPSIS
    Publishes a PBIX file to a Power BI workspace
    
.PARAMETER FilePath
    Path to the PBIX file
    
.PARAMETER WorkspaceName
    Target workspace name
    
.PARAMETER ConflictAction
    Action when dataset already exists (CreateOrOverwrite, Abort)
    
.EXAMPLE
    $report = Publish-PBIXFile -FilePath ".\Model.pbix" -WorkspaceName "Contoso-Marketing" -ConflictAction "CreateOrOverwrite"
#>
function Publish-PBIXFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath,
        
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceName,
        
        [Parameter(Mandatory = $false)]
        [ValidateSet('CreateOrOverwrite', 'Abort')]
        [string]$ConflictAction = 'CreateOrOverwrite'
    )
    
    try {
        Write-Host "Publishing PBIX file to workspace: $WorkspaceName" -ForegroundColor Cyan
        
        # Get workspace
        $workspace = Get-PowerBIWorkspace -Name $WorkspaceName
        if (-not $workspace) {
            throw "Workspace not found: $WorkspaceName"
        }
        
        # Publish report
        $report = New-PowerBIReport -Path $FilePath -WorkspaceId $workspace.Id -ConflictAction $ConflictAction
        
        Write-Host "Successfully published report: $($report.Name)" -ForegroundColor Green
        return $report
    }
    catch {
        Write-Error "Failed to publish PBIX file: $_"
        throw
    }
}

<#
.SYNOPSIS
    Gets a dataset by name from a workspace
    
.PARAMETER WorkspaceName
    Target workspace name
    
.PARAMETER DatasetName
    Name of the dataset
    
.EXAMPLE
    $dataset = Get-DatasetByName -WorkspaceName "Contoso-Marketing" -DatasetName "SalesModel"
#>
function Get-DatasetByName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceName,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetName
    )
    
    try {
        $workspace = Get-PowerBIWorkspace -Name $WorkspaceName
        if (-not $workspace) {
            throw "Workspace not found: $WorkspaceName"
        }
        
        $datasets = Get-PowerBIDataset -WorkspaceId $workspace.Id
        $dataset = $datasets | Where-Object { $_.Name -eq $DatasetName }
        
        return $dataset
    }
    catch {
        Write-Error "Failed to get dataset: $_"
        throw
    }
}

<#
.SYNOPSIS
    Reads environment-specific gateway configuration from JSON file
    
.PARAMETER ConfigPath
    Path to the semantic model _Metadata folder
    
.PARAMETER Environment
    Target environment (Sandbox, Dev, Test, Prod)
    
.EXAMPLE
    $gateway = Read-GatewayConfig -ConfigPath ".\Contoso-Marketing\SalesModel\_Metadata" -Environment "Prod"
#>
function Read-GatewayConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment
    )
    
    try {
        $gatewayFile = Join-Path $ConfigPath "$Environment-gateway.json"
        if (-not (Test-Path $gatewayFile)) {
            Write-Warning "Gateway file not found: $gatewayFile"
            return $null
        }
        
        $gateway = Get-Content $gatewayFile -Raw | ConvertFrom-Json
        return $gateway
    }
    catch {
        Write-Error "Failed to read gateway configuration: $_"
        throw
    }
}

<#
.SYNOPSIS
    Binds a dataset to a gateway datasource
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.PARAMETER GatewayConfig
    Gateway configuration object from Read-GatewayConfig
    
.EXAMPLE
    Set-DatasetGatewayBinding -WorkspaceId $wsId -DatasetId $dsId -GatewayConfig $config
#>
function Set-DatasetGatewayBinding {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,
        
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$GatewayConfig
    )
    
    try {
        Write-Host "Binding dataset to gateway: $($GatewayConfig.gatewayName)" -ForegroundColor Cyan
        
        # Skip if placeholder values
        if ($GatewayConfig.gatewayId -eq "00000000-0000-0000-0000-000000000000") {
            Write-Warning "Gateway ID is placeholder. Skipping gateway binding."
            return
        }
        
        # Get datasources for the dataset
        $datasourcesUri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/datasources"
        $datasources = Invoke-PowerBIRestMethod -Url $datasourcesUri -Method GET | ConvertFrom-Json
        
        foreach ($binding in $GatewayConfig.datasourceBindings) {
            # Skip placeholder datasources
            if ($binding.datasourceId -eq "00000000-0000-0000-0000-000000000000") {
                Write-Warning "Datasource ID is placeholder for '$($binding.datasourceName)'. Skipping."
                continue
            }
            
            Write-Host "  Binding datasource: $($binding.datasourceName)" -ForegroundColor Yellow
            
            $body = @{
                gatewayObjectId   = $GatewayConfig.gatewayId
                datasourceObjectIds = @($binding.datasourceId)
            } | ConvertTo-Json -Depth 10
            
            $bindUri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/Default.BindToGateway"
            Invoke-PowerBIRestMethod -Url $bindUri -Method POST -Body $body | Out-Null
            
            Write-Host "  ✓ Bound to gateway datasource" -ForegroundColor Green
        }
        
        Write-Host "Gateway binding completed" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to bind dataset to gateway: $_"
        throw
    }
}

<#
.SYNOPSIS
    Updates dataset parameters
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.PARAMETER Parameters
    Array of parameter objects with name and value properties
    
.EXAMPLE
    Update-DatasetParameters -WorkspaceId $wsId -DatasetId $dsId -Parameters $params
#>
function Update-DatasetParameters {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,
        
        [Parameter(Mandatory = $true)]
        [array]$Parameters
    )
    
    try {
        Write-Host "Updating dataset parameters..." -ForegroundColor Cyan
        
        $updateDetails = @{
            updateDetails = @()
        }
        
        foreach ($param in $Parameters) {
            $updateDetails.updateDetails += @{
                name     = $param.name
                newValue = $param.value
            }
        }
        
        $body = $updateDetails | ConvertTo-Json -Depth 10
        $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/Default.UpdateParameters"
        
        Invoke-PowerBIRestMethod -Url $uri -Method POST -Body $body | Out-Null
        
        Write-Host "Successfully updated $($Parameters.Count) parameter(s)" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to update dataset parameters: $_"
        throw
    }
}

<#
.SYNOPSIS
    Sets the refresh schedule for a dataset
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.PARAMETER RefreshConfig
    Refresh configuration object
    
.EXAMPLE
    Set-DatasetRefreshSchedule -WorkspaceId $wsId -DatasetId $dsId -RefreshConfig $config
#>
function Set-DatasetRefreshSchedule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,
        
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$RefreshConfig
    )
    
    try {
        Write-Host "Setting dataset refresh schedule..." -ForegroundColor Cyan
        
        $body = $RefreshConfig.jsonBody | ConvertTo-Json -Depth 10
        $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/refreshSchedule"
        
        Invoke-PowerBIRestMethod -Url $uri -Method PATCH -Body $body | Out-Null
        
        Write-Host "Successfully configured refresh schedule" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to set refresh schedule: $_"
        throw
    }
}

<#
.SYNOPSIS
    Enables or disables the refresh schedule for a dataset
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.PARAMETER Enabled
    Whether to enable the refresh schedule
    
.EXAMPLE
    Set-DatasetRefreshEnabled -WorkspaceId $wsId -DatasetId $dsId -Enabled $true
#>
function Set-DatasetRefreshEnabled {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,
        
        [Parameter(Mandatory = $true)]
        [bool]$Enabled
    )
    
    try {
        Write-Host "Setting refresh schedule enabled: $Enabled" -ForegroundColor Cyan
        
        $body = @{
            value = @{
                enabled = $Enabled
            }
        } | ConvertTo-Json -Depth 10
        
        $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/refreshSchedule"
        
        Invoke-PowerBIRestMethod -Url $uri -Method PATCH -Body $body | Out-Null
        
        Write-Host "Refresh schedule enabled: $Enabled" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to set refresh enabled state: $_"
        throw
    }
}

<#
.SYNOPSIS
    Adds permissions to a dataset
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.PARAMETER Permissions
    Array of permission objects
    
.EXAMPLE
    Add-DatasetPermissions -WorkspaceId $wsId -DatasetId $dsId -Permissions $perms
#>
function Add-DatasetPermissions {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId,
        
        [Parameter(Mandatory = $true)]
        [array]$Permissions
    )
    
    foreach ($perm in $Permissions) {
        try {
            if ($perm.principal -eq "user@example.com") {
                Write-Warning "Skipping placeholder permission for user@example.com"
                continue
            }
            
            Write-Host "Adding permission for $($perm.principal): $($perm.permission)" -ForegroundColor Cyan
            
            # Map permission to API access right
            $accessRight = switch ($perm.permission) {
                'Read' { 'Read' }
                'Build' { 'ReadExplore' }
                'Reshare' { 'ReadReshare' }
                'Write' { 'ReadWrite' }
                default { 'Read' }
            }
            
            $body = @{
                identifier       = $perm.principal
                principalType    = $perm.type
                datasetUserAccessRight = $accessRight
            } | ConvertTo-Json -Compress
            
            $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/users"
            Invoke-PowerBIRestMethod -Url $uri -Method POST -Body $body | Out-Null
            
            Write-Host "Successfully added permission for $($perm.principal)" -ForegroundColor Green
        }
        catch {
            Write-Warning "Failed to add permission for $($perm.principal): $_"
        }
    }
}

<#
.SYNOPSIS
    Triggers a dataset refresh
    
.PARAMETER WorkspaceId
    Workspace ID
    
.PARAMETER DatasetId
    Dataset ID
    
.EXAMPLE
    Start-DatasetRefresh -WorkspaceId $wsId -DatasetId $dsId
#>
function Start-DatasetRefresh {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$DatasetId
    )
    
    try {
        Write-Host "Triggering dataset refresh..." -ForegroundColor Cyan
        
        $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId/refreshes"
        Invoke-PowerBIRestMethod -Url $uri -Method POST | Out-Null
        
        Write-Host "Dataset refresh triggered successfully" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to trigger dataset refresh: $_"
        throw
    }
}

<#
.SYNOPSIS
    Deploys a semantic model to a Power BI workspace
    
.PARAMETER SemanticModelPath
    Path to the semantic model folder
    
.PARAMETER Environment
    Target environment
    
.PARAMETER TriggerRefresh
    Whether to trigger a refresh after deployment
    
.PARAMETER SkipPermissions
    Skip permission assignment
    
.EXAMPLE
    Deploy-SemanticModel -SemanticModelPath ".\Contoso-Marketing\SalesModel" -Environment "Prod"
#>
function Deploy-SemanticModel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SemanticModelPath,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment,
        
        [Parameter(Mandatory = $false)]
        [switch]$TriggerRefresh,
        
        [Parameter(Mandatory = $false)]
        [switch]$SkipPermissions
    )
    
    try {
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host "Deploying Semantic Model to $Environment" -ForegroundColor Cyan
        Write-Host "========================================" -ForegroundColor Cyan
        
        $metadataPath = Join-Path $SemanticModelPath "_Metadata"
        $sourcePath = Join-Path $SemanticModelPath "Source"
        
        # Read configuration
        $config = Read-SemanticModelConfig -ConfigPath $metadataPath
        Write-Host "Semantic Model: $($config.semanticModelName)" -ForegroundColor Yellow
        
        # Get target workspace
        $workspaceName = Get-TargetWorkspaceName -Config $config -Environment $Environment
        Write-Host "Target Workspace: $workspaceName" -ForegroundColor Yellow
        
        # Get workspace
        $workspace = Get-PowerBIWorkspace -Name $workspaceName
        if (-not $workspace) {
            throw "Workspace not found: $workspaceName. Please deploy the workspace first."
        }
        
        # Detect and deploy semantic model file
        $modelFile = Get-SemanticModelFile -SourcePath $sourcePath
        Write-Host "Model File: $($modelFile.FileName) ($($modelFile.Format))" -ForegroundColor Yellow
        
        if ($modelFile.Format -eq 'PBIX') {
            $report = Publish-PBIXFile -FilePath $modelFile.FilePath -WorkspaceName $workspaceName
            
            # Get the dataset associated with the report
            $dataset = Get-DatasetByName -WorkspaceName $workspaceName -DatasetName $config.semanticModelName
            if (-not $dataset) {
                # Try with report name
                $dataset = Get-DatasetByName -WorkspaceName $workspaceName -DatasetName $report.Name
            }
        }
        else {
            # BIM deployment via XMLA endpoint (requires Premium capacity)
            throw "BIM deployment via XMLA endpoint is not yet implemented. Please use PBIX format."
        }
        
        if (-not $dataset) {
            throw "Dataset not found after deployment"
        }
        
        Write-Host "Dataset ID: $($dataset.Id)" -ForegroundColor Green
        
        # Bind to gateway (environment-specific)
        $gatewayConfig = Read-GatewayConfig -ConfigPath $metadataPath -Environment $Environment
        if ($gatewayConfig) {
            Set-DatasetGatewayBinding -WorkspaceId $workspace.Id -DatasetId $dataset.Id -GatewayConfig $gatewayConfig
        }
        
        # Update parameters if configured
        if ($config.parametersConfig -and $config.parametersConfig.parameters.Count -gt 0) {
            Update-DatasetParameters -WorkspaceId $workspace.Id -DatasetId $dataset.Id -Parameters $config.parametersConfig.parameters
        }
        
        # Configure refresh schedule if configured
        if ($config.refreshConfig) {
            Set-DatasetRefreshSchedule -WorkspaceId $workspace.Id -DatasetId $dataset.Id -RefreshConfig $config.refreshConfig
        }
        
        # Enable/disable refresh schedule
        if ($config.settings -and $null -ne $config.settings.enableRefresh) {
            $enabled = $config.settings.enableRefresh
            Set-DatasetRefreshEnabled -WorkspaceId $workspace.Id -DatasetId $dataset.Id -Enabled $enabled
        }
        
        # Add permissions if not skipped
        if (-not $SkipPermissions) {
            $permissions = Read-SemanticModelPermissions -ConfigPath $metadataPath -Environment $Environment
            if ($permissions -and $permissions.permissions.Count -gt 0) {
                Add-DatasetPermissions -WorkspaceId $workspace.Id -DatasetId $dataset.Id -Permissions $permissions.permissions
            }
        }
        
        # Trigger refresh if requested
        if ($TriggerRefresh) {
            Start-DatasetRefresh -WorkspaceId $workspace.Id -DatasetId $dataset.Id
        }
        
        Write-Host ""
        Write-Host "========================================" -ForegroundColor Green
        Write-Host "Semantic Model Deployed Successfully!" -ForegroundColor Green
        Write-Host "========================================" -ForegroundColor Green
        
        return @{
            SemanticModelName = $config.semanticModelName
            WorkspaceName     = $workspaceName
            WorkspaceId       = $workspace.Id
            DatasetId         = $dataset.Id
            Environment       = $Environment
        }
    }
    catch {
        Write-Error "Failed to deploy semantic model: $_"
        throw
    }
}

# Export module members
Export-ModuleMember -Function @(
    'Read-SemanticModelConfig',
    'Read-SemanticModelPermissions',
    'Read-GatewayConfig',
    'Get-TargetWorkspaceName',
    'Get-SemanticModelFile',
    'Publish-PBIXFile',
    'Get-DatasetByName',
    'Set-DatasetGatewayBinding',
    'Update-DatasetParameters',
    'Set-DatasetRefreshSchedule',
    'Set-DatasetRefreshEnabled',
    'Add-DatasetPermissions',
    'Start-DatasetRefresh',
    'Deploy-SemanticModel'
)

