# WorkspaceManager.psm1
# PowerShell module for managing Power BI workspaces from JSON configurations

#Requires -Modules @{ModuleName = 'MicrosoftPowerBIMgmt'; ModuleVersion = '1.2.0'}

<#
.SYNOPSIS
    WorkspaceManager - PowerShell module for managing Power BI workspaces
    
.DESCRIPTION
    This module provides functions to create, update, and manage Power BI workspaces
    based on JSON configuration files. Supports multiple environments with separate
    capacity configurations and naming conventions.
    
    Workspace configurations are stored in each workspace's _Metadata folder:
    - {WorkspaceFolder}/_Metadata/workspace-config.json (main configuration)
    - {WorkspaceFolder}/_Metadata/{Environment}-members.json (environment-specific members)
    
.NOTES
    Author: Power BI Deployment Team
    Version: 1.0.0
#>

# Module variables
$script:ModuleVersion = '1.0.0'
$script:SupportedEnvironments = @('Sandbox', 'Dev', 'Test', 'Prod')
$script:SupportedMemberTypes = @('Admin', 'Member', 'Contributor', 'Viewer')

<#
.SYNOPSIS
    Reads a workspace configuration from a JSON file
    
.DESCRIPTION
    Reads and validates a workspace configuration JSON file
    
.PARAMETER ConfigPath
    Path to the workspace configuration JSON file
    
.EXAMPLE
    $config = Read-WorkspaceConfig -ConfigPath ".\BI-WorkspaceTemplate\_Metadata\workspace-config.json"
#>
function Read-WorkspaceConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath
    )
    
    try {
        if (-not (Test-Path $ConfigPath)) {
            throw "Configuration file not found: $ConfigPath"
        }
        
        $config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
        
        # Validate required fields (members is optional if using environment-specific files)
        $requiredFields = @('workspaceName', 'environments', 'capacity', 'namingConvention')
        foreach ($field in $requiredFields) {
            if (-not $config.PSObject.Properties.Name -contains $field) {
                throw "Required field '$field' is missing in configuration file"
            }
        }
        
        # Initialize members array if not present
        if (-not $config.PSObject.Properties.Name -contains 'members') {
            $config | Add-Member -MemberType NoteProperty -Name 'members' -Value @()
        }
        
        Write-Verbose "Successfully loaded workspace configuration: $($config.workspaceName)"
        return $config
    }
    catch {
        Write-Error "Failed to read workspace configuration: $_"
        throw
    }
}

<#
.SYNOPSIS
    Gets the workspace name for a specific environment
    
.DESCRIPTION
    Returns the formatted workspace name based on the naming convention for the specified environment
    
.PARAMETER Config
    Workspace configuration object
    
.PARAMETER Environment
    Target environment (Sandbox, Dev, Test, Prod)
    
.EXAMPLE
    $workspaceName = Get-WorkspaceName -Config $config -Environment "Prod"
#>
function Get-WorkspaceName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment
    )
    
    if ($Config.namingConvention.format.PSObject.Properties.Name -contains $Environment) {
        return $Config.namingConvention.format.$Environment
    }
    else {
        throw "Naming convention not defined for environment: $Environment"
    }
}

<#
.SYNOPSIS
    Gets the Premium capacity ID for a specific environment
    
.DESCRIPTION
    Returns the Premium capacity ID based on the environment mapping (prod or nonProd)
    
.PARAMETER Config
    Workspace configuration object
    
.PARAMETER Environment
    Target environment (Sandbox, Dev, Test, Prod)
    
.EXAMPLE
    $capacityId = Get-WorkspaceCapacity -Config $config -Environment "Prod"
#>
function Get-WorkspaceCapacity {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,
        
        [Parameter(Mandatory = $true)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment
    )
    
    $capacityType = $Config.capacity.environmentMapping.$Environment
    
    if ($capacityType -eq 'prod') {
        return $Config.capacity.prod.premiumCapacityId
    }
    elseif ($capacityType -eq 'nonProd') {
        return $Config.capacity.nonProd.premiumCapacityId
    }
    else {
        throw "Invalid capacity mapping for environment: $Environment"
    }
}

<#
.SYNOPSIS
    Gets or creates a Power BI workspace
    
.DESCRIPTION
    Retrieves an existing workspace or creates a new one if it doesn't exist
    
.PARAMETER WorkspaceName
    Name of the workspace
    
.PARAMETER Description
    Description of the workspace
    
.EXAMPLE
    $workspace = Get-OrCreateWorkspace -WorkspaceName "BI Dataset" -Description "Dataset workspace"
#>
function Get-OrCreateWorkspace {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceName,
        
        [Parameter(Mandatory = $false)]
        [string]$Description = ""
    )
    
    try {
        # Try to get existing workspace
        $workspace = Get-PowerBIWorkspace -Name $WorkspaceName -ErrorAction SilentlyContinue
        
        if ($workspace) {
            Write-Verbose "Workspace already exists: $WorkspaceName"
            return $workspace
        }
        
        # Create new workspace
        Write-Verbose "Creating new workspace: $WorkspaceName"
        $workspace = New-PowerBIWorkspace -Name $WorkspaceName
        
        if ($Description) {
            # Update description if provided
            $body = @{
                description = $Description
            } | ConvertTo-Json -Compress
            
            $uri = "https://api.powerbi.com/v1.0/myorg/groups/$($workspace.Id)"
            Invoke-PowerBIRestMethod -Url $uri -Method PATCH -Body $body | Out-Null
        }
        
        Write-Verbose "Successfully created workspace: $WorkspaceName (ID: $($workspace.Id))"
        return $workspace
    }
    catch {
        Write-Error "Failed to get or create workspace '$WorkspaceName': $_"
        throw
    }
}

<#
.SYNOPSIS
    Assigns Premium capacity to a workspace
    
.DESCRIPTION
    Assigns the specified Premium capacity ID to a workspace
    
.PARAMETER WorkspaceId
    ID of the workspace
    
.PARAMETER CapacityId
    Premium capacity ID to assign
    
.EXAMPLE
    Set-WorkspaceCapacity -WorkspaceId $workspace.Id -CapacityId "00000000-0000-0000-0000-000000000000"
#>
function Set-WorkspaceCapacity {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [string]$CapacityId
    )
    
    try {
        if ($CapacityId -eq "PROD-CAPACITY-ID-HERE" -or $CapacityId -eq "NON-PROD-CAPACITY-ID-HERE") {
            Write-Warning "Capacity ID not configured. Skipping capacity assignment."
            return
        }
        
        $body = @{
            capacityId = $CapacityId
        } | ConvertTo-Json -Compress
        
        $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/AssignToCapacity"
        Invoke-PowerBIRestMethod -Url $uri -Method POST -Body $body | Out-Null
        
        Write-Verbose "Successfully assigned capacity $CapacityId to workspace $WorkspaceId"
    }
    catch {
        Write-Error "Failed to assign capacity to workspace: $_"
        throw
    }
}

<#
.SYNOPSIS
    Adds members to a workspace
    
.DESCRIPTION
    Adds users or groups as members to a Power BI workspace with specified roles
    
.PARAMETER WorkspaceId
    ID of the workspace
    
.PARAMETER Members
    Array of member objects with 'name' and 'roles' properties
    
.EXAMPLE
    $members = @(@{name="User1"; roles="Admin"})
    Add-WorkspaceMembers -WorkspaceId $workspace.Id -Members $members
#>
function Add-WorkspaceMembers {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkspaceId,
        
        [Parameter(Mandatory = $true)]
        [array]$Members
    )
    
    foreach ($member in $Members) {
        try {
            if (-not $member.name -or -not $member.roles) {
                Write-Warning "Member object missing required fields (name or roles). Skipping."
                continue
            }
            
            if ($member.roles -notin $script:SupportedMemberTypes) {
                Write-Warning "Invalid member role '$($member.roles)' for member '$($member.name)'. Skipping."
                continue
            }
            
            # Check if member is a group (by checking if it's a GUID or email)
            $isGroup = $false
            if ($member.id) {
                $isGroup = $true
            }
            
            $body = @{
                emailAddress = $member.name
                groupUserAccessRight = $member.roles
            } | ConvertTo-Json -Compress
            
            $uri = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/users"
            Invoke-PowerBIRestMethod -Url $uri -Method POST -Body $body | Out-Null
            
            Write-Verbose "Successfully added member '$($member.name)' as '$($member.roles)' to workspace"
        }
        catch {
            Write-Warning "Failed to add member '$($member.name)': $_"
            # Continue with other members even if one fails
        }
    }
}

<#
.SYNOPSIS
    Creates workspaces for all configured environments
    
.DESCRIPTION
    Reads a workspace configuration and creates workspaces for all specified environments
    
.PARAMETER ConfigPath
    Path to the workspace configuration JSON file
    
.PARAMETER Environment
    Optional: Specific environment to deploy (if not specified, deploys to all environments)
    
.PARAMETER SkipCapacityAssignment
    Skip Premium capacity assignment
    
.EXAMPLE
    New-WorkspacesFromConfig -ConfigPath ".\BI-WorkspaceTemplate\_Metadata\workspace-config.json"
    
.EXAMPLE
    New-WorkspacesFromConfig -ConfigPath ".\BI-WorkspaceTemplate\_Metadata\workspace-config.json" -Environment "Prod"
#>
function New-WorkspacesFromConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath,
        
        [Parameter(Mandatory = $false)]
        [ValidateSet('Sandbox', 'Dev', 'Test', 'Prod')]
        [string]$Environment = "",
        
        [Parameter(Mandatory = $false)]
        [switch]$SkipCapacityAssignment
    )
    
    try {
        # Read configuration
        $config = Read-WorkspaceConfig -ConfigPath $ConfigPath
        
        # Determine which environments to process
        $environmentsToProcess = if ($Environment) {
            @($Environment)
        }
        else {
            $config.environments
        }
        
        Write-Host "Creating workspaces for: $($environmentsToProcess -join ', ')" -ForegroundColor Green
        
        foreach ($env in $environmentsToProcess) {
            Write-Host "`nProcessing environment: $env" -ForegroundColor Cyan
            
            # Get workspace name for this environment
            $workspaceName = Get-WorkspaceName -Config $config -Environment $env
            
            # Get or create workspace
            $workspace = Get-OrCreateWorkspace -WorkspaceName $workspaceName -Description $config.description
            
            # Assign capacity if not skipped
            if (-not $SkipCapacityAssignment) {
                $capacityId = Get-WorkspaceCapacity -Config $config -Environment $env
                Set-WorkspaceCapacity -WorkspaceId $workspace.Id -CapacityId $capacityId
            }
            
            # Add members - try to load from environment-specific file first
            $membersToAdd = $null
            $configDir = Split-Path -Parent $ConfigPath
            $memberFile = Join-Path $configDir "$env-members.json"
            
            if (Test-Path $memberFile) {
                Write-Host "Loading members from environment-specific file: $memberFile" -ForegroundColor Yellow
                try {
                    $memberConfig = Get-Content $memberFile -Raw | ConvertFrom-Json
                    if ($memberConfig.members -and $memberConfig.members.Count -gt 0) {
                        $membersToAdd = $memberConfig.members
                    }
                }
                catch {
                    Write-Warning "Failed to load members from $memberFile : $_"
                }
            }
            
            # Fallback to config members if no environment-specific file
            if ($null -eq $membersToAdd -and $config.members -and $config.members.Count -gt 0) {
                $membersToAdd = $config.members
            }
            
            # Add members if we have any
            if ($membersToAdd -and $membersToAdd.Count -gt 0) {
                Add-WorkspaceMembers -WorkspaceId $workspace.Id -Members $membersToAdd
            }
            else {
                Write-Host "No members to add for environment: $env" -ForegroundColor Yellow
            }
            
            Write-Host "Successfully configured workspace: $workspaceName (ID: $($workspace.Id))" -ForegroundColor Green
        }
        
        Write-Host "`nWorkspace creation completed successfully!" -ForegroundColor Green
    }
    catch {
        Write-Error "Failed to create workspaces from configuration: $_"
        throw
    }
}

<#
.SYNOPSIS
    Lists all workspaces created from a configuration
    
.DESCRIPTION
    Reads a workspace configuration and lists all workspaces that should exist for the configured environments
    
.PARAMETER ConfigPath
    Path to the workspace configuration JSON file
    
.EXAMPLE
    Get-WorkspacesFromConfig -ConfigPath ".\BI-WorkspaceTemplate\_Metadata\workspace-config.json"
#>
function Get-WorkspacesFromConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath
    )
    
    try {
        $config = Read-WorkspaceConfig -ConfigPath $ConfigPath
        
        $results = @()
        
        foreach ($env in $config.environments) {
            $workspaceName = Get-WorkspaceName -Config $config -Environment $env
            $workspace = Get-PowerBIWorkspace -Name $workspaceName -ErrorAction SilentlyContinue
            
            $result = [PSCustomObject]@{
                Environment = $env
                WorkspaceName = $workspaceName
                Exists = $null -ne $workspace
                WorkspaceId = if ($workspace) { $workspace.Id } else { "Not found" }
                CapacityId = if ($workspace) { $workspace.CapacityId } else { "N/A" }
            }
            
            $results += $result
        }
        
        return $results
    }
    catch {
        Write-Error "Failed to get workspaces from configuration: $_"
        throw
    }
}

# Export module members
Export-ModuleMember -Function @(
    'Read-WorkspaceConfig',
    'Get-WorkspaceName',
    'Get-WorkspaceCapacity',
    'Get-OrCreateWorkspace',
    'Set-WorkspaceCapacity',
    'Add-WorkspaceMembers',
    'New-WorkspacesFromConfig',
    'Get-WorkspacesFromConfig'
)

