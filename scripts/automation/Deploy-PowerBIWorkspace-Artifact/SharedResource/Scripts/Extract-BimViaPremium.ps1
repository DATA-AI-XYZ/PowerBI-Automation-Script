<#
.SYNOPSIS
    Extracts BIM file from PBIX using Power BI Premium workspace and XMLA endpoint.
    This method works on Microsoft-hosted agents without requiring Power BI Desktop.

.DESCRIPTION
    This script uploads a PBIX file to a Power BI Premium workspace, extracts the model
    via XMLA endpoint using Tabular Editor, then cleans up the temporary dataset.
    
    This method bypasses the Power BI Desktop requirement by using the Power BI Service
    to host the model temporarily, then connecting via XMLA to extract it.

.PARAMETER PbixPath
    Path to the PBIX file to extract.

.PARAMETER OutputPath
    Path where the BIM file will be saved.

.PARAMETER TenantId
    Azure AD Tenant ID.

.PARAMETER ClientId
    Service Principal Client ID (Application ID).

.PARAMETER ClientSecret
    Service Principal Client Secret.

.PARAMETER WorkspaceId
    Power BI Premium Workspace ID (GUID). If not provided, a Build workspace will be created.

.PARAMETER WorkspaceName
    Name for the Build workspace if creating one. Defaults to "CI-CD-Build-Workspace".

.PARAMETER PremiumCapacityId
    Premium Capacity ID to assign to the workspace. Required if creating workspace.

.PARAMETER DatasetName
    Optional name for the temporary dataset. Defaults to a timestamped name.

.EXAMPLE
    .\Extract-BimViaPremium.ps1 `
        -PbixPath ".\Report.pbix" `
        -OutputPath ".\ModelSrc" `
        -TenantId "your-tenant-id" `
        -ClientId "your-client-id" `
        -ClientSecret "your-secret" `
        -WorkspaceId "your-workspace-id"

.NOTES
    Author: D8A AI XYZ LTD
    Requires: Power BI Premium capacity, Service Principal with workspace access
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PbixPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [string]$ClientSecret,

    [Parameter(Mandatory = $false)]
    [string]$WorkspaceId,

    [Parameter(Mandatory = $false)]
    [string]$WorkspaceName = "CI-CD-Build-Workspace",

    [Parameter(Mandatory = $false)]
    [string]$PremiumCapacityId,

    [Parameter(Mandatory = $false)]
    [string]$DatasetName
)

$ErrorActionPreference = 'Stop'

#region Helper Functions

function Get-PowerBIAccessToken {
    <#
    .SYNOPSIS
        Authenticates to Power BI using Service Principal and returns access token.
    #>
    param(
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret
    )

    $tokenUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
    
    $body = @{
        grant_type    = "client_credentials"
        client_id     = $ClientId
        client_secret = $ClientSecret
        scope         = "https://analysis.windows.net/powerbi/api/.default"
    }

    try {
        Write-Host "Authenticating to Power BI Service..." -ForegroundColor Cyan
        $response = Invoke-RestMethod -Uri $tokenUrl -Method Post -Body $body -ContentType "application/x-www-form-urlencoded"
        Write-Host "[OK] Authentication successful" -ForegroundColor Green
        return $response.access_token
    } catch {
        Write-Host "[ERROR] Authentication failed: $($_.Exception.Message)" -ForegroundColor Red
        throw "Failed to authenticate to Power BI: $($_.Exception.Message)"
    }
}

function Import-PbixToWorkspace {
    <#
    .SYNOPSIS
        Uploads a PBIX file to a Power BI Premium workspace.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceId,
        [string]$PbixPath,
        [string]$DatasetName
    )

    $importUrl = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/imports"
    
    # Generate unique dataset name if not provided
    if (-not $DatasetName) {
        $timestamp = Get-Date -Format "yyyyMMddHHmmss"
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($PbixPath)
        $DatasetName = "$baseName-Temp-$timestamp"
    }

    # Read PBIX file as bytes
    $pbixBytes = [System.IO.File]::ReadAllBytes($PbixPath)
    $pbixBase64 = [Convert]::ToBase64String($pbixBytes)

    $headers = @{
        "Authorization" = "Bearer $AccessToken"
    }

    $body = @{
        nameConflict = "CreateOrOverwrite"
        datasetDisplayName = $DatasetName
        file = @{
            name = [System.IO.Path]::GetFileName($PbixPath)
            data = $pbixBase64
        }
    } | ConvertTo-Json -Depth 10

    try {
        Write-Host "Uploading PBIX to Power BI workspace..." -ForegroundColor Cyan
        Write-Host "Dataset name: $DatasetName" -ForegroundColor Gray
        
        $response = Invoke-RestMethod -Uri $importUrl -Method Post -Headers $headers -Body $body -ContentType "application/json"
        
        $importId = $response.id
        Write-Host "[OK] Upload initiated. Import ID: $importId" -ForegroundColor Green
        
        # Poll for import completion
        $statusUrl = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/imports/$importId"
        $maxWaitTime = 300 # 5 minutes
        $elapsed = 0
        $interval = 5 # Check every 5 seconds
        
        while ($elapsed -lt $maxWaitTime) {
            Start-Sleep -Seconds $interval
            $elapsed += $interval
            
            $statusResponse = Invoke-RestMethod -Uri $statusUrl -Method Get -Headers $headers
            $status = $statusResponse.importState
            
            Write-Host "Import status: $status (waited $elapsed seconds)" -ForegroundColor Gray
            
            if ($status -eq "Succeeded") {
                Write-Host "[OK] Import completed successfully" -ForegroundColor Green
                return @{
                    ImportId = $importId
                    DatasetId = $statusResponse.datasets[0].id
                    DatasetName = $DatasetName
                }
            } elseif ($status -eq "Failed") {
                $errorMsg = if ($statusResponse.error) { $statusResponse.error.message } else { "Unknown error" }
                throw "Import failed: $errorMsg"
            }
        }
        
        throw "Import timed out after $maxWaitTime seconds"
    } catch {
        Write-Host "[ERROR] Failed to import PBIX: $($_.Exception.Message)" -ForegroundColor Red
        throw
    }
}

function Get-WorkspaceName {
    <#
    .SYNOPSIS
        Gets the workspace name from workspace ID.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceId
    )

    $workspaceUrl = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId"
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
    }

    try {
        $workspace = Invoke-RestMethod -Uri $workspaceUrl -Method Get -Headers $headers
        return $workspace.name
    } catch {
        Write-Host "[WARNING] Could not get workspace name, using ID: $($_.Exception.Message)" -ForegroundColor Yellow
        return $WorkspaceId
    }
}

function Get-WorkspaceById {
    <#
    .SYNOPSIS
        Gets workspace details by ID.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceId
    )

    $workspaceUrl = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId"
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
    }

    try {
        $workspace = Invoke-RestMethod -Uri $workspaceUrl -Method Get -Headers $headers
        return $workspace
    } catch {
        if ($_.Exception.Response.StatusCode -eq 404) {
            return $null
        }
        throw
    }
}

function Find-WorkspaceByName {
    <#
    .SYNOPSIS
        Finds a workspace by name.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceName
    )

    $workspacesUrl = "https://api.powerbi.com/v1.0/myorg/groups"
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
    }

    try {
        $response = Invoke-RestMethod -Uri $workspacesUrl -Method Get -Headers $headers
        $workspace = $response.value | Where-Object { $_.name -eq $WorkspaceName } | Select-Object -First 1
        return $workspace
    } catch {
        Write-Host "[WARNING] Could not search for workspace: $($_.Exception.Message)" -ForegroundColor Yellow
        return $null
    }
}

function New-BuildWorkspace {
    <#
    .SYNOPSIS
        Creates a new Power BI workspace for CI/CD builds.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceName,
        [string]$PremiumCapacityId,
        [string]$ServicePrincipalClientId
    )

    $createUrl = "https://api.powerbi.com/v1.0/myorg/groups"
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type" = "application/json"
    }

    $body = @{
        name = $WorkspaceName
    } | ConvertTo-Json

    try {
        Write-Host "Creating Build workspace: $WorkspaceName..." -ForegroundColor Cyan
        
        $workspace = Invoke-RestMethod -Uri $createUrl -Method Post -Headers $headers -Body $body
        Write-Host "[OK] Workspace created: $($workspace.id)" -ForegroundColor Green

        # Assign to Premium capacity if provided
        if ($PremiumCapacityId) {
            Write-Host "Assigning workspace to Premium capacity..." -ForegroundColor Cyan
            $assignUrl = "https://api.powerbi.com/v1.0/myorg/groups/$($workspace.id)/AssignToCapacity"
            $assignBody = @{
                capacityId = $PremiumCapacityId
            } | ConvertTo-Json

            try {
                Invoke-RestMethod -Uri $assignUrl -Method Post -Headers $headers -Body $assignBody | Out-Null
                Write-Host "[OK] Workspace assigned to Premium capacity" -ForegroundColor Green
            } catch {
                Write-Host "[WARNING] Failed to assign Premium capacity: $($_.Exception.Message)" -ForegroundColor Yellow
                Write-Host "You may need to assign it manually or ensure the Service Principal has capacity admin rights" -ForegroundColor Yellow
            }
        } else {
            Write-Host "[WARNING] No Premium Capacity ID provided. Workspace will use shared capacity." -ForegroundColor Yellow
            Write-Host "XMLA endpoint requires Premium capacity. Please assign manually if needed." -ForegroundColor Yellow
        }

        # Grant Service Principal access
        if ($ServicePrincipalClientId) {
            Write-Host "Granting Service Principal access to workspace..." -ForegroundColor Cyan
            $spAccessUrl = "https://api.powerbi.com/v1.0/myorg/groups/$($workspace.id)/users"
            $spAccessBody = @{
                identifier = $ServicePrincipalClientId
                principalType = "App"
                groupUserAccessRight = "Member"
            } | ConvertTo-Json

            try {
                Invoke-RestMethod -Uri $spAccessUrl -Method Post -Headers $headers -Body $spAccessBody | Out-Null
                Write-Host "[OK] Service Principal granted Member access" -ForegroundColor Green
            } catch {
                Write-Host "[WARNING] Failed to grant Service Principal access: $($_.Exception.Message)" -ForegroundColor Yellow
                Write-Host "You may need to grant access manually in Power BI Service" -ForegroundColor Yellow
            }
        } else {
            Write-Host "[WARNING] Service Principal Client ID not provided. Skipping access grant." -ForegroundColor Yellow
            Write-Host "You will need to grant the Service Principal access manually in Power BI Service" -ForegroundColor Yellow
        }

        return $workspace
    } catch {
        Write-Host "[ERROR] Failed to create workspace: $($_.Exception.Message)" -ForegroundColor Red
        throw
    }
}

function Remove-TemporaryDataset {
    <#
    .SYNOPSIS
        Deletes the temporary dataset from the workspace.
    #>
    param(
        [string]$AccessToken,
        [string]$WorkspaceId,
        [string]$DatasetId
    )

    $deleteUrl = "https://api.powerbi.com/v1.0/myorg/groups/$WorkspaceId/datasets/$DatasetId"
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
    }

    try {
        Write-Host "Cleaning up temporary dataset..." -ForegroundColor Cyan
        Invoke-RestMethod -Uri $deleteUrl -Method Delete -Headers $headers
        Write-Host "[OK] Temporary dataset deleted" -ForegroundColor Green
    } catch {
        Write-Host "[WARNING] Failed to delete temporary dataset: $($_.Exception.Message)" -ForegroundColor Yellow
        # Don't throw - cleanup failure shouldn't fail the whole operation
    }
}

#endregion

#region Main Script

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Extracting BIM via Power BI Premium" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Validate inputs
if (-not (Test-Path $PbixPath)) {
    throw "PBIX file not found: $PbixPath"
}

# Ensure output directory exists
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

$bimOutputPath = Join-Path $OutputPath "model.bim"

try {
    # Step 1: Authenticate
    $accessToken = Get-PowerBIAccessToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret

    # Step 1.5: Ensure workspace exists (create if needed)
    $actualWorkspaceId = $WorkspaceId
    if (-not $actualWorkspaceId) {
        Write-Host "No workspace ID provided. Checking for existing Build workspace..." -ForegroundColor Cyan
        
        # Try to find existing workspace by name
        $existingWorkspace = Find-WorkspaceByName -AccessToken $accessToken -WorkspaceName $WorkspaceName
        
        if ($existingWorkspace) {
            $actualWorkspaceId = $existingWorkspace.id
            Write-Host "[OK] Found existing workspace: $WorkspaceName (ID: $actualWorkspaceId)" -ForegroundColor Green
        } else {
            Write-Host "Build workspace not found. Creating new workspace..." -ForegroundColor Cyan
            $newWorkspace = New-BuildWorkspace -AccessToken $accessToken -WorkspaceName $WorkspaceName -PremiumCapacityId $PremiumCapacityId -ServicePrincipalClientId $ClientId
            $actualWorkspaceId = $newWorkspace.id
            Write-Host "[OK] Created Build workspace: $WorkspaceName (ID: $actualWorkspaceId)" -ForegroundColor Green
        }
    } else {
        # Verify workspace exists
        $workspace = Get-WorkspaceById -AccessToken $accessToken -WorkspaceId $actualWorkspaceId
        if (-not $workspace) {
            throw "Workspace with ID $actualWorkspaceId not found. Please verify the workspace exists or leave WorkspaceId empty to create one."
        }
        Write-Host "[OK] Using workspace: $($workspace.name) (ID: $actualWorkspaceId)" -ForegroundColor Green
    }

    # Step 2: Upload PBIX to workspace
    $importResult = Import-PbixToWorkspace -AccessToken $accessToken -WorkspaceId $actualWorkspaceId -PbixPath $PbixPath -DatasetName $DatasetName

    # Step 3: Get workspace name for XMLA connection
    $workspaceName = Get-WorkspaceName -AccessToken $accessToken -WorkspaceId $actualWorkspaceId

    # Step 4: Find Tabular Editor
    Write-Host ""
    Write-Host "Locating Tabular Editor..." -ForegroundColor Cyan
    
    $scriptPath = $PSScriptRoot
    if (-not $scriptPath) {
        $scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
    }

    $toolListPaths = @(
        (Join-Path $scriptPath "..\ToolList"),
        (Join-Path $env:BUILD_SOURCESDIRECTORY "BI_Platform_Project\SharedResource\ToolList")
    ) | Where-Object { $_ -and (Test-Path $_) }

    $tabularEditorExe = $null
    foreach ($toolListPath in $toolListPaths) {
        $teExe = Get-ChildItem -Path $toolListPath -Filter "TabularEditor*.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($teExe) {
            $tabularEditorExe = $teExe.FullName
            break
        }
    }

    if (-not $tabularEditorExe) {
        throw "Tabular Editor not found. Please add TabularEditor.Portable.zip to the ToolList folder."
    }

    Write-Host "[OK] Found Tabular Editor: $tabularEditorExe" -ForegroundColor Green

    # Step 5: Extract BIM via XMLA
    Write-Host ""
    Write-Host "Extracting BIM via XMLA endpoint..." -ForegroundColor Cyan
    
    # Construct XMLA connection string
    # Format: powerbi://api.powerbi.com/v1.0/myorg/{WorkspaceName};initial catalog={DatasetName}
    $connectionString = "powerbi://api.powerbi.com/v1.0/myorg/$workspaceName`;initial catalog=$($importResult.DatasetName)"
    
    Write-Host "Connection string: powerbi://api.powerbi.com/v1.0/myorg/$workspaceName" -ForegroundColor Gray
    Write-Host "Dataset: $($importResult.DatasetName)" -ForegroundColor Gray

    # Tabular Editor command: TabularEditor.exe "{ConnectionString}" "{DatasetName}" -B "{OutputPath}"
    $teArgs = @(
        "`"$connectionString`"",
        "`"$($importResult.DatasetName)`"",
        "-B",
        "`"$bimOutputPath`""
    )

    Write-Host "Running: $tabularEditorExe $($teArgs -join ' ')" -ForegroundColor Gray
    
    & $tabularEditorExe $teArgs 2>&1 | ForEach-Object {
        Write-Host $_ -ForegroundColor Gray
    }

    if ($LASTEXITCODE -ne 0) {
        throw "Tabular Editor extraction failed with exit code $LASTEXITCODE"
    }

    if (-not (Test-Path $bimOutputPath)) {
        throw "BIM file was not created at: $bimOutputPath"
    }

    Write-Host "[OK] BIM file extracted successfully: $bimOutputPath" -ForegroundColor Green

    # Step 6: Cleanup
    Write-Host ""
    Remove-TemporaryDataset -AccessToken $accessToken -WorkspaceId $actualWorkspaceId -DatasetId $importResult.DatasetId

    Write-Host ""
    Write-Host "[OK] Extraction completed successfully" -ForegroundColor Green
    Write-Host "BIM file: $bimOutputPath" -ForegroundColor Gray

} catch {
    Write-Host ""
    Write-Host "[ERROR] Extraction failed: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

#endregion

