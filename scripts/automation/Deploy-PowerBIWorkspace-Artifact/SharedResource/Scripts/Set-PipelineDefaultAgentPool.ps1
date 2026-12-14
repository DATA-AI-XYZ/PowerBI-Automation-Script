<#
.SYNOPSIS
    Sets the default agent pool for Azure DevOps YAML pipelines via REST API.

.DESCRIPTION
    This script updates the "Default agent pool for YAML" setting for a specific pipeline
    or all pipelines in a project. This setting cannot be set in YAML and must be configured
    via the REST API or UI.

.PARAMETER CollectionUri
    Azure DevOps collection URI (e.g., https://dev.azure.com/YourOrganization).

.PARAMETER Project
    Azure DevOps project name.

.PARAMETER PipelineId
    Optional. Specific pipeline ID to update. If not provided, updates all pipelines.

.PARAMETER PoolName
    Name of the agent pool to set as default (default: "Azure Pipelines").

.PARAMETER AccessToken
    Personal Access Token (PAT) with Build (Read & Execute) permissions.
    If not provided, will attempt to use $env:SYSTEM_ACCESSTOKEN (for Azure DevOps pipelines).

.EXAMPLE
    .\Set-PipelineDefaultAgentPool.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject" -PipelineId 123 -AccessToken $token

.EXAMPLE
    .\Set-PipelineDefaultAgentPool.ps1 -CollectionUri "https://dev.azure.com/MyOrg" -Project "MyProject" -AccessToken $token
    # Updates all pipelines in the project

.NOTES
    Version: 1.0.0
    Author: Power BI Deployment Team
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$CollectionUri,

    [Parameter(Mandatory = $true)]
    [string]$Project,

    [Parameter(Mandatory = $false)]
    [int]$PipelineId,

    [Parameter(Mandatory = $false)]
    [string]$PoolName = "Azure Pipelines",

    [Parameter(Mandatory = $false)]
    [string]$AccessToken = $env:SYSTEM_ACCESSTOKEN
)

# Validate AccessToken
if (-not $AccessToken) {
    Write-Error "AccessToken is required. Either provide -AccessToken parameter or ensure SYSTEM_ACCESSTOKEN environment variable is set."
    exit 1
}

# Base64 encode the PAT for authentication
$base64AuthInfo = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(":$AccessToken"))
$headers = @{
    Authorization = "Basic $base64AuthInfo"
    "Content-Type" = "application/json"
}

# Get the queue ID for the specified pool name
function Get-QueueId {
    param([string]$PoolNameToFind)
    
    try {
        $queuesUrl = "$CollectionUri/$Project/_apis/distributedtask/queues?api-version=7.1"
        $queuesResponse = Invoke-RestMethod -Uri $queuesUrl -Method Get -Headers $headers -ErrorAction Stop
        
        $queue = $queuesResponse.value | Where-Object { $_.name -eq $PoolNameToFind } | Select-Object -First 1
        if ($queue) {
            return $queue.id
        }
        
        # Try partial match
        $queue = $queuesResponse.value | Where-Object { $_.name -like "*$PoolNameToFind*" } | Select-Object -First 1
        if ($queue) {
            Write-Host "  ℹ Using queue '$($queue.name)' (partial match)" -ForegroundColor Gray
            return $queue.id
        }
        
        return $null
    }
    catch {
        Write-Host "  ⚠ Could not query queues: $($_.Exception.Message)" -ForegroundColor Yellow
        return $null
    }
}

# Function to update a single pipeline using Build Definitions API
function Update-PipelineDefaultQueue {
    param(
        [int]$Id,
        [string]$Name
    )

    Write-Host "`nProcessing pipeline: $Name (ID: $Id)" -ForegroundColor Cyan

    try {
        # Use Build Definitions API instead of Pipelines API
        # The Build Definitions API supports updating the queue property
        $getUrl = "$CollectionUri/$Project/_apis/build/definitions/$Id`?api-version=7.1"
        $buildDef = Invoke-RestMethod -Uri $getUrl -Method Get -Headers $headers -ErrorAction Stop

        # Check if queue is already set correctly
        if ($buildDef.queue -and $buildDef.queue.pool -and $buildDef.queue.pool.name -eq $PoolName) {
            Write-Host "  ✓ Pipeline queue is already set to '$PoolName'" -ForegroundColor Green
            return $true
        }
        
        $currentPool = if ($buildDef.queue -and $buildDef.queue.pool) { $buildDef.queue.pool.name } else { "(not set)" }
        Write-Host "  Current pool: $currentPool" -ForegroundColor Gray

        # Get queue ID for the target pool
        if (-not $script:targetQueueId) {
            $script:targetQueueId = Get-QueueId -PoolNameToFind $PoolName
            if (-not $script:targetQueueId) {
                Write-Host "  ✗ Could not find queue for pool '$PoolName'" -ForegroundColor Red
                return $false
            }
            Write-Host "  Found queue ID: $($script:targetQueueId) for pool '$PoolName'" -ForegroundColor Gray
        }

        # Update the queue property
        $buildDef.queue = @{
            id = $script:targetQueueId
        }

        # Convert to JSON and update
        $bodyJson = $buildDef | ConvertTo-Json -Depth 50 -Compress
        $updateUrl = "$CollectionUri/$Project/_apis/build/definitions/$Id`?api-version=7.1"
        
        $updateResponse = Invoke-RestMethod -Uri $updateUrl -Method Put -Headers $headers -Body $bodyJson -ErrorAction Stop
        Write-Host "  ✓ Successfully updated pipeline queue to '$PoolName'" -ForegroundColor Green
        return $true
    }
    catch {
        Write-Host "  ✗ Failed to update pipeline: $($_.Exception.Message)" -ForegroundColor Red
        if ($_.ErrorDetails.Message) {
            Write-Host "    Details: $($_.ErrorDetails.Message)" -ForegroundColor Red
        }
        return $false
    }
}

# Main execution
Write-Host "Setting default agent pool for Azure DevOps pipelines" -ForegroundColor Cyan
Write-Host "Collection: $CollectionUri" -ForegroundColor Gray
Write-Host "Project: $Project" -ForegroundColor Gray
Write-Host "Pool Name: $PoolName" -ForegroundColor Gray
Write-Host ""

try {
    # Initialize queue ID cache
    $script:targetQueueId = $null
    
    if ($PipelineId) {
        # Update specific pipeline
        $pipelineUrl = "$CollectionUri/$Project/_apis/build/definitions/$PipelineId`?api-version=7.1"
        $pipeline = Invoke-RestMethod -Uri $pipelineUrl -Method Get -Headers $headers -ErrorAction Stop
        Update-PipelineDefaultQueue -Id $PipelineId -Name $pipeline.name | Out-Null
    }
    else {
        # Get all build definitions
        $pipelinesUrl = "$CollectionUri/$Project/_apis/build/definitions?api-version=7.1"
        $pipelinesResponse = Invoke-RestMethod -Uri $pipelinesUrl -Method Get -Headers $headers -ErrorAction Stop
        $pipelines = $pipelinesResponse.value

        Write-Host "Found $($pipelines.Count) pipeline(s) to process" -ForegroundColor Cyan

        $successCount = 0
        $failCount = 0

        foreach ($pipeline in $pipelines) {
            if (Update-PipelineDefaultQueue -Id $pipeline.id -Name $pipeline.name) {
                $successCount++
            }
            else {
                $failCount++
            }
        }

        Write-Host "`n" -NoNewline
        Write-Host "Summary:" -ForegroundColor Cyan
        Write-Host "  ✓ Successfully updated: $successCount" -ForegroundColor Green
        if ($failCount -gt 0) {
            Write-Host "  ✗ Failed: $failCount" -ForegroundColor Red
        }
    }

    Write-Host "`n✓ Script completed successfully!" -ForegroundColor Green
}
catch {
    Write-Host "`n✗ Script failed: $($_.Exception.Message)" -ForegroundColor Red
    if ($_.ErrorDetails.Message) {
        Write-Host "  Details: $($_.ErrorDetails.Message)" -ForegroundColor Red
    }
    exit 1
}

