<#
.SYNOPSIS
    Converts a Snowflake semantic view (YAML) into a Power BI semantic model and deploys it to a workspace.

.DESCRIPTION
    Two steps:
      1. Runs the Semantic View Converter command line on the YAML (or SQL) export of the view. It writes a PBIP
         <View>.SemanticModel folder in TMDL to -OutputFolder.
      2. Runs Deploy-TmdlSemanticModel.ps1 on that folder, with the same mode, workspace, parameters and
         credentials.

    Export the view in Snowflake first and save the result as a .yaml file:
        SELECT SYSTEM$READ_YAML_FROM_SEMANTIC_VIEW('<db>.<schema>.<view>');

    -Mode dry-run still converts (that only writes local files), then checks the model and writes it as TMSL
    for review without signing in.

.PARAMETER YamlPath
    The view's YAML export (.yaml or .yml). A GET_DDL export (.sql) also works.

.PARAMETER WorkspaceName
    Target workspace name.

.PARAMETER SemanticModelName
    Name of the semantic model in the workspace. Default: the view name.

.PARAMETER Parameters
    Power Query parameter values for the deployed model, for example
    @{ SnowflakeServer = 'contoso.snowflakecomputing.com'; SnowflakeWarehouse = 'WH_BI'; SnowflakeDatabase = 'SALES_DB' }.

.PARAMETER ConverterPath
    The converter's command-line program. Default: the SEMANTIC_VIEW_CONVERTER environment variable, then
    SharedResource/ToolList/SemanticViewConverter/, then the PATH.

.PARAMETER ConverterArguments
    Extra converter options, for example @('--friendly-names', 'on', '--measures-table', '_Measures').
    The script always adds --outputs tmdl.

.PARAMETER OutputFolder
    Where the converter writes. Default: a 'converted' folder in the current folder.

.PARAMETER TenantId
    Entra tenant ID. Required in deploy mode.

.PARAMETER ClientId
    Service principal application (client) ID. Required in deploy mode.

.PARAMETER ClientSecret
    Service principal secret (SecureString). Required in deploy mode.

.PARAMETER Mode
    deploy (default) or dry-run. The environment variable RUN_MODE sets the default.

.PARAMETER Refresh
    After deploying, run a full refresh of the model.

.PARAMETER XmlaBaseUrl
    XMLA address without the workspace name. Default: powerbi://api.powerbi.com/v1.0/myorg

.EXAMPLE
    .\Deploy-SemanticViewYaml.ps1 -YamlPath .\sv_sales.yaml -WorkspaceName "Contoso-Sales [Dev]" -Mode dry-run

.EXAMPLE
    $secret = (Get-AzKeyVaultSecret -VaultName "kv-contoso-pbi" -Name "pbi-svc-user-password").SecretValue
    .\Deploy-SemanticViewYaml.ps1 -YamlPath .\sv_sales.yaml -WorkspaceName "Contoso-Sales [Dev]" `
        -Parameters @{ SnowflakeServer = 'contoso.snowflakecomputing.com'; SnowflakeWarehouse = 'WH_BI' } `
        -TenantId $tenantId -ClientId $clientId -ClientSecret $secret -Refresh

.NOTES
    Author: D8A AI XYZ LTD
    Version: 1.0.0
    Requires: the Semantic View Converter command line, Deploy-TmdlSemanticModel.ps1 in the same folder
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$YamlPath,

    [Parameter(Mandatory = $true)]
    [string]$WorkspaceName,

    [string]$SemanticModelName,

    [hashtable]$Parameters = @{},

    [string]$ConverterPath,

    [string[]]$ConverterArguments = @(),

    [string]$OutputFolder = (Join-Path (Get-Location).Path 'converted'),

    [string]$TenantId,

    [string]$ClientId,

    [SecureString]$ClientSecret,

    [string]$Mode = $(if ($env:RUN_MODE) { $env:RUN_MODE } else { 'deploy' }),

    [switch]$Refresh,

    [string]$XmlaBaseUrl = 'powerbi://api.powerbi.com/v1.0/myorg'
)

$ErrorActionPreference = 'Stop'
$Mode = $Mode.ToLowerInvariant()
if ($Mode -notin 'deploy', 'dry-run') { throw "Mode must be deploy or dry-run, not '$Mode'. It comes from -Mode or the RUN_MODE environment variable." }

function Find-Converter {
    param([string]$Path)

    if ($Path) {
        if (Test-Path -LiteralPath $Path -PathType Leaf) { return (Resolve-Path -LiteralPath $Path).Path }
        throw "Converter not found at '$Path'."
    }
    if ($env:SEMANTIC_VIEW_CONVERTER) { return Find-Converter -Path $env:SEMANTIC_VIEW_CONVERTER }

    $names = 'SemanticViewConverter.exe', 'SemanticViewConverter-cli-windows.exe', 'SemanticViewConverter'
    $toolFolder = Join-Path (Split-Path -Parent $PSScriptRoot) 'ToolList/SemanticViewConverter'
    foreach ($name in $names) {
        $candidate = Join-Path $toolFolder $name
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    foreach ($name in $names) {
        $command = Get-Command $name -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($command) { return $command.Source }
    }
    throw "Semantic View Converter not found. Pass -ConverterPath, set SEMANTIC_VIEW_CONVERTER, or put the command-line program in $toolFolder."
}

$deployScript = Join-Path $PSScriptRoot 'Deploy-TmdlSemanticModel.ps1'
if (-not (Test-Path -LiteralPath $deployScript)) { throw "Deploy-TmdlSemanticModel.ps1 must be in the same folder: $PSScriptRoot" }

# 1. Convert the view.
$yaml = (Resolve-Path -LiteralPath $YamlPath).Path
$converter = Find-Converter -Path $ConverterPath
$null = New-Item -ItemType Directory -Force -Path $OutputFolder
$OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).Path

Write-Host "Converting     : $yaml" -ForegroundColor Cyan
Write-Host "Converter      : $converter"
$arguments = @($yaml, $OutputFolder, '--outputs', 'tmdl') + $ConverterArguments
$output = & $converter @arguments 2>&1
$exitCode = $LASTEXITCODE
$output | ForEach-Object { Write-Host "  $_" }
if ($exitCode -ne 0) { throw "The converter stopped with exit code $exitCode. Its messages are above." }

# The converter prints the model folder on a line that starts with 'Model:'.
$modelLine = $output | ForEach-Object { "$_" } | Where-Object { $_ -match '^\s*Model:\s+(.+\.SemanticModel)\s*$' } | Select-Object -Last 1
if (-not $modelLine -or -not ($modelLine -match '^\s*Model:\s+(.+\.SemanticModel)\s*$')) {
    throw "The converter did not report a .SemanticModel folder. Its messages are above."
}
$modelPath = $Matches[1].Trim()
if (-not (Test-Path -LiteralPath $modelPath)) { throw "The converter reported '$modelPath', but that folder does not exist." }

# 2. Deploy the model.
$deployArguments = @{
    ModelPath     = $modelPath
    WorkspaceName = $WorkspaceName
    Parameters    = $Parameters
    Mode          = $Mode
    XmlaBaseUrl   = $XmlaBaseUrl
    OutputFolder  = $OutputFolder
}
if ($SemanticModelName) { $deployArguments.SemanticModelName = $SemanticModelName }
if ($TenantId) { $deployArguments.TenantId = $TenantId }
if ($ClientId) { $deployArguments.ClientId = $ClientId }
if ($ClientSecret) { $deployArguments.ClientSecret = $ClientSecret }
if ($Refresh) { $deployArguments.Refresh = $true }

Write-Host ""
& $deployScript @deployArguments
