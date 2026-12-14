<#
.SYNOPSIS
    Deploys a TMDL semantic model to a Power BI or Fabric workspace through the XMLA endpoint.

.DESCRIPTION
    Reads a TMDL folder with the Tabular Object Model (TOM), sets any Power Query parameter values you pass,
    and deploys it to the workspace as a service principal:
      - if a semantic model with that name exists, its definition is replaced (TOM CopyTo and SaveChanges, so
        tables whose definition is unchanged keep their data);
      - if not, the model is created.
    The model has no data after a first deployment. Use -Refresh, or set credentials and refresh it in the
    service.

    -Mode dry-run reads and checks the TMDL, applies the parameter values, prints what it would deploy and where,
    and writes the model definition as TMSL to -OutputFolder for review. It does not sign in.

    TOM comes from the SqlServer module (Microsoft, PowerShell Gallery), installed for the current user if missing.

    The workspace needs Premium, Fabric or PPU capacity with XMLA read-write enabled. The service principal needs
    Contributor or higher on the workspace, and the tenant must allow service principals to use the XMLA endpoint.

.PARAMETER ModelPath
    The model's TMDL folder: a <Name>.SemanticModel folder from a PBIP project, its definition folder, or any
    folder that holds model.tmdl.

.PARAMETER WorkspaceName
    Target workspace name.

.PARAMETER SemanticModelName
    Name of the semantic model in the workspace. Default: the name in database.tmdl, else <Name> of a
    <Name>.SemanticModel folder, else the folder name.

.PARAMETER Parameters
    Power Query parameter values to set before deploying, for example @{ Server = 'prod-sql'; Database = 'Sales' }.
    Each name must be a parameter expression in the model whose value is a text literal.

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

.PARAMETER OutputFolder
    Where dry-run writes <SemanticModelName>.tmsl.json. Default: the current folder.

.EXAMPLE
    .\Deploy-TmdlSemanticModel.ps1 -ModelPath .\Sales.SemanticModel -WorkspaceName "Contoso-Sales [Dev]" -Mode dry-run

    Checks the model and writes Sales.tmsl.json without signing in.

.EXAMPLE
    $secret = (Get-AzKeyVaultSecret -VaultName "kv-contoso-pbi" -Name "pbi-svc-user-password").SecretValue
    .\Deploy-TmdlSemanticModel.ps1 -ModelPath .\Sales.SemanticModel -WorkspaceName "Contoso-Sales [Dev]" `
        -Parameters @{ SnowflakeServer = 'contoso.snowflakecomputing.com' } `
        -TenantId $tenantId -ClientId $clientId -ClientSecret $secret -Refresh

.NOTES
    Author: D8A AI XYZ LTD
    Version: 1.0.0
    Requires: Windows PowerShell 5.1 or PowerShell 7, SqlServer module 22.2 or later
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ModelPath,

    [Parameter(Mandatory = $true)]
    [string]$WorkspaceName,

    [string]$SemanticModelName,

    [hashtable]$Parameters = @{},

    [string]$TenantId,

    [string]$ClientId,

    [SecureString]$ClientSecret,

    [string]$Mode = $(if ($env:RUN_MODE) { $env:RUN_MODE } else { 'deploy' }),

    [switch]$Refresh,

    [string]$XmlaBaseUrl = 'powerbi://api.powerbi.com/v1.0/myorg',

    [string]$OutputFolder = (Get-Location).Path
)

$ErrorActionPreference = 'Stop'
$Mode = $Mode.ToLowerInvariant()
if ($Mode -notin 'deploy', 'dry-run') { throw "Mode must be deploy or dry-run, not '$Mode'. It comes from -Mode or the RUN_MODE environment variable." }

function Import-TabularObjectModel {
    $typeName = 'Microsoft.AnalysisServices.Tabular.TmdlSerializer'
    if ($typeName -as [type]) { return }

    if (-not (Get-Module -ListAvailable -Name SqlServer)) {
        Write-Host "Installing the SqlServer module for the current user..." -ForegroundColor Yellow
        Install-Module -Name SqlServer -Scope CurrentUser -Force -AllowClobber -Repository PSGallery
    }
    Import-Module SqlServer -DisableNameChecking

    if (-not ($typeName -as [type])) {
        # Some versions load TOM only when an Analysis Services cmdlet runs: load it from the module folder.
        $base = (Get-Module SqlServer).ModuleBase
        if ($PSVersionTable.PSEdition -eq 'Core') { $base = Join-Path $base 'coreclr' }
        foreach ($name in 'Microsoft.AnalysisServices.Core', 'Microsoft.AnalysisServices', 'Microsoft.AnalysisServices.Tabular') {
            Add-Type -Path (Join-Path $base "$name.dll")
        }
    }
    if (-not ($typeName -as [type])) {
        throw "The SqlServer module has no TMDL support. Update it: Install-Module SqlServer -Scope CurrentUser -Force"
    }
}

function Resolve-TmdlFolder {
    param([string]$Path)

    $full = (Resolve-Path -LiteralPath $Path).Path
    foreach ($candidate in (Join-Path $full 'definition'), $full) {
        if (Test-Path -LiteralPath (Join-Path $candidate 'model.tmdl')) { return $candidate }
    }
    throw "No model.tmdl in '$full' or its definition folder. Pass a .SemanticModel folder or a TMDL folder."
}

function Set-ModelParameter {
    param($Model, [string]$Name, [string]$Value)

    $expression = $Model.Expressions.Find($Name)
    if (-not $expression) {
        $known = ($Model.Expressions | ForEach-Object { $_.Name }) -join ', '
        throw "Parameter '$Name' is not in the model. Parameters and expressions in the model: $known"
    }
    $literal = '^\s*"(?:[^"]|"")*"'
    if ($expression.Expression -notmatch $literal) {
        throw "Parameter '$Name' does not start with a text value, so it cannot be set: $($expression.Expression)"
    }
    $quoted = '"' + $Value.Replace('"', '""') + '"'
    $expression.Expression = ([regex]$literal).Replace($expression.Expression, $quoted.Replace('$', '$$'), 1)
}

# 1. Read the TMDL folder.
Import-TabularObjectModel
$tmdlFolder = Resolve-TmdlFolder -Path $ModelPath
try {
    $database = [Microsoft.AnalysisServices.Tabular.TmdlSerializer]::DeserializeDatabaseFromFolder($tmdlFolder)
}
catch {
    # TMDL exceptions carry the file and line; the innermost exception has the plainest message.
    $where = ''
    for ($e = $_.Exception; $e; $e = $e.InnerException) {
        if (-not $where -and $e.PSObject.Properties['Document'] -and $e.Document) {
            $where = " ($($e.Document), line $($e.Line): $(([string]$e.LineText).Trim()))"
        }
        $message = $e.Message
    }
    throw "The TMDL in '$tmdlFolder' is not valid: $message$where"
}

if (-not $SemanticModelName) {
    $folder = Split-Path -Leaf $tmdlFolder
    if ($folder -eq 'definition') { $folder = Split-Path -Leaf (Split-Path -Parent $tmdlFolder) }
    $SemanticModelName = if ($database.Name) { $database.Name } else { $folder -replace '\.SemanticModel$', '' }
}
$database.Name = $SemanticModelName
$database.ID = $SemanticModelName

foreach ($name in $Parameters.Keys) {
    Set-ModelParameter -Model $database.Model -Name $name -Value ([string]$Parameters[$name])
}

# 2. Say what will be deployed, and where.
$model = $database.Model
$measures = ($model.Tables | ForEach-Object { $_.Measures.Count } | Measure-Object -Sum).Sum
Write-Host "Semantic model : $SemanticModelName" -ForegroundColor Cyan
Write-Host "TMDL folder    : $tmdlFolder"
Write-Host "Workspace      : $WorkspaceName"
Write-Host "Contents       : $($model.Tables.Count) tables, $measures measures, $($model.Relationships.Count) relationships, $($model.Roles.Count) roles, $($model.Expressions.Count) expressions"
foreach ($name in $Parameters.Keys) { Write-Host "Parameter      : $name = $($Parameters[$name])" }
Write-Host "Mode           : $Mode"

if ($Mode -eq 'dry-run') {
    $null = New-Item -ItemType Directory -Force -Path $OutputFolder
    $tmslPath = Join-Path $OutputFolder "$SemanticModelName.tmsl.json"
    $tmsl = [Microsoft.AnalysisServices.Tabular.JsonScripter]::ScriptCreateOrReplace($database)
    [IO.File]::WriteAllText($tmslPath, $tmsl, (New-Object Text.UTF8Encoding $false))
    Write-Host "Dry run: would create or replace '$SemanticModelName' in '$WorkspaceName'$(if ($Refresh) { ', then run a full refresh' })." -ForegroundColor Yellow
    Write-Host "Model definition written for review: $tmslPath"
    return
}

# 3. Sign in to the workspace's XMLA endpoint and deploy.
if (-not $TenantId -or -not $ClientId -or -not $ClientSecret) {
    throw 'Deploy mode needs -TenantId, -ClientId and -ClientSecret. Use -Mode dry-run to check the model without signing in.'
}

$plainSecret = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ClientSecret))
$builder = New-Object System.Data.Common.DbConnectionStringBuilder
$builder['Data Source'] = "$($XmlaBaseUrl.TrimEnd('/'))/$WorkspaceName"
$builder['User ID'] = "app:$ClientId@$TenantId"
$builder['Password'] = $plainSecret

$server = New-Object Microsoft.AnalysisServices.Tabular.Server
try {
    $server.Connect($builder.ConnectionString)
    $plainSecret = $null

    $remote = $server.Databases.FindByName($SemanticModelName)
    if ($remote) {
        Write-Host "Replacing the definition of '$SemanticModelName'..." -ForegroundColor Cyan
        $model.CopyTo($remote.Model)
        $null = $remote.Model.SaveChanges()
    }
    else {
        Write-Host "Creating '$SemanticModelName'..." -ForegroundColor Cyan
        $server.Databases.Add($database)
        $database.Update([Microsoft.AnalysisServices.UpdateOptions]::ExpandFull)
        $server.Refresh()
        $remote = $server.Databases.FindByName($SemanticModelName)
    }
    Write-Host "Deployed '$SemanticModelName' to '$WorkspaceName'." -ForegroundColor Green

    if ($Refresh) {
        Write-Host "Running a full refresh..." -ForegroundColor Cyan
        $remote.Model.RequestRefresh([Microsoft.AnalysisServices.Tabular.RefreshType]::Full)
        $null = $remote.Model.SaveChanges()
        Write-Host "Refresh finished." -ForegroundColor Green
    }
}
finally {
    if ($server.Connected) { $server.Disconnect() }
    $server.Dispose()
}
