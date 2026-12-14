# SharedResource/Modules

Two PowerShell modules that do the Power BI work. The pipeline jobs import them; you can also import them yourself and run the functions by hand.

Back to [SharedResource](../README.md) or the [package README](../../README.md).

## Files

| File | What it is |
|---|---|
| `WorkspaceManager.psm1` | Creates workspaces, assigns capacity, adds members |
| `WorkspaceManager.psd1` | Manifest for `WorkspaceManager`: version 1.0.0, PowerShell 5.1+, needs `MicrosoftPowerBIMgmt` 1.2.0+ |
| `SemanticModelManager.psm1` | Publishes a semantic model and applies its gateway, parameters, refresh and permissions |

## WorkspaceManager

Reads `_Metadata/workspace-config.json` and `_Metadata/{Environment}-members.json`. Field reference: [Contoso-Sales/_Metadata/README.md](../../BI_Platform_Project/Contoso-Sales/_Metadata/README.md).

| Function | What it does |
|---|---|
| `Read-WorkspaceConfig` | Loads `workspace-config.json` |
| `Get-WorkspaceName` | Returns the workspace name for an environment, using `namingConvention` |
| `Get-WorkspaceCapacity` | Returns the capacity ID for an environment, using `environmentMapping` |
| `Get-OrCreateWorkspace` | Finds the workspace by name, or creates it |
| `Set-WorkspaceCapacity` | Assigns a capacity to a workspace (Power BI REST `AssignToCapacity`) |
| `Add-WorkspaceMembers` | Adds each user in `{Environment}-members.json` with its role |
| `New-WorkspacesFromConfig` | Runs the steps above for every environment in the config |
| `Get-WorkspacesFromConfig` | Lists the workspaces a config should produce |

## SemanticModelManager

Entry point: `Deploy-SemanticModel -SemanticModelPath <model folder> -Environment <Sandbox|Dev|Test|Prod> [-TriggerRefresh] [-SkipPermissions]`.

| Function | What it does |
|---|---|
| `Read-SemanticModelConfig` | Loads `semantic-model-config.json` and merges in `parameters.json` and `datasetrefresh.json` |
| `Read-SemanticModelPermissions` | Loads `{Environment}-permissions.json` |
| `Read-GatewayConfig` | Loads `{Environment}-gateway.json` |
| `Get-TargetWorkspaceName` | Works out the target workspace from `workspacePrefix` and the environment |
| `Get-SemanticModelFile` | Finds the model file in `Source/` and reports whether it is PBIX or BIM |
| `Publish-PBIXFile` | Uploads a PBIX to the workspace |
| `Get-DatasetByName` | Finds the dataset after publishing |
| `Set-DatasetGatewayBinding` | Binds the dataset to a gateway data source |
| `Update-DatasetParameters` | Sets parameter values |
| `Set-DatasetRefreshSchedule` | Writes the refresh schedule |
| `Set-DatasetRefreshEnabled` | Turns the schedule on or off |
| `Add-DatasetPermissions` | Grants dataset access to users and groups |
| `Start-DatasetRefresh` | Starts a refresh |
| `Deploy-SemanticModel` | Runs the steps above in order |

BIM deployment through the XMLA endpoint is not built yet. `Deploy-SemanticModel` stops with an error for `.bim` sources, so use PBIX. For a TMDL model, run `Scripts/Deploy-TmdlSemanticModel.ps1` instead.

### Semantic model config files

`New-SemanticModelStructure.ps1` creates these in `{Workspace}/{Model}/_Metadata/`. None are in this package.

| File | Read by | Purpose |
|---|---|---|
| `semantic-model-config.json` | `Read-SemanticModelConfig` | Model name, `workspacePrefix`, `settings.enableRefresh` |
| `parameters.json` | `Update-DatasetParameters` | Power Query parameter values to set after publishing |
| `datasetrefresh.json` | `Set-DatasetRefreshSchedule` | Refresh days, times and time zone |
| `{Environment}-permissions.json` | `Add-DatasetPermissions` | Dataset access per principal (`principal`, `type`) |
| `{Environment}-gateway.json` | `Set-DatasetGatewayBinding` | Gateway and data source to bind to |

## Running a deployment by hand

```powershell
# 1. Sign in to Power BI
./SharedResource/Scripts/Connect-PowerBIWithServicePrincipal.ps1 -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret

# 2. Load the modules
Import-Module ./SharedResource/Modules/WorkspaceManager.psd1
Import-Module ./SharedResource/Modules/SemanticModelManager.psm1

# 3. Create or update the workspaces, then deploy a model to Dev
New-WorkspacesFromConfig -ConfigPath ./BI_Platform_Project/Contoso-Sales/_Metadata/workspace-config.json
Deploy-SemanticModel -SemanticModelPath ./BI_Platform_Project/Contoso-Sales/SalesModel -Environment Dev -TriggerRefresh
```

`$clientSecret` must be a `SecureString`, for example from `Get-AzKeyVaultSecret`.
