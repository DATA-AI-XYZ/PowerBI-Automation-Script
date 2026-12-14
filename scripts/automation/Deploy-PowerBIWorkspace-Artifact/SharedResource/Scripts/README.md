# SharedResource/Scripts

25 PowerShell scripts, grouped below by job. Most read their settings from parameters or Azure DevOps pipeline variables; none store credentials.

Back to [SharedResource](../README.md) or the [package README](../../README.md).

| Group | Scripts |
|---|---|
| [Sign-in](#sign-in) | 4 |
| [Scaffolding and migration](#scaffolding-and-migration) | 4 |
| [Model extraction and comparison](#model-extraction-and-comparison) | 4 |
| [Model deployment](#model-deployment) | 2 |
| [Azure DevOps pipeline setup](#azure-devops-pipeline-setup) | 8 |
| [Capacity and gateway](#capacity-and-gateway) | 3 |

## Sign-in

| Script | What it does | When to use it |
|---|---|---|
| `Connect-PowerBIWithManagedIdentity.ps1` | Gets a token from Azure managed identity and signs in to Power BI | Self-hosted Azure VM agents, Azure Functions |
| `Connect-PowerBIWithServicePrincipal.ps1` | Signs in to Power BI with a service principal ID and secret (`SecureString`) | Microsoft-hosted agents, local runs |
| `Connect-AzureWithManagedIdentity.ps1` | Signs in to Azure (`Az.Accounts`) with managed identity | Capacity pause and resume on Azure-hosted agents |
| `Connect-AzureWithServicePrincipal.ps1` | Signs in to Azure with a service principal | Capacity pause and resume elsewhere |

The managed identity scripts call `169.254.169.254`. That is the Azure Instance Metadata Service, the fixed address every Azure VM uses to issue managed identity tokens. Do not change it.

## Scaffolding and migration

**`New-WorkspaceStructure.ps1`** copies `zz_ProjectTemplate/WorkspaceTemplate` to `BI_Platform_Project/{WorkspaceName}` and fills in the name. Prompts for the name if you don't pass `-WorkspaceName`. Spaces become hyphens.

**`New-SemanticModelStructure.ps1`** creates `{Workspace}/{Model}/` with `Source/`, `_Metadata/` (starter config files) and `pipelines/azure-pipelines.yml`. Review every generated file before use.

**`New-DatasetStructure.ps1`** copies `zz_ProjectTemplate/DatasetTemplate` for a new dataset, with `-SourceType PBIX` or `BIM`, and creates the parent workspace folder if it is missing.

**`Export-PowerBIWorkspacesForMigration.ps1`** reads every workspace you can access in Power BI, exports workspaces and members to Excel (or CSV if the `ImportExcel` module is missing), and writes `workspace-config.json`, members files and a pipeline YAML for each one. Use `-WorkspaceFilter`, `-SkipExisting`, `-BackupExisting` and `-WhatIf` to control what it writes.

## Model extraction and comparison

**`Extract-PbixWithPbiTools.ps1`** extracts the model from a PBIX. It tries six methods in order and stops at the first that works:
1. pbi-tools from `ToolList`
2. pbi-tools as a .NET global tool
3. pbi-tools downloaded from GitHub
4. Tabular Editor
5. a Premium workspace (`Extract-BimViaPremium.ps1`)
6. native PowerShell (`Extract-BimNative.ps1`)

Methods 1 to 3 need Power BI Desktop on the agent. Method 5 works on Microsoft-hosted agents.

**`Extract-BimViaPremium.ps1`** uploads the PBIX to a Premium workspace, reads the model over the XMLA endpoint with Tabular Editor, saves the `.bim` and deletes the temporary dataset. If no workspace ID is given, it reuses `CI-CD-Build-Workspace` or creates it on the capacity you pass.

**`Extract-BimNative.ps1`** unzips the PBIX and tries to decompress the data model with .NET only. Most modern PBIX files use XPress9 compression, which this cannot read, so treat it as a last resort.

**`Compare-SemanticModels.ps1`** compares two `.bim` files (pull request branch against main) by tables, columns, measures, relationships and roles, and writes `model-diff-report.md`. `pr-model-diff-template.yml` runs it.

## Model deployment

**`Deploy-TmdlSemanticModel.ps1`** deploys a TMDL model (a PBIP `<Name>.SemanticModel` folder, its `definition` folder, or any folder with `model.tmdl`) to a workspace through the XMLA endpoint, as a service principal. If a model with that name exists, its definition is replaced and tables whose definition is unchanged keep their data; if not, the model is created. `-Parameters @{ Name = 'value' }` sets Power Query parameter values first, `-Refresh` runs a full refresh afterwards.

1. Check the model without signing in: `-Mode dry-run`. It prints what it would deploy and where, and writes `<Name>.tmsl.json` for review.
2. Deploy: pass `-TenantId`, `-ClientId` and `-ClientSecret` (`SecureString`). The default mode is `deploy`, or the `RUN_MODE` environment variable.

Needs the SqlServer module (installed for the current user if missing), a workspace on Premium, Fabric or PPU capacity with XMLA read-write on, and the service principal as Contributor or higher. A new model has no data and no data source credentials: set credentials or a gateway binding, then refresh.

**`Deploy-SemanticViewYaml.ps1`** starts one step earlier, from a Snowflake semantic view. It runs the Semantic View Converter command line on the view's YAML export, then runs `Deploy-TmdlSemanticModel.ps1` on the `.SemanticModel` folder the converter wrote, with the same mode, parameters and credentials.

1. Export the view in Snowflake and save the result as a `.yaml` file: `SELECT SYSTEM$READ_YAML_FROM_SEMANTIC_VIEW('<db>.<schema>.<view>');`
2. Check it: `.\Deploy-SemanticViewYaml.ps1 -YamlPath .\sv_sales.yaml -WorkspaceName "Contoso-Sales [Dev]" -Mode dry-run`. This converts into `.\converted`, checks the model and writes `<View>.tmsl.json`, without signing in.
3. Deploy: add `-TenantId`, `-ClientId`, `-ClientSecret` and the connection parameters, for example `-Parameters @{ SnowflakeServer = 'contoso.snowflakecomputing.com'; SnowflakeWarehouse = 'WH_BI' }`.

The converter is not in this package. The script looks for it at `-ConverterPath`, then the `SEMANTIC_VIEW_CONVERTER` environment variable, then `SharedResource/ToolList/SemanticViewConverter/`, then the PATH. `-ConverterArguments` passes extra converter options, for example `@('--friendly-names', 'on')`.

## Azure DevOps pipeline setup

Most of these run inside Azure DevOps and authenticate with the pipeline's `System.AccessToken`, so the pipeline must allow scripts to access the OAuth token. `Organize-PipelineFolders.ps1` uses a personal access token instead, and `Set-PipelineDefaultAgentPool.ps1` accepts either.

| Script | What it does |
|---|---|
| `Create-MissingPipelines.ps1` | Finds every `azure-pipelines.yml` under `BI_Platform_Project`, creates the missing pipelines (`PowerBI-Deployment - {Workspace}`, `PowerBI-SemanticModel-Deployment - {Model}`), sets their agent queue and deletes pipelines whose folders no longer exist |
| `Organize-PipelineFolders.ps1` | Moves pipelines into one folder per workspace |
| `Set-PipelineDefaultAgentPool.ps1` | Sets "Default agent pool for YAML" (default `Azure Pipelines`). YAML cannot set this. |
| `Set-BuildServicePermissions.ps1` | Gives the Project Collection Build Service rights to view, queue, edit and delete pipelines, which `Create-MissingPipelines.ps1` needs |
| `Set-EnvironmentPermissions.ps1` | Creates the `PowerBI-Dev`, `-Test`, `-Prod` and `-Sandbox` environments if missing and lets pipelines use them |
| `Set-ServiceConnectionPermissions.ps1` | Lets pipelines use the Azure service connection |
| `Set-VariableGroupPermissions.ps1` | Lets pipelines read the `Contoso-PowerBI-Secrets` variable group |
| `Sync-EnvironmentVariableTemplates.ps1` | Regenerates `PipelineTemplates/Variables/{sandbox,dev,test,prod}-variables.yml` from `zz_DevOps-Config/devops-environments.yml`. From the February 2026 version; that config file is not in this package. |

The GUIDs `33344d9c-…`, `83d4c2e6-…` and `83e28ad4-…` in these scripts are Microsoft's fixed security namespace IDs for Build, Environment and Library. They are the same in every Azure DevOps organization.

## Capacity and gateway

**`Set-FabricCapacityState.ps1`** resumes or pauses the capacity mapped to an environment, using `Az.Fabric` (F SKU) or `Az.PowerBIEmbedded` (A SKU). It waits up to `-TimeoutMinutes` (default 10) for the state change and does nothing when `alwaysUpCapacity` is `true`. See [zz_FabricCapacity/README.md](../../zz_FabricCapacity/README.md) for how it finds the capacity.

**`Set-FabricCapacityState-REST.ps1`** does the same through the Azure Resource Manager REST API, for agents without the Az modules. Needs `-SubscriptionId`.

**`Get-GatewayCatalog.ps1`** reads all gateways, data sources and gateway users from the Power BI API. It writes one `gw_{name}.json` per gateway to `SharedResource/PBI-Gateway/Catalog/` and a master list `_Gateways.json` to `SharedResource/PBI-Gateway/`, and deletes `gw_*.json` files for gateways that no longer exist. Needs `-AccessToken`.
