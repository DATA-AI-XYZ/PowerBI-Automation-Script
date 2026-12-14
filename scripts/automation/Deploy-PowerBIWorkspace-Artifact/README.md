# Deploy-PowerBIWorkspace-Artifact

PowerShell and Azure DevOps toolkit for deploying Power BI workspaces and semantic models to four environments: Sandbox, Dev, Test and Prod. Each workspace and model is described in JSON files in the repository. The pipelines read those files to create workspaces, assign capacity, add members, publish models and pause or resume Fabric capacity.

This package has the layout of the `Deploy-PowerBIWorkspace-Artifact` build artifact. The Build stage of `workspace-deploy-pipeline.yml` copies a workspace's `_Metadata` folder, `SharedResource/Modules`, `SharedResource/Scripts` and `zz_FabricCapacity` into that artifact, and every deploy stage runs from the copy.

Author: D8A AI XYZ LTD

Every folder has its own README with the detail for that folder. This file is the overview.

## Read this first

1. **Values are placeholders.** Capacity IDs, the capacity's resource group and name, the admin email and the tenant ID are made up. Replace them with your own before running anything.
2. **The package mixes two versions of the project.**
   - Scripts and modules come from the earlier version. There, the repository root folder is `BI_Platform_Project/` and workspaces sit directly under it.
   - `SharedResource/PipelineTemplates/` and `SharedResource/Scripts/Sync-EnvironmentVariableTemplates.ps1` come from the February 2026 version. There, the root folder is `PowerBI-Deployment/` and workspaces sit under `PowerBI-Deployment/01-PowerBI-Artifacts/`.
   - Most scripts changed between the two versions. Before running the pipelines, make the folder names match the paths in the templates, and test in Sandbox or Dev first.
3. **Some files the pipelines need are not included:**
   - `zz_DevOps-Config/` (`devops-environments.yml` and related config), the source of the Variables files
   - `zz_ProjectTemplate/` (`WorkspaceTemplate`, `DatasetTemplate`), used by the `New-*Structure` scripts
   - `SharedResource/ToolList/` (pbi-tools and Tabular Editor binaries), used by the extraction scripts, and the Semantic View Converter command line, used by `Deploy-SemanticViewYaml.ps1`
   - `SharedResource/PBI-Gateway/`, written by `Get-GatewayCatalog.ps1`
   - each workspace's `pipelines/azure-pipelines.yml` and `_Metadata/workspace-variables.yml`
   - semantic model folders, including their `_Metadata/report-variables.yml`

## Folder map

```
Deploy-PowerBIWorkspace-Artifact/
├── README.md                     Overview (this file)
├── BI_Platform_Project/          Workspace definitions, one folder per workspace
│   └── Contoso-Sales/               Example workspace
│       └── _Metadata/            Workspace config and members per environment
├── SharedResource/               Code shared by every workspace
│   ├── Modules/                  2 PowerShell modules: workspaces and semantic models
│   ├── Scripts/                  25 PowerShell scripts
│   └── PipelineTemplates/        Azure DevOps YAML templates
│       └── Variables/            Pipeline variables per environment
└── zz_FabricCapacity/            Capacity IDs and Azure resource names
```

| Folder | README |
|---|---|
| `BI_Platform_Project/` | [BI_Platform_Project/README.md](BI_Platform_Project/README.md) |
| `BI_Platform_Project/Contoso-Sales/` | [Contoso-Sales/README.md](BI_Platform_Project/Contoso-Sales/README.md) |
| `BI_Platform_Project/Contoso-Sales/_Metadata/` | [_Metadata/README.md](BI_Platform_Project/Contoso-Sales/_Metadata/README.md) |
| `SharedResource/` | [SharedResource/README.md](SharedResource/README.md) |
| `SharedResource/Modules/` | [Modules/README.md](SharedResource/Modules/README.md) |
| `SharedResource/Scripts/` | [Scripts/README.md](SharedResource/Scripts/README.md) |
| `SharedResource/PipelineTemplates/` | [PipelineTemplates/README.md](SharedResource/PipelineTemplates/README.md) |
| `SharedResource/PipelineTemplates/Variables/` | [Variables/README.md](SharedResource/PipelineTemplates/Variables/README.md) |
| `zz_FabricCapacity/` | [zz_FabricCapacity/README.md](zz_FabricCapacity/README.md) |

## How the pieces fit together

1. **Define a workspace.** Run `New-WorkspaceStructure.ps1` for a new workspace, or `Export-PowerBIWorkspacesForMigration.ps1` to generate definitions for workspaces that already exist in Power BI. Add models with `New-SemanticModelStructure.ps1` or `New-DatasetStructure.ps1`.
2. **Fill in the config.** Set workspace names, capacity mapping and members in the workspace's `_Metadata/` folder, and capacity details in `zz_FabricCapacity/capacity-config.json`.
3. **Register pipelines.** Each workspace has a `pipelines/azure-pipelines.yml` built from `workspace-pipeline-template.yml`. `Create-MissingPipelines.ps1` registers one Azure DevOps pipeline per file and deletes pipelines whose folders are gone. `Organize-PipelineFolders.ps1` and the `Set-*Permissions.ps1` scripts set up folders and access for those pipelines.
4. **Deploy a workspace.** A change to a workspace's `_Metadata` on `main` or `develop` runs `workspace-deploy-pipeline.yml`:
   1. The Build stage packages this artifact.
   2. Dev, Test and Prod deploy in that order, each only after the previous stage succeeds. Sandbox runs alongside Dev when `DeploySandbox` is true.
   3. Each deploy stage runs `deploy-environment-job.yml`. That job installs modules, adds the agent's IP to the Key Vault firewall, reads secrets, resumes capacity, creates or updates the workspace with `WorkspaceManager`, removes the IP and pauses capacity.
5. **Deploy a semantic model.** `semantic-model-deploy-pipeline.yml` has the same stages. Each stage runs `semantic-model-deploy-job.yml`. That job signs in to Power BI, resumes capacity, runs `Deploy-SemanticModel` from `SemanticModelManager`, then pauses capacity.
   - That job publishes PBIX only. For a model saved as TMDL (a PBIP `.SemanticModel` folder), run `SharedResource/Scripts/Deploy-TmdlSemanticModel.ps1`. For a Snowflake semantic view, `Deploy-SemanticViewYaml.ps1` converts its YAML export into a model first, then deploys it. The pipeline calls neither yet.
6. **Review model changes.** `pr-model-diff-template.yml` extracts the `.bim` from the PBIX on the pull request branch and on the target branch, compares them with `Compare-SemanticModels.ps1` and publishes the diff report.

## Prerequisites

1. PowerShell 5.1 or later. The pipelines run on `windows-latest` agents.
2. PowerShell modules, which the pipelines install at these versions: `MicrosoftPowerBIMgmt` 1.2.1111, `Az.Accounts` 2.15.0, `Az.KeyVault` 5.0.0, `Az.PowerBIEmbedded` 1.2.0, `Az.Fabric` 1.0.0 and `powershell-yaml`. `ImportExcel` is optional.
3. A service principal that Power BI allows to call its APIs and create workspaces, with Admin rights on the workspaces it manages.
4. An Azure Key Vault holding `pbi-svc-user-password`, `pbi-subscription-id` and `pbi-svc-user-email`. The pipelines add the agent's IP to the vault's firewall for the run and remove it afterwards.
5. In Azure DevOps:
   - the variable group `Contoso-PowerBI-Secrets`
   - one Azure service connection per environment
   - the environments `PowerBI-Sandbox`, `PowerBI-Dev`, `PowerBI-Test` and `PowerBI-Prod`
   - your tenant ID in `SharedResource/PipelineTemplates/Variables/global-variables.yml`

## Credentials

No credentials are stored in this package. Every secret arrives at run time from a script parameter, an environment variable, the Azure DevOps variable group or Key Vault. The tenant and client IDs in script examples (`12345678-…`, `87654321-…`) and `TENANT-ID-HERE` are placeholders.
