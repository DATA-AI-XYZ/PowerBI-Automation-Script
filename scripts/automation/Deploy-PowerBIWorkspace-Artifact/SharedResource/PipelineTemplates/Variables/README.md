# SharedResource/PipelineTemplates/Variables

Pipeline variables. Every deploy stage loads `global-variables.yml` plus the file for its environment.

Back to [PipelineTemplates](../README.md) or the [package README](../../../README.md).

## Files

| File | Edited how | Holds |
|---|---|---|
| `global-variables.yml` | By hand | Values shared by every stage |
| `sandbox-variables.yml` | Generated | Sandbox values |
| `dev-variables.yml` | Generated | Dev values |
| `test-variables.yml` | Generated | Test values |
| `prod-variables.yml` | Generated | Prod values |

`Sync-EnvironmentVariableTemplates.ps1` generates the four environment files from `zz_DevOps-Config/devops-environments.yml`. That config file is not in this package, so edit the generated files directly or recreate the config.

## `global-variables.yml`

| Variable | Value | Meaning |
|---|---|---|
| `DefaultVmImage` | `windows-latest` | Agent image |
| `DefaultPoolName` | `Azure Pipelines` | Agent pool |
| `RepositoryBasePath` | `PowerBI-Deployment` | Repository root folder |
| `TenantId` | `TENANT-ID-HERE` | Microsoft Entra tenant ID. Replace before the first run. |
| `WorkspaceArtifactName` | `Deploy-PowerBIWorkspace-Artifact` | Name of the workspace build artifact |
| `SemanticModelArtifactName` | `Deploy-SemanticModel-Artifact` | Name of the semantic model build artifact |

## Environment files

| Environment | `EnvironmentName` | `ServiceConnectionName` | `KeyVaultName` | `ResourceGroupName` |
|---|---|---|---|---|
| Sandbox | `PowerBI-Sandbox` | `sc-contoso-pbi-sandbox` | `kv-contoso-pbi` | `rg-contoso-pbi-sandbox` |
| Dev | `PowerBI-Dev` | `sc-contoso-pbi-dev` | `kv-contoso-pbi` | `rg-contoso-pbi-dev` |
| Test | `PowerBI-Test` | `sc-contoso-pbi-test` | `kv-contoso-pbi` | `rg-contoso-pbi-test` |
| Prod | `PowerBI-Prod` | `sc-contoso-pbi-prod` | `kv-contoso-pbi` | `rg-contoso-pbi` |

- `EnvironmentName`: the Azure DevOps environment the stage deploys to. Approvals set there apply.
- `ServiceConnectionName`: the Azure service connection the stage signs in with.
- `KeyVaultName`: the vault the stage reads secrets from.
- `ResourceGroupName`: the resource group of that vault.

Replace these with the names in your own Azure DevOps project and Azure subscription.
