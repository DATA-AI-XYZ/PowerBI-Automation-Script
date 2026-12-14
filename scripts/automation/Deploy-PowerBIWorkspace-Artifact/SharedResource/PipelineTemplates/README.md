# SharedResource/PipelineTemplates

Azure DevOps YAML templates. Each workspace and semantic model has a short `azure-pipelines.yml` that calls one of these templates, so the deployment logic lives in one place.

Back to [SharedResource](../README.md) or the [package README](../../README.md).

**Version note.** These templates come from the February 2026 version of the project. They expect the repository root folder `PowerBI-Deployment/` and workspaces under `PowerBI-Deployment/01-PowerBI-Artifacts/`. The scripts and modules in this package expect `BI_Platform_Project/`. Make the folder names match before you run the pipelines.

## Files

| File | Type | What it does | Called by |
|---|---|---|---|
| `workspace-pipeline-template.yml` | Pipeline stub | Starting point for a workspace's `pipelines/azure-pipelines.yml`. Fill in the `{WorkspaceName}` placeholders. | Copied per workspace |
| `workspace-deploy-pipeline.yml` | Stages | Build, then Sandbox, Dev, Test and Prod stages for a workspace | Each workspace's `azure-pipelines.yml` |
| `deploy-environment-job.yml` | Job | Deploys one workspace to one environment | `workspace-deploy-pipeline.yml` |
| `semantic-model-deploy-pipeline.yml` | Stages | Build, then Sandbox, Dev, Test and Prod stages for a semantic model | Each model's `azure-pipelines.yml` |
| `semantic-model-deploy-job.yml` | Job | Deploys one semantic model to one environment | `semantic-model-deploy-pipeline.yml` |
| `pr-model-diff-template.yml` | Stages | Compares a model's `.bim` between a pull request and the target branch | Pull request validation pipelines |
| `resolve-repository-path.yml` | Steps | Finds the repository base folder on the agent and sets `RepositoryBasePath` | Other templates |
| `load-config-values.yml` | Steps | Deprecated. Loaded config from JSON; the Variables templates replaced it. Kept for rollback. | Nothing |
| [`Variables/`](Variables/README.md) | Variables | Values per environment and shared values | Every deploy stage |

## Workspace pipeline

`workspace-pipeline-template.yml` triggers on changes to the workspace's `_Metadata/**` on `main` or `develop`, uses the `Contoso-PowerBI-Secrets` variable group and runs `workspace-deploy-pipeline.yml`.

`workspace-deploy-pipeline.yml` parameters:

| Parameter | Meaning |
|---|---|
| `WorkspaceName` | Workspace name, for example `Contoso-Sales` |
| `ConfigFileName` | Name of the workspace config file |
| `WorkspaceFolderPath` | Path to the workspace folder from the repository root |
| `UseManagedIdentity` | `true` only on self-hosted Azure VM agents with managed identity. Default `false` (service principal). |
| `SkipCapacityAssignment` | Skip assigning capacity to the workspace |
| `DeploySandbox` | Also deploy to Sandbox. Default `false`. |

Stages:
1. **Build** copies the workspace's `_Metadata`, `SharedResource/Modules`, `SharedResource/Scripts` and `zz_FabricCapacity` into the `Deploy-PowerBIWorkspace-Artifact` artifact. This package has that layout.
2. **DeployDev** runs after Build. **DeploySandbox** runs alongside it when `DeploySandbox` is true.
3. **DeployTest** runs after Dev succeeds.
4. **DeployProd** runs after Test succeeds.

Each deploy stage loads `global-variables.yml`, the environment's variables file and the workspace's `_Metadata/workspace-variables.yml`, then runs `deploy-environment-job.yml` against the Azure DevOps environment (`PowerBI-Dev` and so on). Approvals set on those environments apply.

`deploy-environment-job.yml` steps:
1. Download the artifact
2. Install pinned PowerShell modules and `powershell-yaml`
3. Add the agent's public IP to the Key Vault firewall
4. Read all Key Vault secrets
5. Resume capacity
6. Create or update the workspace, assign capacity and add members
7. Remove the agent's IP from the Key Vault firewall
8. Pause capacity

## Semantic model pipeline

`semantic-model-deploy-pipeline.yml` takes `WorkspaceName`, `SemanticModelName`, `SemanticModelFolderPath`, `UseManagedIdentity`, `SkipCapacityAssignment` and `DeploySandbox`. It has the same five stages as the workspace pipeline. Each deploy stage also loads the model's `_Metadata/report-variables.yml` and runs `semantic-model-deploy-job.yml`.

`semantic-model-deploy-job.yml` steps:
1. Download the artifact
2. Install modules and `powershell-yaml`
3. Add the agent's IP to the Key Vault firewall
4. Read `pbi-svc-user-password`, `pbi-subscription-id` and `pbi-svc-user-email` from Key Vault
5. Check Key Vault access and confirm the secrets arrived
6. Sign in to Power BI
7. Resume capacity
8. Run `Deploy-SemanticModel`
9. Pause capacity
10. Remove the agent's IP from the Key Vault firewall

## Pull request model diff

`pr-model-diff-template.yml` parameters: `SemanticModelFolderPath` and `TargetBranch` (default `main`). Steps:
1. Extract the `.bim` from the PBIX on the pull request branch with `Extract-PbixWithPbiTools.ps1`
2. Get the `.bim` from the target branch
3. Compare them with `Compare-SemanticModels.ps1`
4. Publish the markdown diff report

## IP address in the job templates

Both job templates call `169.254.169.254`, the Azure Instance Metadata Service, to look up the agent's public IP before opening the Key Vault firewall. It is a fixed Azure address, not a private network address.
