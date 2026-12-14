# SharedResource

Code that every workspace and semantic model pipeline uses. Change something here and every workspace picks it up on its next deployment.

Back to the [package README](../README.md).

## Folders

| Folder | What it holds | README |
|---|---|---|
| `Modules/` | `WorkspaceManager` and `SemanticModelManager` PowerShell modules, which do the Power BI work | [Modules/README.md](Modules/README.md) |
| `Scripts/` | 25 scripts: sign-in, scaffolding, model extraction, model deployment from TMDL or a Snowflake semantic view, Azure DevOps setup, capacity, gateways | [Scripts/README.md](Scripts/README.md) |
| `PipelineTemplates/` | Azure DevOps YAML templates that run the modules and scripts | [PipelineTemplates/README.md](PipelineTemplates/README.md) |

## Not included

The repository also has these folders under `SharedResource/`:

| Folder | Purpose |
|---|---|
| `ToolList/` | pbi-tools and Tabular Editor binaries for `Extract-PbixWithPbiTools.ps1` |
| `PBI-Gateway/` | Gateway catalog JSON written by `Get-GatewayCatalog.ps1` |

## Changing shared code

Workspace pipelines only trigger on changes to their own `_Metadata/` folder. After you change anything in `SharedResource/`, run the affected pipelines by hand so they pick up the change.
