# BI_Platform_Project

Holds one folder per Power BI workspace. Each workspace folder has a `_Metadata/` folder that says what the workspace is called in each environment, which capacity it uses and who has access.

Back to the [package README](../README.md).

## In this package

| Folder | What it is |
|---|---|
| [`Contoso-Sales/`](Contoso-Sales/README.md) | Example workspace, deployed as `Contoso-Sales` in Prod and `Contoso-Sales [Dev]`, `[Test]` and `[Sandbox]` elsewhere |

## In a full repository

A workspace folder in the repository also holds:

```
BI_Platform_Project/
└── {WorkspaceName}/
    ├── _Metadata/                  Workspace config and members (included here for Contoso-Sales)
    ├── pipelines/
    │   └── azure-pipelines.yml     Workspace deploy pipeline, made from workspace-pipeline-template.yml
    └── {SemanticModelName}/        One folder per semantic model
        ├── Source/                 The .pbix (or .bim) file
        ├── _Metadata/              Model config, parameters, refresh, permissions, gateway
        └── pipelines/
            └── azure-pipelines.yml Model deploy pipeline
```

In the February 2026 version of the project, which the pipeline templates in this package come from, this folder is `PowerBI-Deployment/01-PowerBI-Artifacts/`.

## Adding a workspace

1. Run `SharedResource/Scripts/New-WorkspaceStructure.ps1 -WorkspaceName "Contoso-Finance"`, or run `SharedResource/Scripts/Export-PowerBIWorkspacesForMigration.ps1` to generate folders for workspaces that already exist.
2. Edit the new folder's `_Metadata/` files. See [Contoso-Sales/_Metadata/README.md](Contoso-Sales/_Metadata/README.md) for the fields.
3. Commit. `Create-MissingPipelines.ps1` registers the workspace's pipeline on its next run.

## Adding a semantic model

1. Run `SharedResource/Scripts/New-SemanticModelStructure.ps1 -WorkspaceName "Contoso-Finance" -SemanticModelName "SalesAnalytics"`.
2. Put the `.pbix` in `Source/`.
3. Review every generated file in the model's `_Metadata/`. The fields are described in [SharedResource/Modules/README.md](../SharedResource/Modules/README.md).
