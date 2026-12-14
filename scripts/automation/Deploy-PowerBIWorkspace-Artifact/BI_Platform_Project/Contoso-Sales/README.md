# Contoso-Sales

Example workspace definition. It shows the minimum a workspace needs: a `workspace-config.json` and one members file per environment.

Back to [BI_Platform_Project](../README.md) or the [package README](../../README.md).

## Workspaces this folder creates

| Environment | Workspace name in Power BI | Capacity group |
|---|---|---|
| Sandbox | `Contoso-Sales [Sandbox]` | nonProd |
| Dev | `Contoso-Sales [Dev]` | nonProd |
| Test | `Contoso-Sales [Test]` | nonProd |
| Prod | `Contoso-Sales` | prod |

Both capacity groups point at the same placeholder capacity ID in this package.

## Contents

| Path | What it is |
|---|---|
| [`_Metadata/`](_Metadata/README.md) | `workspace-config.json` and the four `{Environment}-members.json` files |

This package holds no semantic model folders or `pipelines/azure-pipelines.yml` for Contoso-Sales. See [BI_Platform_Project/README.md](../README.md) for what a full workspace folder looks like.
