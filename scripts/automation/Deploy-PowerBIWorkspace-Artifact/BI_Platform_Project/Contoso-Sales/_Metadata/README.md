# Contoso-Sales/_Metadata

Configuration for the Contoso-Sales workspace. `WorkspaceManager` reads these files to create the workspace in each environment, assign capacity and add members. The capacity scripts read `workspace-config.json` to find which capacity to pause or resume.

Back to [Contoso-Sales](../README.md) or the [package README](../../../README.md).

## Files

| File | Read by | Purpose |
|---|---|---|
| `workspace-config.json` | `Read-WorkspaceConfig`, `Set-FabricCapacityState*.ps1` | Workspace names, environments, capacity mapping |
| `Sandbox-members.json` | `Add-WorkspaceMembers` | Access in Sandbox |
| `Dev-members.json` | `Add-WorkspaceMembers` | Access in Dev |
| `Test-members.json` | `Add-WorkspaceMembers` | Access in Test |
| `Prod-members.json` | `Add-WorkspaceMembers` | Access in Prod |

## `workspace-config.json`

| Field | Meaning |
|---|---|
| `namingConvention.format` | Workspace name in each environment. Prod has no suffix: `Contoso-Sales`. The others get one: `Contoso-Sales [Dev]`. |
| `workspaceName` | Base name, also the folder name |
| `type` | Workspace type label (`dataset` here) |
| `description`, `displayName` | Shown in Power BI |
| `environments` | Which environments get a workspace |
| `capacity.environmentMapping` | Maps each environment to `prod` or `nonProd` |
| `capacity.prod.premiumCapacityId`, `capacity.nonProd.premiumCapacityId` | Capacity ID assigned to the workspace. Placeholder in this package. |

`environmentMapping` values must match a `name` in [`zz_FabricCapacity/capacity-config.json`](../../../zz_FabricCapacity/README.md), ignoring case, for pause and resume to work.

## `{Environment}-members.json`

```json
{
  "environment": "Dev",
  "members": [
    { "name": "workspace.admin@example.com", "roles": "Admin" }
  ]
}
```

| Field | Meaning |
|---|---|
| `environment` | Sandbox, Dev, Test or Prod |
| `members[].name` | User email or UPN. `Add-WorkspaceMembers` sends it as the email address. |
| `members[].roles` | `Admin`, `Member`, `Contributor` or `Viewer` |
| `_roleDefinitions` | Notes on what each role can do. No script reads it. |

The email in this package is a placeholder. Replace it with real users before deploying.
