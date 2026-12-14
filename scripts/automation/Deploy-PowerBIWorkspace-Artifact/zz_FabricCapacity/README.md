# zz_FabricCapacity

Says which Azure capacity backs the Prod and NonProd workspaces, and whether the pipelines may pause it. Pausing a Fabric capacity between deployments stops it billing while idle.

Back to the [package README](../README.md).

## Files

| File | Read by |
|---|---|
| `capacity-config.json` | `Set-FabricCapacityState.ps1`, `Set-FabricCapacityState-REST.ps1`, `Extract-PbixWithPbiTools.ps1` |

## `capacity-config.json`

| Field | Meaning |
|---|---|
| `capacities[].name` | `Prod` or `NonProd` |
| `premiumCapacityId` | Capacity ID. Placeholder in this package. |
| `resourceGroupName` | Azure resource group of the capacity. Placeholder (`rg-fabric-bi-001`). |
| `capacityName` | Azure resource name of the capacity. Placeholder (`fabriccapbi01`). |
| `alwaysUpCapacity` | `true` skips pause and resume for this capacity |

## How the scripts find the capacity

1. Read the environment's group from `capacity.environmentMapping` in the workspace's `workspace-config.json`, for example `Dev` maps to `nonProd`.
2. Find the entry in `capacities` whose `name` matches that group, ignoring case.
3. Pause or resume the Azure resource named by `resourceGroupName` and `capacityName`.

## Which capacities can be paused

| SKU | Pause and resume |
|---|---|
| Microsoft Fabric (F) | Yes, through `Az.Fabric` or the Fabric REST API |
| Power BI Embedded (A) | Yes, through `Az.PowerBIEmbedded` or the REST API |
| Power BI Premium (P, EM) | No. These run all the time. Leave `resourceGroupName` and `capacityName` empty. |
