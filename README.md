# Azure Deleted VM in Backup Report

A read-only PowerShell script that finds **orphaned Azure VM backups**: backup items in Recovery Services Vaults whose source VM has already been deleted. The result is an Excel (or CSV) report you can use to clean up and cut cost.

---

## Why this is useful

When an Azure VM is deleted, its backup does **not** go away automatically. The backup item stays in the Recovery Services Vault, with its recovery points, until someone stops protection and deletes the data. Over time this causes:

| Problem | Impact |
|---|---|
| **Unnecessary cost** | Recovery points keep consuming backup storage, and items that are still protected can also carry a per-instance protection fee. |
| **Clutter and risk** | Vaults fill up with items nobody owns, which makes real backup health harder to see and review. |
| **Failed or stuck jobs** | Items for deleted VMs can sit in error or pending states and add noise to backup alerts. |
| **No visibility** | The portal has no built-in view of "backups whose VM no longer exists". Finding them manually means checking every vault and every item. |

This script gives you that list in one run, across one or many subscriptions, with the details needed to decide what to do with each item.

> The script only **reports**. It never stops protection or deletes data. Cleanup is a deliberate manual step.

---

## What it does

1. Signs in to Azure and lets you pick one or more subscriptions.
2. Collects every existing VM across the selected subscriptions.
3. Reads every backup item in every Recovery Services Vault in those subscriptions.
4. Reports the backup items whose VM (matched by **full resource ID**) no longer exists.
5. Exports the result to a timestamped Excel file (and/or CSV) and prints a summary.

---

## Report columns

| Column | Meaning | Why it matters |
|---|---|---|
| `VMName` | Name of the deleted VM | Identifies the orphan |
| `VMResourceGroup` | Resource group the VM used to be in | Helps find the owner/team |
| `VMSubscriptionId` / `VMSubscriptionName` | Subscription of the deleted VM | Readable subscription name as well as the ID |
| `VaultName` | Vault holding the backup | Where to go to clean it up |
| `VaultResourceGroup` | Resource group of that vault | Needed to locate the vault |
| `VaultSubscriptionName` | Subscription of the vault | Vault may differ from the VM's subscription |
| `ProtectionState` | `Protected`, `ProtectionStopped`, `IRPending`, ... | Shows whether anyone has already acted |
| `ProtectionStatus` | Health of the item | Highlights unhealthy items |
| `LastBackupStatus` | Result of the last backup job | Completed / Failed |
| `LastBackupTime` | When the last backup ran | Approximates when the VM was deleted |
| `DaysSinceLastBackup` | Age of the last backup | Quick way to prioritise old orphans |
| `PolicyName` | Backup policy applied | Shows retention rules (blank if protection was stopped) |
| `DeleteState` | Soft-delete state of the item | Shows items already pending deletion |

### Understanding the protection states

| State | What it usually means for a deleted VM | Suggested follow-up |
|---|---|---|
| **Protected** | Nobody stopped the backup after the VM was deleted. Still scheduled, still holds recovery points. | Highest priority: review, then stop protection and delete data if no longer needed |
| **ProtectionStopped** | Protection was stopped but the backup data was kept. | Delete the retained data once retention requirements are met |
| **IRPending** | The initial backup never completed. Last backup time is blank. | Usually safe to remove, as it holds little or no data |
| **ProtectionError** / unhealthy | Backups are failing. | Review and remove if the VM is confirmed deleted |

---

## Why this version is better than a simple name check

- **Matches by full VM resource ID**, not just name. A name-only check can miss an orphaned backup when another VM with the same name exists in a different resource group.
- **Multiple subscriptions in one run**, with all VMs collected first so a vault in one subscription protecting a VM in another is not wrongly reported.
- **Actionable detail** (vault, state, last backup, policy) instead of just a VM name.
- **Excel output** with a filterable table and frozen header, ready to share.
- **Timestamped file names**, so earlier reports are never overwritten.
- **Resilient**: a vault or subscription that fails is skipped with a warning instead of stopping the whole run.
- **No hardcoded subscription or tenant IDs.**

---

## Prerequisites

- PowerShell 7 or Windows PowerShell
- Az module: `Install-Module -Name Az -AllowClobber -Force`
- `ImportExcel` module (installed automatically for the current user; the script falls back to CSV if it can't be installed)
- Permissions: **Reader** on the subscriptions (to list VMs) and **Backup Reader** on the vaults

---

## Usage

```powershell
# Pick subscription(s) from a grid (Ctrl+click for several)
.\azure_deletedvm_in_backup.ps1 -TenantId "<tenant-id>"

# Scan every enabled subscription
.\azure_deletedvm_in_backup.ps1 -AllSubscriptions -TenantId "<tenant-id>"

# Specific subscriptions, Excel + CSV
.\azure_deletedvm_in_backup.ps1 -SubscriptionId "<id1>","<id2>" -Format Both
```

| Parameter | Description |
|---|---|
| `-TenantId` | Tenant to sign in to (useful with MFA / conditional access) |
| `-SubscriptionId` | One or more subscription IDs to scan |
| `-AllSubscriptions` | Scan every enabled subscription |
| `-OutputFolder` | Output folder (default: the script folder) |
| `-Format` | `Excel` (default), `Csv` or `Both` |

Reports are saved as `DeletedVM_BackupReport_<yyyyMMdd_HHmmss>.xlsx`. If nothing is found, no file is created.

> `Out-GridView` needs a Windows desktop session. In Cloud Shell, Linux or macOS, use `-SubscriptionId` or `-AllSubscriptions` instead.

---

## Suggested clean-up workflow

1. Run the script and open the report.
2. Spot-check a few items in the portal: **Recovery Services vault → Backup items → Azure Virtual Machine**.
3. Sort by `ProtectionState` and `DaysSinceLastBackup` to find the oldest unhandled items.
4. Confirm with the owning team (use `VMResourceGroup` and the subscription) that the VM is really gone and the data is not needed.
5. Stop protection and delete the backup data according to your retention policy.
6. Re-run the script later to confirm the list has shrunk.

---

## Limitations

- **Read-only.** It reports but does not remediate.
- Backup items for VMs in subscriptions that were **not scanned** are skipped (with a warning), because the script can't tell whether those VMs still exist.
- **Restore Point Collections** in `AzureBackupRG_*` resource groups (instant-recovery snapshots) are not covered. Leftover empty collections have little cost, but are not listed.
- Only **Azure VM** backup items are checked, not SQL in VM, Azure Files or other workloads.
- Cost impact is indicative. Check Azure Cost Management and the Azure Backup pricing page for actual figures.

---

## Safety

The script uses only `Get-` cmdlets plus `Set-AzContext` (which just changes which subscription your PowerShell session points to). Nothing in Azure is created, modified or deleted.
