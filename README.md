# Azure Deleted VM in Backup Report

PowerShell script that finds **backup items in Recovery Services Vaults whose source VM has been deleted** (orphaned backups) and exports them to Excel (.xlsx) and/or CSV.

The script is **read-only**: it only uses `Get-` cmdlets and never changes or deletes anything in Azure.

## Report columns
VMName, VMResourceGroup, VMSubscriptionId, VMSubscriptionName, VaultName, VaultResourceGroup, VaultSubscriptionName, ProtectionState, ProtectionStatus, LastBackupStatus, LastBackupTime, DaysSinceLastBackup, PolicyName, DeleteState

## Prerequisites
- PowerShell 7 or Windows PowerShell
- Az module: `Install-Module -Name Az -AllowClobber -Force`
- Reader on the VMs and Backup Reader on the vaults
- `ImportExcel` module (installed automatically for the current user; falls back to CSV if unavailable)

## Usage
```powershell
# Pick subscription(s) from a grid
.\azure_deletedvm_in_backup.ps1 -TenantId "<tenant-id>"

# All subscriptions
.\azure_deletedvm_in_backup.ps1 -AllSubscriptions -TenantId "<tenant-id>"

# Specific subscriptions, Excel + CSV
.\azure_deletedvm_in_backup.ps1 -SubscriptionId "<id1>","<id2>" -Format Both
```

| Parameter | Description |
|---|---|
| `-TenantId` | Tenant to sign in to (useful with MFA / conditional access) |
| `-SubscriptionId` | One or more subscription IDs to scan |
| `-AllSubscriptions` | Scan every enabled subscription |
| `-OutputFolder` | Output folder (default: script folder) |
| `-Format` | `Excel` (default), `Csv` or `Both` |

Reports are saved as `DeletedVM_BackupReport_<yyyyMMdd_HHmmss>.xlsx`.

## Notes
- VMs are matched by full resource ID (not name only).
- Backup items for VMs in subscriptions that were not scanned are skipped (with a warning), since the script cannot tell whether those VMs exist.
- Restore Point Collections in `AzureBackupRG_*` resource groups are not covered.
