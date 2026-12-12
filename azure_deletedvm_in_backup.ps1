<#
.SYNOPSIS
    Reports Azure VM backup items whose VM has been deleted (orphaned backups).

.DESCRIPTION
    Scans the selected subscription(s), finds Recovery Services Vault backup items
    whose source VM no longer exists, and exports them to Excel (.xlsx) and/or CSV.
    The script is READ-ONLY: it never changes or deletes anything in Azure.

    Output columns:
      VMName, VMResourceGroup, VMSubscriptionId, VMSubscriptionName,
      VaultName, VaultResourceGroup, VaultSubscriptionName,
      ProtectionState, ProtectionStatus, LastBackupStatus,
      LastBackupTime, DaysSinceLastBackup, PolicyName, DeleteState

.PARAMETER TenantId
    Optional. Tenant to sign in to (needed when MFA / conditional access asks for it).

.PARAMETER SubscriptionId
    Optional. One or more subscription IDs to scan.

.PARAMETER AllSubscriptions
    Scan every enabled subscription the account can see.

.PARAMETER OutputFolder
    Folder for the report. Defaults to the script folder (or current folder).

.PARAMETER Format
    Excel (default), Csv, or Both.

.EXAMPLE
    .\azure_deletedvm_in_backup.ps1
    Prompts for subscriptions (multi-select grid) and writes an Excel report.

.EXAMPLE
    .\azure_deletedvm_in_backup.ps1 -AllSubscriptions -TenantId "<tenant-id>"

.EXAMPLE
    .\azure_deletedvm_in_backup.ps1 -SubscriptionId "<sub-id-1>","<sub-id-2>" -Format Both
#>
[CmdletBinding()]
param(
    [string]$TenantId,
    [string[]]$SubscriptionId,
    [switch]$AllSubscriptions,
    [string]$OutputFolder,
    [ValidateSet('Excel', 'Csv', 'Both')]
    [string]$Format = 'Excel'
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- Output folder
if (-not $OutputFolder) {
    $OutputFolder = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
}
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}

# ---------------------------------------------------------------- Sign in
if (-not (Get-AzContext)) {
    if ($TenantId) { Connect-AzAccount -TenantId $TenantId | Out-Null }
    else           { Connect-AzAccount | Out-Null }
}

# ---------------------------------------------------------------- Choose subscriptions
$subParams = @{}
if ($TenantId) { $subParams['TenantId'] = $TenantId }

$allSubs = @(Get-AzSubscription @subParams | Where-Object { $_.State -eq 'Enabled' })
if ($allSubs.Count -eq 0) { throw "No enabled subscriptions found for this account." }

if ($SubscriptionId) {
    $targetSubs = @($allSubs | Where-Object { $SubscriptionId -contains $_.Id })
}
elseif ($AllSubscriptions) {
    $targetSubs = $allSubs
}
elseif (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
    $targetSubs = @($allSubs | Select-Object Name, Id, TenantId |
        Out-GridView -Title "Select subscription(s) to run (Ctrl+click for multiple):" -OutputMode Multiple)
}
else {
    $currentSubId = (Get-AzContext).Subscription.Id
    $targetSubs = @($allSubs | Where-Object { $_.Id -eq $currentSubId })
    Write-Host "Out-GridView not available - using current subscription. Use -SubscriptionId or -AllSubscriptions to choose."
}

if ($targetSubs.Count -eq 0) { throw "No subscription selected." }

# Subscription id -> name lookup
$subNames = @{}
foreach ($s in $allSubs) { $subNames[$s.Id.ToLowerInvariant()] = $s.Name }

# ---------------------------------------------------------------- Pass 1: collect all existing VMs
# All VMs from ALL selected subscriptions are collected first, so a vault in one
# subscription protecting a VM in another subscription is not wrongly reported.
$vmIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$scannedSubIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$scannedSubs = @()

foreach ($sub in $targetSubs) {
    Write-Host "Reading VMs in subscription: $($sub.Name)"
    try {
        Set-AzContext -SubscriptionId $sub.Id -TenantId $sub.TenantId | Out-Null
        Get-AzVM | ForEach-Object { [void]$vmIds.Add($_.Id) }
        [void]$scannedSubIds.Add($sub.Id)
        $scannedSubs += $sub
    }
    catch {
        Write-Warning "Skipping subscription '$($sub.Name)': $($_.Exception.Message)"
    }
}

if ($scannedSubs.Count -eq 0) { throw "None of the selected subscriptions could be read." }

# ---------------------------------------------------------------- Pass 2: check vault backup items
$results = New-Object System.Collections.Generic.List[object]
$skippedOtherSub = 0
$nowUtc = (Get-Date).ToUniversalTime()

foreach ($sub in $scannedSubs) {
    Write-Host "Checking vaults in subscription: $($sub.Name)"
    try {
        Set-AzContext -SubscriptionId $sub.Id -TenantId $sub.TenantId | Out-Null
        $vaults = @(Get-AzRecoveryServicesVault)
    }
    catch {
        Write-Warning "Could not list vaults in '$($sub.Name)': $($_.Exception.Message)"
        continue
    }

    foreach ($vault in $vaults) {
        try {
            $items = @(Get-AzRecoveryServicesBackupItem -BackupManagementType AzureVM `
                        -WorkloadType AzureVM -VaultId $vault.ID)
        }
        catch {
            Write-Warning "Could not read backup items in vault '$($vault.Name)': $($_.Exception.Message)"
            continue
        }

        foreach ($item in $items) {
            $vmResId = $item.VirtualMachineId
            if ([string]::IsNullOrWhiteSpace($vmResId)) { continue }

            if ($vmResId -notmatch '(?i)^/subscriptions/([^/]+)/resourcegroups/([^/]+)/providers/microsoft\.compute/virtualmachines/([^/]+)$') {
                continue
            }
            $vmSubId = $Matches[1]
            $vmRg    = $Matches[2]
            $vmName  = $Matches[3]

            # VM lives in a subscription we did not scan -> cannot tell if it is deleted
            if (-not $scannedSubIds.Contains($vmSubId)) { $skippedOtherSub++; continue }

            # VM still exists -> not orphaned
            if ($vmIds.Contains($vmResId)) { continue }

            $lastBackup = $item.LastBackupTime
            # Azure returns a placeholder date (0001/2001-01-01) when no backup ever completed
            if ($lastBackup -and $lastBackup.Year -le 2001) { $lastBackup = $null }
            $daysSince = $null
            if ($lastBackup) { $daysSince = [int]($nowUtc - $lastBackup.ToUniversalTime()).TotalDays }

            $vmSubName = $subNames[$vmSubId.ToLowerInvariant()]

            $results.Add([PSCustomObject][ordered]@{
                VMName                = $vmName
                VMResourceGroup       = $vmRg
                VMSubscriptionId      = $vmSubId
                VMSubscriptionName    = $vmSubName
                VaultName             = $vault.Name
                VaultResourceGroup    = $vault.ResourceGroupName
                VaultSubscriptionName = $sub.Name
                ProtectionState       = $item.ProtectionState
                ProtectionStatus      = $item.ProtectionStatus
                LastBackupStatus      = $item.LastBackupStatus
                LastBackupTime        = $lastBackup
                DaysSinceLastBackup   = $daysSince
                PolicyName            = $item.ProtectionPolicyName
                DeleteState           = $item.DeleteState
            })
        }
    }
}

if ($skippedOtherSub -gt 0) {
    Write-Warning "$skippedOtherSub backup item(s) belong to VMs in subscriptions that were not scanned and were left out. Include those subscriptions to check them."
}

# ---------------------------------------------------------------- Export
if ($results.Count -eq 0) {
    Write-Host "No backup items for deleted VMs were found. No report file created."
    return
}

$sorted = $results | Sort-Object VMSubscriptionName, VaultName, VMName
$stamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
$base   = Join-Path $OutputFolder "DeletedVM_BackupReport_$stamp"

$doExcel = $Format -in @('Excel', 'Both')
$doCsv   = $Format -in @('Csv', 'Both')

if ($doExcel) {
    try {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            Write-Host "Installing ImportExcel module (current user)..."
            Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber
        }
        Import-Module ImportExcel
        $sorted | Export-Excel -Path "$base.xlsx" -WorksheetName 'DeletedVM_Backups' `
            -TableName 'DeletedVMBackups' -TableStyle Medium2 -AutoSize -FreezeTopRow
        Write-Host "Excel report: $base.xlsx"
    }
    catch {
        Write-Warning "Excel export failed ($($_.Exception.Message)). Falling back to CSV."
        $doCsv = $true
    }
}

if ($doCsv) {
    $sorted | Export-Csv -Path "$base.csv" -NoTypeInformation -Encoding UTF8 -Force
    Write-Host "CSV report: $base.csv"
}

# ---------------------------------------------------------------- Summary
Write-Host ""
Write-Host "Backup items for deleted VMs: $($sorted.Count)"
$sorted | Group-Object ProtectionState | Sort-Object Count -Descending |
    ForEach-Object { Write-Host ("  {0,-20} {1}" -f $_.Name, $_.Count) }
