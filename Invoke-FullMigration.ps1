param([Parameter(Mandatory)][string]$CsvPath)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Import shared config & migration modules
. (Join-Path $PSScriptRoot 'Config.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Folders.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Mail.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Calendar.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Contacts.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Tasks.ps1')
. (Join-Path $PSScriptRoot 'Migrate-Rules.ps1')

# Verify CSV exists
if (!(Test-Path $CsvPath)) {
    throw "CSV not found: $CsvPath"
}

$rows = Import-Csv -Path $CsvPath
if (!$rows -or $rows.Count -eq 0) {
    throw "No data found in CSV file: $CsvPath"
}

Write-Log "Starting migration for $($rows.Count) mailboxes from CSV: $CsvPath"

# Ensure token files exist
if (!(Test-Path $Global:Config.SourceToken) -or !(Test-Path $Global:Config.TargetToken)) {
    Write-Log "Missing token files. Please run Connect-Tenant.ps1 first." 'ERROR'
    throw "Authentication required"
}

# Determine if using app permissions (certificate-based)
$sourceTokenData = Get-Content $Global:Config.SourceToken -Raw | ConvertFrom-Json
$targetTokenData = Get-Content $Global:Config.TargetToken -Raw | ConvertFrom-Json
$useImpersonation = ($sourceTokenData.token_type -eq "app_only" -and $targetTokenData.token_type -eq "app_only")

if ($useImpersonation) {
    Write-Log "Using App Permissions with impersonation" 'INFO'
} else {
    Write-Log "Using Delegated Permissions (ensure authenticated user has mailbox access)" 'WARN'
}

$successCount = 0
$errorCount = 0

foreach ($row in $rows) {
    $srcUpn = $row.Source.Trim()
    $tgtUpn = $row.Target.Trim()

    if ([string]::IsNullOrEmpty($srcUpn) -or [string]::IsNullOrEmpty($tgtUpn)) {
        Write-Log "Skipping row with empty source or target UPN" 'WARN'
        continue
    }

    Write-Log "=== Starting Migration: $srcUpn -> $tgtUpn ===" 'INFO'

    try {
        # Create EWS services with/without impersonation
        if ($useImpersonation) {
            $SrcSvc = New-EwsService -TokenFile $Global:Config.SourceToken -ImpersonateUser $srcUpn
            $TgtSvc = New-EwsService -TokenFile $Global:Config.TargetToken -ImpersonateUser $tgtUpn
        } else {
            $SrcSvc = New-EwsService -TokenFile $Global:Config.SourceToken
            $TgtSvc = New-EwsService -TokenFile $Global:Config.TargetToken
        }

        # Step 1: Sync folder structure
        Write-Log "Step 1: Syncing folder structure"
        $srcRoot = [Microsoft.Exchange.WebServices.Data.FolderId]::new(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot)
        $tgtRoot = [Microsoft.Exchange.WebServices.Data.FolderId]::new(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot)
        Sync-FolderTree -Src $SrcSvc -Tgt $TgtSvc -SrcRoot $srcRoot -TgtRoot $tgtRoot

        # Step 2: Migrate email
        Write-Log "Step 2: Migrating email"
        Migrate-MailboxItems -Src $SrcSvc -Tgt $TgtSvc

        # Step 3: Migrate calendar
        Write-Log "Step 3: Migrating calendar"
        Migrate-Calendar -Src $SrcSvc -Tgt $TgtSvc

        # Step 4: Migrate contacts
        Write-Log "Step 4: Migrating contacts"
        Migrate-Contacts -Src $SrcSvc -Tgt $TgtSvc

        # Step 5: Migrate tasks
        Write-Log "Step 5: Migrating tasks"
        Migrate-Tasks -Src $SrcSvc -Tgt $TgtSvc

        # Step 6: Migrate rules
        Write-Log "Step 6: Migrating rules (best effort)"
        Migrate-Rules -Src $SrcSvc -Tgt $TgtSvc

        Write-Log "=== Migration COMPLETED: $srcUpn -> $tgtUpn ===" 'INFO'
        $successCount++
    }
    catch {
        Write-Log "=== Migration FAILED: $srcUpn -> $tgtUpn ===" 'ERROR'
        Write-Log "Error: $($_.Exception.Message)" 'ERROR'
        $errorCount++
        continue
    }

    Start-Sleep -Seconds 2  # avoid throttling
}

# Final summary
Write-Log "===== MIGRATION SUMMARY ====="
Write-Log "Total mailboxes: $($rows.Count)"
Write-Log "Successful: $successCount"
Write-Log "Failed: $errorCount"

if ($errorCount -eq 0) {
    Write-Log "All migrations completed successfully!" 'INFO'
    Write-Host "✅ All $successCount mailboxes migrated successfully!" -ForegroundColor Green
} else {
    Write-Log "Migration completed with $errorCount errors. Check logs for details." 'WARN'
    Write-Host "⚠️ $successCount successful, $errorCount failed. Check logs for details." -ForegroundColor Yellow
}

Write-Host "Migration process finished. Logs in: $($Global:Config.LogDir)" -ForegroundColor Cyan
