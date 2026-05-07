#Requires -Version 4.0

[CmdletBinding()]
param (
    [Parameter(Mandatory)]
    [string]$CsvPath,

    [Parameter(Mandatory)]
    [string]$ExportBasePath,

    [string]$LogPath = ".\MailboxExportLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt",

    [int]$PollIntervalSeconds = 30,

    [int]$TimeoutMinutes = 480
)

# ──────────────────────────────────────────────────────────────────────────────
# LOGGING FUNCTION
# ──────────────────────────────────────────────────────────────────────────────
function Write-Log {
    param (
        [string]$Message,
        [ValidateSet('INFO','SUCCESS','WARNING','ERROR')]
        [string]$Level = 'INFO'
    )
    $ts    = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line  = "[$ts][$Level] $Message"
    $color = switch ($Level) {
        'SUCCESS' { 'Green'  }
        'WARNING' { 'Yellow' }
        'ERROR'   { 'Red'    }
        default   { 'Cyan'   }
    }
    Add-Content -Path $LogPath -Value $line
    Write-Host $line -ForegroundColor $color
}

# ──────────────────────────────────────────────────────────────────────────────
# PREREQUISITE CHECKS
# ──────────────────────────────────────────────────────────────────────────────
Write-Log "===== Mailbox Export Script Started ====="
Write-Log "CSV Path      : $CsvPath"
Write-Log "Export Target : $ExportBasePath"
Write-Log "Log File      : $LogPath"
Write-Log "Poll Interval : ${PollIntervalSeconds}s"
Write-Log "Timeout       : ${TimeoutMinutes} minutes per job"

if (-not (Get-Command New-MailboxExportRequest -ErrorAction SilentlyContinue)) {
    Write-Log "Exchange cmdlets not available. Run this from Exchange Management Shell (EMS)." -Level ERROR
    exit 1
}

if (-not (Test-Path $ExportBasePath)) {
    Write-Log "Export path '$ExportBasePath' is not accessible. Check UNC path and share permissions." -Level ERROR
    exit 1
}

if (-not (Test-Path $CsvPath -PathType Leaf)) {
    Write-Log "CSV file not found: $CsvPath" -Level ERROR
    exit 1
}

# ──────────────────────────────────────────────────────────────────────────────
# LOAD CSV
# ──────────────────────────────────────────────────────────────────────────────
$mailboxList    = Import-Csv -Path $CsvPath
$totalMailboxes = $mailboxList.Count

Write-Log "Loaded $totalMailboxes mailbox(es) from CSV (header row excluded automatically)."

if ($totalMailboxes -eq 0) {
    Write-Log "No mailbox records found in CSV. Exiting." -Level WARNING
    exit 0
}

# ──────────────────────────────────────────────────────────────────────────────
# COUNTERS
# ──────────────────────────────────────────────────────────────────────────────
$successCount = 0
$failCount    = 0
$failedList   = New-Object System.Collections.Generic.List[string]
$index        = 0

# ──────────────────────────────────────────────────────────────────────────────
# MAIN LOOP — one mailbox at a time
# ──────────────────────────────────────────────────────────────────────────────
foreach ($row in $mailboxList) {

    $index++
    $alias       = $row.Alias.Trim()
    $name        = $row.Name.Trim()
    $pstPath     = "$ExportBasePath\$alias.pst"
    $jobName     = "Export_$alias"
    $jobFinished = $false    # ← RESET every iteration so while-loop always runs

    Write-Log "──────────────────────────────────────────────"
    Write-Log "[$index / $totalMailboxes] Processing: $name  |  Alias: $alias"
    Write-Log "  PST destination : $pstPath"

    # Remove any leftover request with the same name
    $oldRequest = Get-MailboxExportRequest -Name $jobName -ErrorAction SilentlyContinue
    if ($oldRequest) {
        Write-Log "  Found existing request '$jobName' — removing it first." -Level WARNING
        Remove-MailboxExportRequest -Identity $oldRequest.Identity -Confirm:$false -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 5
    }

    # Submit the export request
    try {
        $newRequest = New-MailboxExportRequest -Mailbox $alias -Name $jobName -FilePath $pstPath -ErrorAction Stop
        Write-Log "  Export job submitted. RequestGuid: $($newRequest.RequestGuid)"
    }
    catch {
        $errMsg = $_.Exception.Message
        Write-Log "  FAILED to submit export job for '$alias': $errMsg" -Level ERROR
        $failCount++
        $failedList.Add("[$index] $name ($alias) — Submit failed: $errMsg")
        continue   # skip to next mailbox
    }

    # Poll loop — BLOCKS here until job is done or timed out
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $lastPct  = -1

    while (-not $jobFinished) {

        Start-Sleep -Seconds $PollIntervalSeconds

        try {
            $stats = Get-MailboxExportRequestStatistics -Identity "$alias\$jobName" -ErrorAction Stop
        }
        catch {
            Write-Log "  Could not read stats for '$jobName': $($_.Exception.Message)" -Level WARNING
            if ((Get-Date) -ge $deadline) {
                Write-Log "  TIMEOUT while waiting for stats on '$alias'." -Level ERROR
                $failCount++
                $failedList.Add("[$index] $name ($alias) — Timed out (stats unavailable)")
                $jobFinished = $true
            }
            continue
        }

        $currentStatus = $stats.Status
        $currentPct    = $stats.PercentComplete

        if ($currentPct -ne $lastPct) {
            Write-Log "  Status: $currentStatus  |  Progress: $currentPct%"
            $lastPct = $currentPct
        }

        switch ($currentStatus) {
            'Completed' {
                Write-Log "  Export COMPLETED for '$alias'." -Level SUCCESS
                $successCount++
                $jobFinished = $true
            }
            'CompletedWithWarning' {
                Write-Log "  Export completed WITH WARNINGS for '$alias'. Verify PST." -Level WARNING
                $successCount++
                $jobFinished = $true
            }
            'Failed' {
                $reason = $stats.Message
                Write-Log "  Export FAILED for '$alias'. Reason: $reason" -Level ERROR
                $failCount++
                $failedList.Add("[$index] $name ($alias) — Job failed: $reason")
                $jobFinished = $true
            }
            default {
                if ((Get-Date) -ge $deadline) {
                    Write-Log "  TIMEOUT: '$alias' did not finish within $TimeoutMinutes minutes." -Level ERROR
                    $failCount++
                    $failedList.Add("[$index] $name ($alias) — Timed out after $TimeoutMinutes min")
                    $jobFinished = $true
                }
            }
        }

    }   # end while

    # Clean up request from queue
    Remove-MailboxExportRequest -Identity "$alias\$jobName" -Confirm:$false -ErrorAction SilentlyContinue
    Write-Log "  Request '$jobName' removed from queue."

}   # end foreach

# ──────────────────────────────────────────────────────────────────────────────
# SUMMARY
# ──────────────────────────────────────────────────────────────────────────────
Write-Log "=============================="
Write-Log "===== Export Run Complete ====="
Write-Log "  Total in CSV  : $totalMailboxes"
Write-Log "  Succeeded     : $successCount" -Level $(if ($successCount -gt 0) {'SUCCESS'} else {'INFO'})
Write-Log "  Failed        : $failCount"    -Level $(if ($failCount    -gt 0) {'ERROR'}   else {'INFO'})

if ($failedList.Count -gt 0) {
    Write-Log "---- Failed Mailboxes ----" -Level ERROR
    foreach ($entry in $failedList) {
        Write-Log "  $entry" -Level ERROR
    }
}

Write-Log "Log saved to: $(Resolve-Path $LogPath)"
Write-Log "=============================="
