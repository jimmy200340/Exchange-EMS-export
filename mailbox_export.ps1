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

# ── 強化版 Poll loop ──
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $lastPct  = -1

    while (-not $jobFinished) {

        Start-Sleep -Seconds $PollIntervalSeconds

        $currentStatus = $null
        $currentPct    = 0

        try {
            # 嘗試抓取詳細統計
            $stats = Get-MailboxExportRequestStatistics -Identity "$alias\$jobName" -ErrorAction Stop
            $currentStatus = $stats.Status
            $currentPct    = $stats.PercentComplete
        }
        catch {
            # 如果抓不到詳細統計，嘗試抓取「基本要求狀態」作為備案
            Write-Log "  無法取得詳細統計，嘗試抓取基本狀態..." -Level WARNING
            $basicRequest = Get-MailboxExportRequest -Identity "$alias\$jobName" -ErrorAction SilentlyContinue
            
            if ($basicRequest) {
                $currentStatus = $basicRequest.Status
                # 基本狀態沒有 PercentComplete，我們假設如果已完成就是 100
                if ($currentStatus -eq 'Completed') { $currentPct = 100 }
            }
            else {
                # 連基本狀態都抓不到，可能是任務已被意外移除
                Write-Log "  找不到匯出要求，可能已遺失。" -Level ERROR
                $jobFinished = $true
                continue
            }
        }

        # 顯示進度
        if ($currentPct -ne $lastPct) {
            Write-Log "  Status: $currentStatus  |  Progress: $currentPct%"
            $lastPct = $currentPct
        }

        # 判斷是否結束
        switch ($currentStatus) {
            'Completed' {
                Write-Log "  Export COMPLETED for '$alias'." -Level SUCCESS
                $successCount++
                $jobFinished = $true
            }
            'CompletedWithWarning' {
                Write-Log "  Export completed WITH WARNINGS for '$alias'." -Level WARNING
                $successCount++
                $jobFinished = $true
            }
            'Failed' {
                Write-Log "  Export FAILED for '$alias'." -Level ERROR
                $failCount++
                $failedList.Add("[$index] $name ($alias) — Job failed")
                $jobFinished = $true
            }
            default {
                if ((Get-Date) -ge $deadline) {
                    Write-Log "  TIMEOUT: 任務超時。" -Level ERROR
                    $failCount++
                    $failedList.Add("[$index] $name ($alias) — Timed out")
                    $jobFinished = $true
                }
            }
        }

    }   # end while  # end while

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
