# stale_list_check.ps1
# 打開健保附件工具時自動檢查 (2026-12-28, the clinic: 「可否自動檢查提醒助理需要重新產生上傳清單」).
# Counts the visits whose upload list was made BEFORE the chart text was written: the chart is
# new, the list's copy is old, so the list has to be made again. Reads only. Which visits and why:
# the 「病歷更動清單」 page (Get-ChartChangeList in chart_changes.ps1 -- the same list, so the numbers agree).
#
# Run by the launcher (32-bit PowerShell). Output: ##stalemonths and ##stale (Write-StaleCount)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
try {
    . "$PSScriptRoot\site_config.ps1"
    Assert-CooperReachable
    foreach ($f in 'dbflib', 'fastdbf', 'cooper_list_make', 'xray_finding_check', 'cooper_chart_write') { . "$PSScriptRoot\$f.ps1" }
    [void](Sync-ChartChanges)
    Write-StaleCount @(Get-ChartChangeList)
} catch { Write-Host "上傳清單的檢查沒有完成（不影響使用）：$($_.Exception.Message)"; exit 1 }
