# cleanup_old_files.ps1
# Clears what the tool leaves on this PC once it is older than a number of days
# (2026-12-05, the clinic asked whether the program keeps its own copies of
# films and photos and whether they can be cleared regularly: 「都留90天後自動清除」).
# Runs by itself whenever the tool is used -- at the start of a search for films
# (run_attachment_review.ps1), of the finding page (finding_server.ps1), of the
# perio form page (perio_server.ps1) and of the finding list
# (xray_finding_check.ps1, when run by itself) -- so no scheduled task is needed.
#
# What goes, when both its created and its last-written time are older than
# the limit (a copy keeps its source's written time, so both are looked at):
#   xray_staging\<year>\...      films exported from Dimaxis / EzDent-i for the review page
#   xray_staging\_edited\...     turned copies of those
#   xray_staging\finding_films   films for the finding page and the 抽審 page
#   xray_staging\perio_pano      panos for the perio form page
#   xray_staging\finding_practice  the practice copy of the chart table (made new at each practice start)
#   xray_staging\*.csv           the lists a search wrote
#   finding_reports\*.html       the 「X 光 finding 還沒填」 lists
#   finding_reports\write_log\*.jsonl  what the finding page wrote into charts (old and new text),
#                                by the month file's last write -- the clinic chose 90 days for this too
#   review_tool.html, review_session.json, 待確認清單_*.md   the last review, if the tool has not been used since
# Everything here can be made again from Dimaxis, EzDent-i and Cooper, except the
# write log, which is the only record of what a chart line held before the tool wrote it.
#
# Not touched: anything in Cooper (the attachments themselves), the camera
# folders, the shared folders (AI readings, perio charts, 考評表), cooper_backup
# and update_backup (they have their own rules), xray_staging\video_films.
#
# The limit: attachment_settings.json "cleanupKeepDays" (per PC), 90 if not set, 0 = never clear.
#   powershell -ExecutionPolicy Bypass -File .\cleanup_old_files.ps1 [-Days 90] [-WhatIf]

# The other scripts run it as  & cleanup_old_files.ps1 -Auto  (its own scope: dot-sourcing a
# script with parameters would overwrite the caller's $Days and $Root). -Auto: one line, and
# only when something was cleared; never an error.
param([string]$Root = $PSScriptRoot, [int]$Days = -1, [switch]$WhatIf, [switch]$Auto)

function Get-CleanupKeepDays([string]$Root = $PSScriptRoot) {
    $path = Join-Path $Root 'attachment_settings.json'
    if (Test-Path -LiteralPath $path) {
        try { $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ($s.PSObject.Properties['cleanupKeepDays']) { return [int]$s.cleanupKeepDays } } catch {}
    }
    return 90
}

function Remove-OldToolFiles {
    param([string]$Root = $PSScriptRoot, [int]$Days = -1, [switch]$WhatIf)
    if ($Days -lt 0) { $Days = Get-CleanupKeepDays $Root }
    $result = [pscustomobject]@{ Days = $Days; Files = 0; Bytes = [long]0; Failed = 0 }
    if ($Days -le 0) { return $result }
    $cut = (Get-Date).AddDays(-$Days)
    $old = { param($f) $f.LastWriteTime -lt $cut -and $f.CreationTime -lt $cut }
    $targets = New-Object System.Collections.ArrayList
    $staging = Join-Path $Root 'xray_staging'
    if (Test-Path -LiteralPath $staging) {
        foreach ($d in (Get-ChildItem -LiteralPath $staging -Directory -ErrorAction SilentlyContinue)) {
            if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
            if ($d.Name -notmatch '^(\d{3}|_edited|finding_films|perio_pano|finding_practice)$') { continue }
            foreach ($f in (Get-ChildItem -LiteralPath $d.FullName -Recurse -File -ErrorAction SilentlyContinue)) { if (& $old $f) { [void]$targets.Add($f) } }
        }
        foreach ($f in (Get-ChildItem -LiteralPath $staging -File -Filter *.csv -ErrorAction SilentlyContinue)) { if (& $old $f) { [void]$targets.Add($f) } }
    }
    $reports = Join-Path $Root 'finding_reports'
    if (Test-Path -LiteralPath $reports) {
        foreach ($f in (Get-ChildItem -LiteralPath $reports -File -Filter *.html -ErrorAction SilentlyContinue)) { if (& $old $f) { [void]$targets.Add($f) } }
        $log = Join-Path $reports 'write_log'
        if (Test-Path -LiteralPath $log) { foreach ($f in (Get-ChildItem -LiteralPath $log -File -Filter *.jsonl -ErrorAction SilentlyContinue)) { if (& $old $f) { [void]$targets.Add($f) } } }
    }
    foreach ($f in (Get-ChildItem -LiteralPath $Root -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -in 'review_tool.html', 'review_session.json' -or $_.Name -like '待確認清單_*.md' })) { if (& $old $f) { [void]$targets.Add($f) } }

    foreach ($f in $targets) {
        if ($WhatIf) { $result.Files++; $result.Bytes += $f.Length; continue }
        try { $len = $f.Length; Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop; $result.Files++; $result.Bytes += $len } catch { $result.Failed++ }
    }
    # Folders this left empty (deepest first); the fixed ones stay.
    if (-not $WhatIf -and (Test-Path -LiteralPath $staging)) {
        foreach ($d in (Get-ChildItem -LiteralPath $staging -Recurse -Directory -ErrorAction SilentlyContinue | Sort-Object { $_.FullName.Length } -Descending)) {
            if ($d.FullName -match '\\(video_films)(\\|$)') { continue }
            if (@(Get-ChildItem -LiteralPath $d.FullName -Force -ErrorAction SilentlyContinue).Count -eq 0) { try { Remove-Item -LiteralPath $d.FullName -Force -ErrorAction Stop } catch {} }
        }
    }
    return $result
}

# One line for the run's messages; never stops the caller.
function Invoke-ToolCleanup([string]$Root = $PSScriptRoot) {
    try {
        $r = Remove-OldToolFiles -Root $Root
        if ($r.Files -or $r.Failed) { Write-Host ("自動清理：清掉 {0} 個超過 {1} 天的暫存檔（{2:N1} MB）{3}" -f $r.Files, $r.Days, ($r.Bytes / 1MB), $(if ($r.Failed) { "，另有 $($r.Failed) 個清不掉（可能正在使用）" } else { '' })) }
    } catch { Write-Host "自動清理沒有完成（不影響使用）：$($_.Exception.Message)" }
}

if ($MyInvocation.InvocationName -ne '.' -and $Auto) { Invoke-ToolCleanup $Root }
elseif ($MyInvocation.InvocationName -ne '.') {
    [Console]::OutputEncoding = [Text.Encoding]::UTF8
    $r = Remove-OldToolFiles -Root $Root -Days $Days -WhatIf:$WhatIf
    if ($r.Days -le 0) { Write-Host '自動清理已關閉（cleanupKeepDays = 0）。' }
    else { Write-Host ("{0} {1} 個超過 {2} 天的檔案（{3:N1} MB）{4}" -f $(if ($WhatIf) { '會清掉' } else { '已清掉' }), $r.Files, $r.Days, ($r.Bytes / 1MB), $(if ($r.Failed) { "；$($r.Failed) 個清不掉" } else { '' })) }
}
