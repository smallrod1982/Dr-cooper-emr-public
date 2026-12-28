# chart_changes.ps1
# 病歷更動清單 (2026-12-28). The clinic's assistant: 「更動後一定要告知是哪位患者，避免電子病歷
# 沒更新」. Every chart text this tool writes into Cooper (the finding page and the 抽審 page) is
# listed for the assistant, who has the upload list made again and signed, and ticks the visit off.
#
# Why it is needed: Cooper's upload list (E_rc11) holds its own copy of the chart text, made when the
# list was generated. Of the first 50 findings written with this tool, 40 were still the old
# text there.
#
# Where: chart_changes\ beside the perio forms (the shared folder, so the doctor's PC writes
# and the assistant's PC reads). One small file per change, <time>_<line IKEY>.json, so two PCs never
# write the same file; <chart no>_<visit>.done.json lists the changes that were ticked off -- a
# later change of the same visit is not in it, so the visit comes back.
# The files are made from this PC's own write logs (Sync-ChartChanges): when the shared folder
# cannot be reached at the moment of writing, the next write or start catches up.
#
# Needs site_config, dbflib, fastdbf; Get-ChartChangeList also cooper_list_make and cooper_chart_write.

$script:ChartChangeDirOverride = ''    # testing
function Get-ChartChangeDir { if ($script:ChartChangeDirOverride) { return $script:ChartChangeDirOverride }; return (Join-Path (Split-Path $script:Site.PerioFormsPath -Parent) 'chart_changes') }

# Copies this PC's live writes that are not in the shared folder yet. Returns '' or what went wrong.
function Sync-ChartChanges {
    try {
        $dir = Get-ChartChangeDir
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $have = [System.Collections.Generic.HashSet[string]]::new([string[]]@(Get-ChildItem -LiteralPath $dir -File -Filter *.json | ForEach-Object { $_.Name }), [StringComparer]::OrdinalIgnoreCase)
        foreach ($src in $script:ChartLogDir, $script:ChartEditDir) {
            if (-not (Test-Path -LiteralPath $src)) { continue }
            foreach ($f in (Get-ChildItem -LiteralPath $src -File -Filter *.jsonl)) {
                foreach ($l in [IO.File]::ReadAllLines($f.FullName, [Text.Encoding]::UTF8)) {
                    if ($l.IndexOf('"result":"started"') -ge 0) { continue }
                    try { $e = $l | ConvertFrom-Json } catch { continue }
                    if ($e.practice -or $e.result -notin 'written', 'readback-differs') { continue }
                    $name = "$($e.at)_$($e.lineIkey).json"
                    if ($have.Contains($name)) { continue }
                    $old = $e.old; $new = $e.new
                    if ($new -is [string]) { $old = [ordered]@{ o = [string]$e.old }; $new = [ordered]@{ o = $new } }    # the finding log: the O field only
                    $o = [ordered]@{ at = $e.at; pc = $e.pc; pid = $e.pid; visitNo = [int]$e.visitNo; lineIkey = [int]$e.lineIkey; code = $e.code; old = $old; new = $new }
                    $tmp = Join-Path $dir "$name.$PID.tmp"
                    [IO.File]::WriteAllText($tmp, ($o | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($false)))
                    Move-Item -LiteralPath $tmp -Destination (Join-Path $dir $name) -Force; [void]$have.Add($name)
                }
            }
        }
        if ($script:Site.PerioFormsFallback -and -not $script:ChartChangeDirOverride) { return '連不到共用資料夾，這次的更動只記在這台電腦，助理那邊還看不到；連得到之後會自動補上。' }
        return ''
    } catch { return "病歷更動清單沒有記進去（$($_.Exception.Message)），請直接告訴助理是哪位患者；下次會自動補上。" }
}

function Set-ChartChangeDone([string]$PatientId, [int]$VisitNo, [string[]]$Ids, [bool]$Done) {
    if ($PatientId -notmatch '^[0-9A-Za-z-]{1,9}$') { throw '病歷編號不對。' }
    $p = Join-Path (Get-ChartChangeDir) "$($PatientId)_$VisitNo.done.json"
    if (-not $Done) { if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }; return }
    [IO.File]::WriteAllText($p, ([ordered]@{ at = (Get-Date).ToString('yyyyMMddHHmmss'); pc = $env:COMPUTERNAME; ids = @($Ids) } | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
}

function ConvertTo-ChangeCompare([string]$s) { return ($s -replace '[\s\0]', '') }    # the list wraps its lines
# Does the upload list's copy hold the chart as it reads now? $Fields: @{ Now; Old } of each changed field.
function Test-ListCopyCurrent([string]$Copy, $Fields) {
    $c = ConvertTo-ChangeCompare $Copy
    foreach ($f in $Fields) {
        $now = ConvertTo-ChangeCompare $f.Now; $old = ConvertTo-ChangeCompare $f.Old
        if ($now) { if ($c.IndexOf($now, [StringComparison]::Ordinal) -lt 0) { return $false } }
        elseif ($old -and $c.IndexOf($old, [StringComparison]::Ordinal) -ge 0) { return $false }
    }
    return $true
}

# Visits that still need their list made again: the list's text is old and nobody ticked the visit off.
function Get-StaleCount($List) { return @($List | Where-Object { $_ -and $_.state -eq 'old' -and -not $_.done }).Count }

# For the launcher: ##stalemonths 202612=22/8 (visits/visit days per month), then ##stale <visits>.
function Write-StaleCount($List) {
    $m = @($List | Where-Object { $_ -and $_.state -eq 'old' -and -not $_.done -and $_.date } | Group-Object { $_.date.Substring(0, 7) -replace '\D', '' } | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Count)/$(@($_.Group | Group-Object date).Count)" })
    Write-Host "##stalemonths $($m -join ' ')"; Write-Host "##stale $(Get-StaleCount $List)"
}

# One entry per visit: those changed with this tool, and (2026-12-28, the clinic: 「可否自動檢查提醒助理
# 需要重新產生上傳清單，並且是清楚因為已經產生上傳清單後 醫師才填寫finding」) every visit since $Since (default: the
# 1st of last month) whose upload list no longer holds the chart's text, also when it was changed in Cooper itself.
# state: old (the list still has the text before) / new / none (no list for the visit yet: it will be
# made from the chart as it is now) / unknown (only 計畫 changed: not in the list).
# For old: made = when the list was made, mod = the last change of those chart lines, stale = which
# texts, by = tool / cooper / both. Seen only in 主訴、檢查、診斷、處置、備註: a text that was cleared or a
# line that was deleted in Cooper, 病碼 and 牙位 are not noticed.
function Get-ChartChangeList([datetime]$Since = (Get-Date -Day 1).Date.AddMonths(-1)) {
    $dir = Get-ChartChangeDir
    $visits = [ordered]@{}; $done = @{}
    if (Test-Path -LiteralPath $dir) { foreach ($f in (Get-ChildItem -LiteralPath $dir -File -Filter *.json | Sort-Object Name)) {
        try { $o = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
        if ($f.Name -like '*.done.json') { $done[$f.Name.Substring(0, $f.Name.Length - 10)] = $o; continue }
        $k = "$($o.pid)|$($o.visitNo)"
        if (-not $visits.Contains($k)) { $visits[$k] = New-Object System.Collections.ArrayList }
        $o | Add-Member -NotePropertyName id -NotePropertyValue $f.BaseName; [void]$visits[$k].Add($o)
    } }
    $root = $script:Site.CooperRoot; $e2 = $script:Site.CooperDataRoot; $two = [string[]]@('病歷編號', '就診次數')
    $listPath = Join-Path $e2 'E_rc11.DBF'; $copyFields = '主訴', '就診註記', '醫囑暨總結'
    $list = @{}; $rows = @(Read-ListRows $listPath '就醫日期' "$($Since.Year - 1911)$($Since.ToString('MMdd'))" '9999999' $null $null)
    if ($visits.Count) { $rows += @(Read-ListRows $listPath '' '' '' $two ([System.Collections.Generic.HashSet[string]]::new([string[]]@($visits.Keys)))) }
    foreach ($r in $rows) { $list["$($r['病歷編號'])|$([int]$r['就診次數'])"] = $r }
    if (-not $list.Count -and -not $visits.Count) { return @() }
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]](@($visits.Keys) + @($list.Keys)))
    $lines = @{}; $line = @{}
    foreach ($r in (Read-ListRows (Join-Path $root 'op_opasm.DBF') '' '' '' $two $keys)) {
        $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $lines.ContainsKey($k)) { $lines[$k] = New-Object System.Collections.ArrayList }
        [void]$lines[$k].Add($r); $line[[string][int](ConvertTo-ListNumber $r['IKEY'])] = $r
    }
    $memo = [FastDbf]::ReadMemos((Join-Path $root 'op_opasm.FPT'), [int[]]@($line.Values | ForEach-Object { $r = $_; foreach ($f in $script:ChartFields.Values) { [int](ConvertTo-ListNumber $r[$f]) } }))
    $lm = [FastDbf]::ReadMemos((Join-Path $e2 'E_rc11.FPT'), [int[]]@($list.Values | ForEach-Object { $r = $_; foreach ($f in $copyFields) { [int](ConvertTo-ListNumber $r[$f]) } }))

    # What is old, visit by visit.
    $old = @{}
    foreach ($k in $list.Keys) {
        $copy = @($copyFields | ForEach-Object { [string]$lm[[int](ConvertTo-ListNumber $list[$k][$_])] }) -join "`n"
        $touched = @{}; foreach ($c in @($visits[$k])) { if ($c) { foreach ($f in $c.new.PSObject.Properties) { $touched["$($c.lineIkey)|$($f.Name)"] = [string]$c.old.($f.Name) } } }
        $hit = foreach ($r in @($lines[$k])) { if (-not $r) { continue }
            foreach ($f in 's', 'o', 'a', 't', 'r') {
                $id = "$([int](ConvertTo-ListNumber $r['IKEY']))|$f"; $now = [string]$memo[[int](ConvertTo-ListNumber $r[$script:ChartFields[$f]])]
                if (-not (Test-ListCopyCurrent $copy @(@{ Now = $now; Old = [string]$touched[$id] }))) { [pscustomobject]@{ f = $f; now = $now.Trim([char]0, ' ', "`r", "`n"); mod = [string]$r['異動日期14']; code = [string]$r['健保代號1']; tool = $touched.ContainsKey($id) } }
            } }
        if ($hit) { $old[$k] = @($hit) }
    }

    $show = @($visits.Keys) + @($old.Keys | Where-Object { -not $visits.Contains($_) })
    if (-not $show.Count) { return @() }
    $pids = [System.Collections.Generic.HashSet[string]]::new([string[]]@($show | ForEach-Object { $_.Split('|')[0] }))
    $name = @{}; foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) { $name[$r[0].Trim()] = $r[1].Trim() }
    $doctor = @{}; foreach ($d in (Read-Dbf (Join-Path $root 'DOCTOR.DBF'))) { $c = ([string]$d.醫師代號).Trim(); if ($c) { $doctor[$c] = (([string]$d.醫師姓名).Trim() -replace '-\d+$', '') } }
    $visit = @{}; foreach ($r in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), $null, $null, $null, $two, ([System.Collections.Generic.HashSet[string]]::new([string[]]$show)))) { $visit["$($r[0].Trim())|$([int]$r[1])"] = $r }

    $out = foreach ($k in $show) {
        $cs = @($visits[$k] | Where-Object { $_ }); $v = $visit[$k]; $lr = $list[$k]; $h = @($old[$k] | Where-Object { $_ }); $p, $no = $k.Split('|')
        $state = 'none'; $sign = ''; $mod = ''; $by = ''
        if ($lr) {
            $sign = $lr['簽章狀態'].Trim(); if (-not $sign -and $lr['已上傳'].Trim()) { $sign = '待簽' }
            $inList = @($cs | Where-Object { @($_.new.PSObject.Properties | Where-Object { $_.Name -ne 'p' }).Count }).Count
            $state = $(if ($h.Count) { 'old' } elseif ($inList) { 'new' } else { 'unknown' })
        }
        if ($h.Count) { $mod = @($h | ForEach-Object { $_.mod } | Sort-Object)[-1]; $t = @($h | Where-Object { $_.tool }).Count; $by = $(if ($t -eq $h.Count) { 'tool' } elseif ($t) { 'both' } else { 'cooper' }) }
        # A tick covers the changes there were: one made later in Cooper (a new mod) brings the visit back.
        $ids = @($cs | ForEach-Object { $_.id }) + @($(if ($h.Count) { "chart_$mod" }))
        $d = $done["$($p)_$no"]; $isDone = [bool]($d -and -not @($ids | Where-Object { $_ -and $_ -notin @($d.ids) }).Count)
        [pscustomobject]@{ pid = $p; visitNo = [int]$no; name = [string]$name[$p]; date = $(if ($v) { ConvertFrom-RocDate $v[2].Trim() } else { '' }); doctor = $(if ($v) { [string]$doctor[$v[3].Trim()] } else { '' })
            state = $state; sign = $sign; done = $isDone; doneAt = $(if ($isDone) { [string]$d.at } else { '' }); last = $(if ($cs.Count) { $cs[-1].at } else { $mod }); ids = [string[]]@($ids | Where-Object { $_ })
            made = $(if ($lr) { [string]$lr['建檔日期'] } else { '' }); mod = $mod; by = $by
            stale = @($h | ForEach-Object { [ordered]@{ f = $_.f; code = $_.code; now = $_.now; tool = $_.tool } })
            changes = @($cs | Sort-Object at -Descending | ForEach-Object { $c = $_; [ordered]@{ at = $c.at; pc = $c.pc; code = $(if ($line[[string]$c.lineIkey]) { [string]$line[[string]$c.lineIkey]['健保代號1'] } else { '' }); item = $c.code
                fields = @($c.new.PSObject.Properties | ForEach-Object { [ordered]@{ f = $_.Name; old = ([string]$c.old.($_.Name)).Trim(); new = ([string]$_.Value).Trim() } }) } }) }
    }
    # The ones to make again first, by visit date: Cooper makes the list day by day.
    return @($out | Sort-Object @{ Expression = { $_.state -ne 'old' } }, date, pid)
}
