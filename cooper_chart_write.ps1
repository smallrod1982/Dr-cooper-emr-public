# cooper_chart_write.ps1
# The one place this tool changes chart text. Two ways in:
#   Set-CooperChartText (at the end; 2026-12-28, the 抽審 page): a doctor corrects any
#     of the six text fields of a line, also what is written there already.
#   Set-CooperFinding: writes a doctor's X-ray finding into the chart's O field
#     (op_opasm.處置病歷O), only where nothing is written yet (2026-12-04, the clinic:
# 「程式可以多一個病例輸入視窗 左邊顯示X光片 右邊輸入病例 然後直接寫入cooper」).
# Must run in 32-bit PowerShell (VFP OLE DB). Needs xray_finding_check.ps1
# (Get-FindingResidue) dot-sourced first.
#
# What Cooper itself does when a doctor adds a finding in the 看診畫面 and
# saves, measured 2026-12-04 by comparing every op_opasm row of the last 100
# days and every table's size before and after one such save:
#   - the line's 處置病歷O gets the new text (lines end CR LF), 異動日期14 = now,
#     異動人員14 = the login code; 異動方式14 stays 'M', 更新OK14 stays F
#   - 醫令簽章 does NOT change (it is there from the moment the order is
#     entered, also on today's rows; it is not a signature over the chart text)
#   - the visit's other lines and its operate row get the same 異動日期14
#   - rows are added to DOPERDATA2 (a sync request for the visit) and to the
#     lock logs (OPE_LOCK2_LOG, PAT_LOCK2_LOG: the screen was opened / closed)
#   - Cooper's upload list (E_rc11) is not touched: its copy of the chart
#     text is made when the list is generated and stays as it was.
# What Set-CooperFinding writes: the one line's 處置病歷O, 異動日期14, 異動方式14 = 'M',
# 更新OK14 = F. Nothing else: 異動人員14 keeps the last Cooper login (this
# tool has none), no sync request is queued (the visit is sent again the next
# time it is saved in Cooper), the lock logs are Cooper's own.
#
# Rules of Set-CooperFinding, all checked here and not only on the page:
#   - only a line whose O field is still the bare template (or empty) is
#     written -- text a doctor already wrote is never replaced. One exception
#     (2026-12-04, the clinic: 「寫入過 如果再按一次寫入 可以覆蓋過去 不用提示已寫入」):
#     a line that still reads exactly what this tool last wrote into it (by this
#     PC's write log) may be written again, so a doctor can correct what they
#     just entered here. Anything changed in Cooper since is left alone.
#   - the line must still read exactly what the page showed (someone may have
#     written it in Cooper meanwhile)
#   - not while the visit is open in a Cooper 看診畫面 (OPE_LOCK_LOG: 上鎖時間
#     later than 解鎖時間, within the last 24 hours): Cooper would save its own
#     copy of the text over this one when that screen closes
#   - not once the visit's electronic chart has been sent for signing (E_rc11.已上傳
#     or 簽章狀態 set: 待簽 / 已簽 -- the upload program's 「4.資料上傳待簽區」, see
#     xray_finding_check.ps1): what was signed, or is waiting to be, must stay as it is
#   - the text must be writable in Big5 (the table's code page)
#   - every write is logged with the old and new text (finding_reports\
#     write_log\<yyyyMM>.jsonl, patient data, not in git) before it is made,
#     and read back from the file afterwards without the provider that wrote it
# Practice mode writes to a copy of op_opasm under xray_staging\finding_practice.

. "$PSScriptRoot\site_config.ps1"
. "$PSScriptRoot\fastdbf.ps1"
. "$PSScriptRoot\chart_changes.ps1"    # every live write goes on the assistant's list

$script:ChartEnc = [Text.Encoding]::GetEncoding(950)
$script:ChartLogDir = Join-Path $PSScriptRoot 'finding_reports\write_log'
$script:ChartEditDir = Join-Path $PSScriptRoot 'finding_reports\chart_edits'    # never cleaned up: the only record of what a corrected chart said before
$script:ChartPracticeRoot = Join-Path $PSScriptRoot 'xray_staging\finding_practice'
$script:ChartSettingsPath = "$PSScriptRoot\attachment_settings.json"
$script:ChartFields = [ordered]@{ s = '處置病歷S'; o = '處置病歷O'; a = '處置病歷A'; t = '處置病歷'; p = '處置病歷P'; r = '處置病歷R' }

# Practice or live, one switch per PC for the finding page and the 抽審 page. -ForcePractice of the server script wins.
function Get-FindingLive {
    if ($ForcePractice) { return $false }
    if (-not (Test-Path -LiteralPath $script:ChartSettingsPath)) { return $false }
    try { $s = [IO.File]::ReadAllText($script:ChartSettingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ($s.PSObject.Properties['findingWriteLive']) { return [bool]$s.findingWriteLive } } catch {}
    return $false
}
function Set-FindingLive([bool]$On) {
    $s = New-Object psobject
    if (Test-Path -LiteralPath $script:ChartSettingsPath) { $s = [IO.File]::ReadAllText($script:ChartSettingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json }
    if ($s.PSObject.Properties['findingWriteLive']) { $s.findingWriteLive = $On } else { $s | Add-Member -NotePropertyName findingWriteLive -NotePropertyValue $On }
    [IO.File]::WriteAllText($script:ChartSettingsPath, ($s | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
}

function Open-ChartVfpConnection([string]$Root) {
    if ([IntPtr]::Size -ne 4) { throw '寫入病歷要用 32-bit PowerShell 執行（VFP 驅動只有 32-bit）。' }
    $conn = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$Root;Collating Sequence=machine;")
    $conn.Open()
    return $conn
}

# A copy of op_opasm to practise on; made new each time it is asked for.
function New-ChartPracticeCopy {
    $src = $script:Site.CooperRoot; $dst = $script:ChartPracticeRoot
    if (-not (Test-Path -LiteralPath $dst)) { New-Item -ItemType Directory -Path $dst -Force | Out-Null }
    foreach ($f in (Get-ChildItem -LiteralPath $src -File | Where-Object { $_.Name -match '^op_opasm\.(dbf|fpt|cdx)$' })) {
        $in = [IO.File]::Open($f.FullName, 'Open', 'Read', 'ReadWrite')
        try { $out = [IO.File]::Create((Join-Path $dst $f.Name)); try { $in.CopyTo($out) } finally { $out.Close() } } finally { $in.Close() }
    }
    return $dst
}

# The table must still look the way this was written for (Cooper updates can change it).
function Assert-ChartTableShape([string]$Root) {
    $want = @{ '處置病歷O' = 'M'; '處置病歷S' = 'M'; '處置病歷A' = 'M'; '處置病歷' = 'M'; '處置病歷P' = 'M'; '處置病歷R' = 'M'; '異動日期14' = 'C'; '異動方式14' = 'C'; '更新OK14' = 'L'; 'IKEY' = 'I'; '病歷編號' = 'C'; '就診次數' = 'N'; '處置代號' = 'C' }
    $fs = [IO.File]::Open((Join-Path $Root 'op_opasm.DBF'), 'Open', 'Read', 'ReadWrite')
    try {
        $br = New-Object IO.BinaryReader($fs); [void]$br.ReadBytes(32); $have = @{}
        while ($true) { $d = $br.ReadBytes(32); if ($d.Length -lt 32 -or $d[0] -eq 13) { break }; $have[$script:ChartEnc.GetString($d, 0, 11).Trim([char]0)] = [string][char]$d[11] }
    } finally { $fs.Close() }
    foreach ($k in $want.Keys) { if ($have[$k] -ne $want[$k]) { throw "Cooper 的病歷資料表（op_opasm）跟這個程式認得的不一樣（欄位 $k），可能是 Cooper 更新過。先不要寫入，請通知管理的人。" } }
}

# One line as the provider sees it now. RN = its record number, for the raw read-back.
function Get-CooperChartLine {
    param([Parameter(Mandatory)][int]$LineIkey, [string]$Root = $script:Site.CooperRoot)
    $conn = Open-ChartVfpConnection $Root
    try {
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = 'SELECT RECNO() AS RN, 病歷編號, 就診次數, 處置代號, 處置病歷O, 異動日期14 FROM op_opasm WHERE IKEY = ?'
        $p = $cmd.Parameters.Add('k', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $LineIkey
        $rdr = $cmd.ExecuteReader(); $rows = @()
        # By position: the provider hands the Chinese column names back mis-decoded, so they cannot be asked for by name.
        try { while ($rdr.Read()) { $rows += [pscustomobject]@{ RecNo = [int]$rdr.GetValue(0); Pid = ([string]$rdr.GetValue(1)).Trim(); VisitNo = [int]$rdr.GetValue(2); Code = ([string]$rdr.GetValue(3)).Trim(); O = [string]$rdr.GetValue(4); Stamp = ([string]$rdr.GetValue(5)).Trim() } } } finally { $rdr.Close() }
    } finally { $conn.Close() }
    if ($rows.Count -ne 1) { throw "在 Cooper 找到 $($rows.Count) 筆這個處置（應該剛好 1 筆），沒有寫入。" }
    return $rows[0]
}

# The same line read straight from the files (header, record, memo block), not through the provider.
function Read-ChartLineRaw {
    param([Parameter(Mandatory)][int]$RecNo, [string]$Root = $script:Site.CooperRoot)
    $fs = [IO.File]::Open((Join-Path $Root 'op_opasm.DBF'), 'Open', 'Read', 'ReadWrite')
    try {
        $br = New-Object IO.BinaryReader($fs); $h = $br.ReadBytes(32)
        $hl = [BitConverter]::ToUInt16($h, 8); $rl = [BitConverter]::ToUInt16($h, 10); $f = @{}; $off = 1
        while ($true) { $d = $br.ReadBytes(32); if ($d.Length -lt 32 -or $d[0] -eq 13) { break }; $f[$script:ChartEnc.GetString($d, 0, 11).Trim([char]0)] = @($off, [int]$d[16]); $off += $d[16] }
        [void]$fs.Seek($hl + ($RecNo - 1) * $rl, 'Begin'); $rec = $br.ReadBytes($rl)
    } finally { $fs.Close() }
    if ($rec.Length -ne $rl -or $rec[0] -eq 0x2A) { throw '讀不到剛寫的那一筆（或已被刪除）。' }
    $texts = @{}
    $ms = [IO.File]::Open((Join-Path $Root 'op_opasm.FPT'), 'Open', 'Read', 'ReadWrite')
    try {
        $mb = New-Object IO.BinaryReader($ms); $mh = $mb.ReadBytes(8); $bs = ([int]$mh[6] -shl 8) + $mh[7]    # [int]: a shifted [byte] is always 0
        foreach ($k in $script:ChartFields.Keys) {
            $blk = [BitConverter]::ToInt32($rec, $f[$script:ChartFields[$k]][0]); $texts[$k] = ''
            if ($blk -le 0) { continue }
            [void]$ms.Seek([long]$blk * $bs, 'Begin'); $bh = $mb.ReadBytes(8)
            $len = ([int]$bh[4] -shl 24) + ([int]$bh[5] -shl 16) + ([int]$bh[6] -shl 8) + $bh[7]
            $texts[$k] = $script:ChartEnc.GetString($mb.ReadBytes($len))
        }
    } finally { $ms.Close() }
    return [pscustomobject]@{ Ikey = [BitConverter]::ToInt32($rec, $f['IKEY'][0]); O = $texts['o']; Texts = $texts; Stamp = $script:ChartEnc.GetString($rec, $f['異動日期14'][0], $f['異動日期14'][1]).Trim() }
}

# Is the visit open in a Cooper 看診畫面 right now? Returns who has it, or $null.
function Get-CooperVisitLock {
    param([Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo, [string]$Root = $script:Site.CooperRoot)
    if (-not (Test-Path -LiteralPath (Join-Path $Root 'OPE_LOCK_LOG.DBF'))) { return $null }
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$PatientId|$VisitNo"))
    foreach ($r in [FastDbf]::Scan((Join-Path $Root 'OPE_LOCK_LOG.DBF'), [string[]]@('上鎖時間', '解鎖時間', '電腦名稱', '登入', '說明'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $l = $r[0].Trim(); $u = $r[1].Trim()
        if (-not $l -or ($u -and $u -ge $l)) { continue }
        $at = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($l, 'yyyyMMddHHmmss', $null, 'None', [ref]$at)) { continue }
        if (((Get-Date) - $at).TotalHours -gt 24) { continue }    # left over from a session that never closed
        return [pscustomobject]@{ At = $at; Computer = $r[2].Trim(); Login = $r[3].Trim(); Screen = $r[4].Trim() }
    }
    return $null
}

# 待簽 / 已簽 when the visit's electronic chart has been sent to the 待簽區, else ''.
# E_rc11 is read whole once and again only when the file has changed (asking the
# provider for one visit took 1.5 to 15 seconds: no index it can use).
$script:ChartSign = @{ Stamp = ''; States = @{}; Listed = @{} }
function Get-CooperSignState {
    param([Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo, [string]$Root = $script:Site.CooperDataRoot)
    $path = Join-Path $Root 'E_rc11.DBF'
    $fi = New-Object IO.FileInfo($path); $stamp = "$path|$($fi.Length)|$($fi.LastWriteTimeUtc.Ticks)"
    if ($script:ChartSign.Stamp -ne $stamp) {
        $states = @{}; $listed = @{}
        foreach ($r in [FastDbf]::Scan($path, [string[]]@('病歷編號', '就診次數', '已上傳', '簽章狀態'), $null, $null, $null, $null, $null)) {
            $k = "$($r[0].Trim())|$([int]$r[1])"; $listed[$k] = $true
            $st = $r[3].Trim(); if (-not $st -and $r[2].Trim()) { $st = '待簽' }
            if (-not $st) { continue }
            if ($states[$k] -ne '已簽') { $states[$k] = $st }
        }
        $script:ChartSign = @{ Stamp = $stamp; States = $states; Listed = $listed }
    }
    return [string]$script:ChartSign.States["$PatientId|$VisitNo"]
}

# ('readback-differs' counts: until 2026-12-28 a text over 255 bytes was read back short and
# reported as different though it was written; the caller compares with the chart anyway.)
# What this tool last wrote into a line, from this PC's write log (this month's and last month's), or $null.
function Get-LastToolWrite {
    param([Parameter(Mandatory)][int]$LineIkey, [bool]$Practice)
    $last = $null
    foreach ($m in @((Get-Date).AddMonths(-1), (Get-Date))) {
        $f = Join-Path $script:ChartLogDir ($m.ToString('yyyyMM') + '.jsonl')
        if (-not (Test-Path -LiteralPath $f)) { continue }
        foreach ($l in [IO.File]::ReadAllLines($f, [Text.Encoding]::UTF8)) {
            if ($l.IndexOf("`"lineIkey`":$LineIkey,") -lt 0) { continue }
            try { $e = $l | ConvertFrom-Json } catch { continue }
            if ([int]$e.lineIkey -eq $LineIkey -and $e.result -in 'written', 'readback-differs' -and [bool]$e.practice -eq $Practice) { $last = [string]$e.new }
        }
    }
    return $last
}

# CR LF line ends, no trailing blank lines (as Cooper stores them).
function ConvertTo-ChartText([string]$Text) { return ((($Text -replace "`r`n", "`n" -replace "`r", "`n").TrimEnd() -split "`n" | ForEach-Object { $_.TrimEnd() }) -join "`r`n") }

function Assert-ChartBig5([string]$new) {
    if ($script:ChartEnc.GetString($script:ChartEnc.GetBytes($new)) -cne $new) {
        $bad = @(); $te = [Globalization.StringInfo]::GetTextElementEnumerator($new)
        while ($te.MoveNext()) { $c = [string]$te.Current; if ($script:ChartEnc.GetString($script:ChartEnc.GetBytes($c)) -cne $c -and $bad -notcontains $c) { $bad += $c } }
        throw "有 Cooper 存不了的字：$($bad -join ' ')。請換掉再寫入。"
    }
}

function Set-CooperFinding {
    param(
        [Parameter(Mandatory)][int]$LineIkey,
        [Parameter(Mandatory)][AllowEmptyString()][string]$ExpectedOld,    # what the page showed for this line
        [Parameter(Mandatory)][string]$NewText,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Template,       # the code's O template (operasm)
        [string]$By = '',                                                  # the doctor picked on the page, for the log
        [switch]$Practice
    )
    $root = $(if ($Practice) { $script:ChartPracticeRoot } else { $script:Site.CooperRoot })
    if ($Practice -and -not (Test-Path -LiteralPath (Join-Path $root 'op_opasm.DBF'))) { [void](New-ChartPracticeCopy) }
    Assert-ChartTableShape $root
    $new = ConvertTo-ChartText $NewText
    if (-not (Get-FindingResidue $new $Template)) { throw '還沒有填任何內容（跟範本一樣），沒有寫入。' }
    Assert-ChartBig5 $new
    $line = Get-CooperChartLine -LineIkey $LineIkey -Root $root
    if ((ConvertTo-ChartText $line.O) -cne (ConvertTo-ChartText $ExpectedOld)) { throw '這一筆病歷在 Cooper 裡已經被改過了（跟頁面上看到的不一樣）。請重新整理清單再看。' }
    $rewrite = $false
    if ($line.O.Trim() -and (Get-FindingResidue $line.O $Template)) {
        # Written already: only this tool's own last text, untouched since, may be replaced.
        $own = Get-LastToolWrite -LineIkey $LineIkey -Practice ([bool]$Practice)
        if ($own -and (ConvertTo-ChartText $own) -ceq (ConvertTo-ChartText $line.O)) { $rewrite = $true }
        else { throw '這一筆已經有人在 Cooper 寫過（或改過）內容了，程式不會蓋掉。要改請在 Cooper 改。' }
    }
    if ($rewrite -and (ConvertTo-ChartText $line.O) -ceq $new) { throw '內容跟已經寫入的一樣，不用再寫。' }
    $sign = Get-CooperSignState -PatientId $line.Pid -VisitNo $line.VisitNo    # the real list, in practice mode too
    if ($sign) { throw "這次就診的電子病歷已經送到待簽區（$sign），程式不再改它的病歷。要補寫請在 Cooper 處理。" }
    $lock = Get-CooperVisitLock -PatientId $line.Pid -VisitNo $line.VisitNo    # the real lock table, in practice mode too
    if ($lock) { throw "這次就診現在開在 Cooper 的「$($lock.Screen)」（電腦 $($lock.Computer)，$($lock.At.ToString('HH:mm')) 開的）。請先在 Cooper 關掉這位病人的畫面再寫入，不然 Cooper 存檔時會把這裡寫的蓋掉。" }

    $stamp = (Get-Date).ToString('yyyyMMddHHmmss')
    if (-not (Test-Path -LiteralPath $script:ChartLogDir)) { New-Item -ItemType Directory -Path $script:ChartLogDir -Force | Out-Null }
    $log = Join-Path $script:ChartLogDir ((Get-Date).ToString('yyyyMM') + '.jsonl')
    $entry = [ordered]@{ at = $stamp; practice = [bool]$Practice; pc = $env:COMPUTERNAME; winUser = $env:USERNAME; by = $By; pid = $line.Pid; visitNo = $line.VisitNo; lineIkey = $LineIkey; rewrite = $rewrite; recNo = $line.RecNo; code = $line.Code; oldStamp = $line.Stamp; old = $line.O; new = $new; result = 'started' }
    [IO.File]::AppendAllText($log, (($entry | ConvertTo-Json -Compress) + "`r`n"), (New-Object Text.UTF8Encoding($false)))

    $conn = Open-ChartVfpConnection $root
    try {
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = "UPDATE op_opasm SET 處置病歷O = ?, 異動日期14 = ?, 異動方式14 = 'M', 更新OK14 = .F. WHERE IKEY = ? AND 病歷編號 = ? AND 就診次數 = ? AND 異動日期14 = ?"
        $p = $cmd.Parameters.Add('o', [System.Data.OleDb.OleDbType]::LongVarChar); $p.Value = $new
        [void]$cmd.Parameters.AddWithValue('d', $stamp)
        $p = $cmd.Parameters.Add('k', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $LineIkey
        [void]$cmd.Parameters.AddWithValue('p', $line.Pid)
        $p = $cmd.Parameters.Add('v', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $line.VisitNo
        [void]$cmd.Parameters.AddWithValue('s', $line.Stamp)    # unchanged since it was read a moment ago
        $n = $cmd.ExecuteNonQuery()
    } finally { $conn.Close() }
    if ($n -ne 1) {
        $entry.result = "rows=$n"; [IO.File]::AppendAllText($log, (($entry | ConvertTo-Json -Compress) + "`r`n"), (New-Object Text.UTF8Encoding($false)))
        throw "沒有寫入（改到 $n 筆，應該是 1 筆）：這一筆可能剛好被 Cooper 改過，請重新整理清單再看。"
    }
    $raw = Read-ChartLineRaw -RecNo $line.RecNo -Root $root
    $ok = ($raw.Ikey -eq $LineIkey) -and ($raw.O -ceq $new) -and ($raw.Stamp -eq $stamp)
    $entry.result = $(if ($ok) { 'written' } else { 'readback-differs' })
    [IO.File]::AppendAllText($log, (($entry | ConvertTo-Json -Compress) + "`r`n"), (New-Object Text.UTF8Encoding($false)))
    if (-not $ok) { throw "寫入後讀回來的內容跟要寫的不一樣，請到 Cooper 看這位病人的病歷。原本的內容記在 $log" }
    $listNote = $(if ($Practice) { '' } else { Sync-ChartChanges })
    return [pscustomobject]@{ Written = $true; ListNote = $listNote; Rewrite = $rewrite; Practice = [bool]$Practice; Pid = $line.Pid; VisitNo = $line.VisitNo; Stamp = $stamp; Log = $log }
}

# A chart text as the pages show it: no blank lines or NULs around it.
function ConvertTo-ChartShown([string]$Text) { return ConvertTo-ChartText ($Text.Trim("`r", "`n", ' ', "`0")) }

# Corrects the text fields of one line (2026-12-28, the clinic: 「「檢查抽審資料」 可以看病歷內容
# 且可以修改 > 寫入cooper」). Unlike Set-CooperFinding it replaces what a doctor wrote -- that is
# what it is for -- so the page shows before and after and the doctor confirms, and the
# old text is kept for good in finding_reports\chart_edits. The other rules are the same: the line
# must still read what the page showed, the visit not be open in Cooper, not be sent for
# signing, the text be writable in Big5, and it is read back afterwards.
# Codes, teeth and diagnoses are not touched: they went into the claim.
# -Changes: @{ s|o|a|t|p|r = @{ old = <as the page showed it>; new = <text, may be empty> } }
function Set-CooperChartText {
    param(
        [Parameter(Mandatory)][int]$LineIkey,
        [Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo,    # whose line the page believes it is
        [Parameter(Mandatory)][hashtable]$Changes,
        [switch]$Practice
    )
    $root = $(if ($Practice) { $script:ChartPracticeRoot } else { $script:Site.CooperRoot })
    if ($Practice -and -not (Test-Path -LiteralPath (Join-Path $root 'op_opasm.DBF'))) { [void](New-ChartPracticeCopy) }
    Assert-ChartTableShape $root
    $line = Get-CooperChartLine -LineIkey $LineIkey -Root $root
    if ($line.Pid -ne $PatientId -or $line.VisitNo -ne $VisitNo) { throw '這一筆在 Cooper 裡不是這位病人的這次就診，沒有寫入。請按「重新讀取病歷」。' }
    $was = Read-ChartLineRaw -RecNo $line.RecNo -Root $root
    if ($was.Ikey -ne $LineIkey) { throw '讀到的不是同一筆病歷，沒有寫入。請再試一次。' }
    $new = [ordered]@{}
    foreach ($k in $script:ChartFields.Keys) {
        if (-not $Changes.ContainsKey($k)) { continue }
        $text = ConvertTo-ChartShown ([string]$Changes[$k].new); $now = ConvertTo-ChartShown $was.Texts[$k]
        if ($now -cne (ConvertTo-ChartShown ([string]$Changes[$k].old))) { throw '這一筆病歷在 Cooper 裡已經被改過了（跟頁面上看到的不一樣），沒有寫入。請按「重新讀取病歷」再改。' }
        if ($text -ceq $now) { continue }
        Assert-ChartBig5 $text
        if ($text) { $text = [regex]::Match($was.Texts[$k], '^[ \r\n]*').Value + $text }    # what stood before the text stays
        $new[$k] = $text
    }
    if (-not $new.Count) { throw '內容沒有改變，沒有寫入。' }
    $sign = Get-CooperSignState -PatientId $line.Pid -VisitNo $line.VisitNo    # the real tables, in practice mode too
    if ($sign) { throw "這次就診的電子病歷已經送到待簽區（$sign），程式不再改它的病歷。要改請在 Cooper 處理。" }
    $lock = Get-CooperVisitLock -PatientId $line.Pid -VisitNo $line.VisitNo
    if ($lock) { throw "這次就診現在開在 Cooper 的「$($lock.Screen)」（電腦 $($lock.Computer)，$($lock.At.ToString('HH:mm')) 開的）。請先在 Cooper 關掉這位病人的畫面再寫入，不然 Cooper 存檔時會把這裡寫的蓋掉。" }

    $stamp = (Get-Date).ToString('yyyyMMddHHmmss')
    if (-not (Test-Path -LiteralPath $script:ChartEditDir)) { New-Item -ItemType Directory -Path $script:ChartEditDir -Force | Out-Null }
    $log = Join-Path $script:ChartEditDir ((Get-Date).ToString('yyyyMM') + '.jsonl')
    $old = [ordered]@{}; foreach ($k in $new.Keys) { $old[$k] = $was.Texts[$k] }
    $entry = [ordered]@{ at = $stamp; practice = [bool]$Practice; pc = $env:COMPUTERNAME; winUser = $env:USERNAME; pid = $line.Pid; visitNo = $line.VisitNo; lineIkey = $LineIkey; recNo = $line.RecNo; code = $line.Code; oldStamp = $line.Stamp; old = $old; new = $new; result = 'started' }
    $note = { param($r) $entry.result = $r; [IO.File]::AppendAllText($log, (($entry | ConvertTo-Json -Compress -Depth 4) + "`r`n"), (New-Object Text.UTF8Encoding($false))) }
    & $note 'started'

    $conn = Open-ChartVfpConnection $root
    try {
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = "UPDATE op_opasm SET $(@($new.Keys | ForEach-Object { "$($script:ChartFields[$_]) = ?" }) -join ', '), 異動日期14 = ?, 異動方式14 = 'M', 更新OK14 = .F. WHERE IKEY = ? AND 病歷編號 = ? AND 就診次數 = ? AND 異動日期14 = ?"
        foreach ($k in $new.Keys) { $p = $cmd.Parameters.Add($k, [System.Data.OleDb.OleDbType]::LongVarChar); $p.Value = $new[$k] }
        [void]$cmd.Parameters.AddWithValue('d', $stamp)
        $p = $cmd.Parameters.Add('ik', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $LineIkey
        [void]$cmd.Parameters.AddWithValue('pt', $line.Pid)
        $p = $cmd.Parameters.Add('v', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $line.VisitNo
        [void]$cmd.Parameters.AddWithValue('st', $line.Stamp)    # unchanged since it was read a moment ago
        $n = $cmd.ExecuteNonQuery()
    } catch { & $note "error: $($_.Exception.Message)"; throw } finally { $conn.Close() }
    if ($n -ne 1) { & $note "rows=$n"; throw "沒有寫入（改到 $n 筆，應該是 1 筆）：這一筆可能剛好被 Cooper 改過，請按「重新讀取病歷」再看。" }
    $raw = Read-ChartLineRaw -RecNo $line.RecNo -Root $root
    $ok = $raw.Ikey -eq $LineIkey -and $raw.Stamp -eq $stamp
    foreach ($k in $script:ChartFields.Keys) { if ($raw.Texts[$k] -cne $(if ($new.Contains($k)) { $new[$k] } else { $was.Texts[$k] })) { $ok = $false } }    # the fields not meant to change too
    & $note $(if ($ok) { 'written' } else { 'readback-differs' })
    if (-not $ok) { throw "寫入後讀回來的內容跟要寫的不一樣，請到 Cooper 看這位病人的病歷。原本的內容記在 $log" }
    $texts = @{}; foreach ($k in $script:ChartFields.Keys) { $texts[$k] = $raw.Texts[$k].Trim("`r", "`n", ' ', "`0") }
    $listNote = $(if ($Practice) { '' } else { Sync-ChartChanges })
    return [pscustomobject]@{ Texts = $texts; ListNote = $listNote; Fields = @($new.Keys); Practice = [bool]$Practice; Listed = [bool]$script:ChartSign.Listed["$($line.Pid)|$($line.VisitNo)"]; Log = $log }
}
