# cooper_list_write.ps1
# Writes one day's upload list into Cooper (E_rc10, E_rc11, E_rc12 and the image
# folders), from the records cooper_list_make.ps1 works out (2026-12-22, the
# clinic chose 「工具自己寫進酷博士」 over pressing Cooper's own button).
# 32-bit PowerShell (VFP OLE DB). Needs dbflib.ps1, cooper_list_make.ps1 and, for the real
# tables, cooper_db_attach.ps1 (its compatibility check) dot-sourced first.
#
# What Cooper writes for a day, and what this reproduces (measured on the lists
# of 2026/09-12): one E_rc10 row (the batch), an E_rc11 row per visit in O_IKEY
# order, its E_rc12 rows, and an empty folder <姓名>_<出生日期>_<病歷編號>_<次數> for
# each visit that needs images. (Cooper leaves out the folder of a visit that needs
# only 附件 until an image is chosen; it is made here at once, because this tool's
# own attaching needs it.)
# 操作電腦 says "<PC> # 附件工具", where Cooper writes "<PC> # <Windows user>": that is how a
# list this tool made can be told from Cooper's own, on any PC.
#
# The rules, all checked here and not only on the page:
#   - one list per day: a day that already has an E_rc10 or E_rc11 row is left alone
#     (to make it again: cooper_list_remake.ps1, or Cooper's own 「重新產生」)
#   - never today or later: visits still being typed would go in unfinished, and the
#     list keeps its own copy of the chart text
#   - the whole day or nothing: one visit this program is not sure how to write
#     (Problems) and the day is left to Cooper's own 「1.資料轉入選取」
#   - before writing, the newest days Cooper made ITSELF are worked out again and
#     compared (Test-CooperListRules). If Cooper's rules changed -- an update, a new
#     fee schedule -- they stop agreeing and nothing is written
#   - the three tables are copied to cooper_backup first; every row is read back
#     without the provider that wrote it; if anything fails, the rows and folders of
#     this run are taken out again

#   - one PC at a time: a lock file in e2_data, held open while writing (two PCs
#     pressing the button at the same time would otherwise put a day in twice)
#   - the E_rc10 row goes in last, so a day without one was cut short (power, a PC shut down);
#     Clear-CooperListLeftover takes such a day's rows out again, only ones this tool wrote

$script:ListPcMark = '附件工具'
$script:ListBackupKeep = 3      # about 350 MB each
$script:ListBackupDone = ''     # one backup and one comparison per run, before its first day
$script:ListRulesDone = $null
$script:ListMemoFields = '主訴', '就診註記', '醫囑暨總結'

function Test-ListMadeHere([string]$Pc) { return $Pc.EndsWith("# $script:ListPcMark") }

# The newest days whose list Cooper made itself: made again in memory and compared.
# Ok = every code, tooth, quantity and amount agrees, and at least 95% of the
# records agree in every single field. Records whose chart was changed after the list are left out.
function Test-CooperListRules {
    param([string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot, [string]$Before = '9999999', [int]$Days = 5)
    $since = ConvertTo-RocDateString (Get-Date).AddDays(-120)
    $rows = @([FastDbf]::Scan((Join-Path $E2Root 'E_rc11.DBF'), [string[]]@('就醫日期', '建檔日期', '操作電腦'), '就醫日期', $since, '9999999', $null, $null) | Where-Object { $_[0] -lt $Before -and $_[1].Trim() -and -not (Test-ListMadeHere $_[2].Trim()) })
    $use = @($rows | ForEach-Object { $_[0] } | Sort-Object -Unique -Descending | Select-Object -First $Days | Sort-Object)
    if (-not $use.Count) { return [pscustomobject]@{ Ok = $false; Compared = 0; Same = 0; Days = @(); Detail = '最近 120 天沒有 Cooper 自己產生的上傳清單可以比對。' } }
    $src = Read-ListSource -From $use[0] -To $use[-1] -MainRoot $MainRoot -E2Root $E2Root
    $main = @{}; foreach ($r in (Read-ListRows (Join-Path $E2Root 'E_rc11.DBF') '就醫日期' $use[0] $use[-1] $null $null)) { if ($r['建檔日期'] -and -not (Test-ListMadeHere $r['操作電腦'])) { $main["$($r['病歷編號'])|$([int]$r['就診次數'])"] = $r } }
    $memo = [FastDbf]::ReadMemos((Join-Path $E2Root 'E_rc11.FPT'), [int[]]@($main.Values | ForEach-Object { $r = $_; foreach ($f in $script:ListMemoFields) { [int]$r[$f] } }))
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($main.Values | ForEach-Object { $_['O_IKEY'] }))
    $lines = @{}; foreach ($r in (Read-ListRows (Join-Path $E2Root 'E_rc12.DBF') '' '' '' ([string[]]@('O_IKEY')) $keys)) { if (-not $lines.ContainsKey($r['O_IKEY'])) { $lines[$r['O_IKEY']] = New-Object System.Collections.ArrayList }; [void]$lines[$r['O_IKEY']].Add($r) }
    # Attaching an image ticks X_RAY / 附件 of the main record afterwards.
    $touched = [System.Collections.Generic.HashSet[string]]::new([string[]]@([FastDbf]::Scan((Join-Path $E2Root 'E_rc13.DBF'), [string[]]@('O_IKEY'), $null, $null, $null, [string[]]@('O_IKEY'), $keys) | ForEach-Object { $_[0] }))
    $n = 0; $same = 0; $hard = @{}; $soft = @{}
    foreach ($v in $src.Visits) {
        $k = "$($v['病歷編號'])|$([int]$v['就診次數'])"; $c = $main[$k]; if (-not $c) { continue }
        $made = $c['建檔日期']; $p = $src.Patient[$v['病歷編號']]
        if ($v['異動日期14'] -gt $made -or ($p -and $p['異動日期14'] -gt $made) -or @($src.Chart[$k] | Where-Object { $_ -and $_['異動日期14'] -gt $made }).Count) { continue }
        $rec = New-ListRecord $src $v; $n++; $d = @(Compare-ListRecord $rec $c $lines[$c['O_IKEY']] $memo -IgnoreTicks:$touched.Contains($c['O_IKEY']))
        if (-not $d.Count) { $same++ }
        foreach ($x in $d) { if ($x -like '主檔*' -and $x -notmatch '費|金額|負擔') { $soft[$x] = 1 + [int]$soft[$x] } else { $hard[$x] = 1 + [int]$hard[$x] } }
    }
    $ok = $n -ge 20 -and -not $hard.Count -and $same -ge 0.95 * $n
    $what = @(@($hard.Keys) + @($soft.Keys) | Select-Object -First 8) -join '、'
    return [pscustomobject]@{ Ok = $ok; Compared = $n; Same = $same; Days = $use; Detail = "拿 Cooper 自己產生的最近 $($use.Count) 天（$($use[0])～$($use[-1])）比對：$n 筆裡 $same 筆每一欄都相同$(if ($what) { "；不同的欄位：$what" })。" }
}

# Field names that differ between a record worked out here and the rows in the tables
# (rows as Read-ListRows gives them, memos as FastDbf.ReadMemos does).
function Compare-ListRecord($Rec, $MainRow, $LineRows, $Memo, [switch]$IgnoreTicks) {
    $txt = { param($v) if ($v -is [bool]) { if ($v) { 'T' } else { 'F' } } else { ([string]$v).TrimEnd() } }
    foreach ($f in $Rec.Main.Keys) {
        if ($IgnoreTicks -and $f -in 'X_RAY', '附件') { continue }
        $got = $(if ($f -in $script:ListMemoFields) { [string]$Memo[[int]$MainRow[$f]] } else { $MainRow[$f] })
        if ((& $txt $Rec.Main[$f]) -cne $got.TrimEnd()) { "主檔 $f" }
    }
    $rows = @($LineRows | Where-Object { $_ })
    if ($rows.Count -ne $Rec.Lines.Count) { '明細筆數'; return }
    for ($i = 0; $i -lt $rows.Count; $i++) {
        foreach ($f in $Rec.Lines[$i].Keys) {
            $w = $Rec.Lines[$i][$f]; $got = $rows[$i][$f]
            $eq = if ($w -is [int] -or $w -is [double]) { (ConvertTo-ListNumber $got) -eq [double]$w } else { (& $txt $w) -ceq $got }
            if (-not $eq -and $f -in '說明', '名稱') { $eq = $got.StartsWith([string]$w) -and $got.Length -eq ([string]$w).Length + 1 }    # Cooper leaves half a character at the cut
            if (-not $eq) { "明細 $f" }
        }
    }
}

# What would be written for a day; writes nothing. Refusals come back in .Refuse.
function Get-CooperListPlan {
    param([Parameter(Mandatory)][datetime]$Date, [string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot)
    $roc = ConvertTo-RocDateString $Date.Date
    $plan = [pscustomobject]@{ Date = $Date.Date; Roc = $roc; Records = @(); Refuse = ''; Constants = $null; MainRoot = $MainRoot; E2Root = $E2Root }
    if ($Date.Date -ge (Get-Date).Date) { $plan.Refuse = '今天的就診要等隔天才能產生上傳清單（還在看診，病歷還沒寫完）。'; return $plan }
    if ((Get-ListDayState $roc $E2Root).Exists) { $plan.Refuse = "$($Date.ToString('yyyy/MM/dd')) 已經有上傳清單了，沒有再產生。病歷後來改過的話，用「重新產生上傳清單」。"; return $plan }
    $src = Read-ListSource -From $roc -MainRoot $MainRoot -E2Root $E2Root
    $visits = @($src.Visits | Where-Object { Test-ListVisit $_ } | Sort-Object { [int]$_['IKEY'] })
    if (-not $visits.Count) { $plan.Refuse = "$($Date.ToString('yyyy/MM/dd')) 沒有要申報的就診。"; return $plan }
    $plan.Records = @($visits | ForEach-Object { New-ListRecord $src $_ })
    $bad = @($plan.Records | Where-Object { $_.Problems.Count })
    if ($bad.Count) { $plan.Refuse = "$($Date.ToString('yyyy/MM/dd')) 有 $($bad.Count) 筆就診程式沒有把握寫對（$((@($bad | ForEach-Object { $_.Problems }) | Select-Object -Unique) -join '、')），這一天請在 Cooper 用「1.資料轉入選取」產生。" ; return $plan }
    # Values that are the same on every record of the clinic, from the newest one Cooper made.
    $last = @([FastDbf]::Scan((Join-Path $E2Root 'E_rc11.DBF'), [string[]]@('醫事機構號', '院所名稱', '建檔日期', '操作電腦'), '就醫日期', (ConvertTo-RocDateString $Date.AddDays(-120)), '9999999', $null, $null) | Where-Object { $_[2].Trim() -and -not (Test-ListMadeHere $_[3].Trim()) })
    if (-not $last.Count) { $plan.Refuse = '找不到 Cooper 自己產生的上傳清單，不知道院所名稱和機構代號要填什麼。'; return $plan }
    $plan.Constants = @{ Clinic = $last[-1][0].Trim(); ClinicName = $last[-1][1].Trim() }
    return $plan
}
function Get-ListDayState([string]$Roc, [string]$E2Root) {
    $b = @([FastDbf]::Scan((Join-Path $E2Root 'E_rc10.DBF'), [string[]]@('產生日期'), '產生日期', $Roc, $Roc, $null, $null)).Count
    $m = @([FastDbf]::Scan((Join-Path $E2Root 'E_rc11.DBF'), [string[]]@('就醫日期'), '就醫日期', $Roc, $Roc, $null, $null)).Count
    return [pscustomobject]@{ Exists = ($b -gt 0 -or $m -gt 0); Batches = $b; Records = $m }
}

function Backup-CooperListTables([string]$Root) {
    $dest = Join-Path "$PSScriptRoot\cooper_backup" ((Get-Date -Format 'yyyyMMdd_HHmmss') + '_before_list')
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    foreach ($f in (Get-ChildItem -LiteralPath $Root -File | Where-Object { $_.Name -match '^e_rc1([012]|1_changed)\.(dbf|cdx|fpt)$' })) {
        $in = [IO.File]::Open($f.FullName, 'Open', 'Read', 'ReadWrite')
        try { $out = [IO.File]::Create((Join-Path $dest $f.Name)); try { $in.CopyTo($out, 4MB) } finally { $out.Close() } } finally { $in.Close() }
    }
    foreach ($t in 'E_rc10', 'E_rc11', 'E_rc12') {
        $p = Join-Path $dest "$t.DBF"; $h = New-Object byte[] 12; $fs = [IO.File]::OpenRead($p); try { [void]$fs.Read($h, 0, 12); $len = $fs.Length } finally { $fs.Close() }
        $need = [long][BitConverter]::ToUInt16($h, 8) + [long][BitConverter]::ToInt32($h, 4) * [BitConverter]::ToUInt16($h, 10)
        if ($len -ne $need -and $len -ne $need + 1) { throw "$t 的備份跟檔頭的筆數對不上（可能正好有人在寫入），沒有寫入任何東西，請再試一次。" }
    }
    # Only folders this function made: its name pattern, and nothing but these tables inside.
    $old = @(Get-ChildItem -LiteralPath "$PSScriptRoot\cooper_backup" -Directory | Where-Object { $_.Name -match '^\d{8}_\d{6}_before_list$' } | Sort-Object Name -Descending | Select-Object -Skip $script:ListBackupKeep)
    foreach ($d in $old) { if (-not @(Get-ChildItem -LiteralPath $d.FullName -Force | Where-Object { $_.PSIsContainer -or $_.Name -notmatch '^e_rc1([012]|1_changed)\.(dbf|cdx|fpt)$' }).Count) { try { Remove-Item -LiteralPath $d.FullName -Recurse -Force } catch {} } }
    return $dest
}

# Held open = this PC is writing. The server lets go of it by itself if the PC dies.
function Enter-CooperListLock([string]$Root) {
    try { return New-Object IO.FileStream((Join-Path $Root 'attachment_tool_list.lock'), [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None, 16, [IO.FileOptions]::DeleteOnClose) }
    catch { throw '另一台電腦（或另一個視窗）正在產生上傳清單，這裡先不寫入。' }
}
# Days this tool began and never finished: E_rc11 rows with its mark on a day with no E_rc10
# row at all. Call it with the lock held. A day that has any E_rc10 row is never touched.
function Clear-CooperListLeftover([string]$Root) {
    $since = ConvertTo-RocDateString (Get-Date).AddDays(-60)
    $mine = @([FastDbf]::Scan((Join-Path $Root 'E_rc11.DBF'), [string[]]@('就醫日期', 'O_IKEY', '操作電腦'), '就醫日期', $since, '9999999', $null, $null) | Where-Object { Test-ListMadeHere $_[2].Trim() })
    if (-not $mine.Count) { return @() }
    $have = [System.Collections.Generic.HashSet[string]]::new([string[]]@([FastDbf]::Scan((Join-Path $Root 'E_rc10.DBF'), [string[]]@('產生日期'), '產生日期', $since, '9999999', $null, $null) | ForEach-Object { $_[0] }))
    $left = @($mine | Where-Object { -not $have.Contains($_[0]) })
    if (-not $left.Count) { return @() }
    $conn = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$Root;Collating Sequence=machine;"); $conn.Open()
    try {
        foreach ($r in $left) {
            foreach ($t in 'E_rc12', 'E_rc11') {
                $c = $conn.CreateCommand(); $c.CommandText = "DELETE FROM $t WHERE O_IKEY = ? AND 操作電腦 = ?"
                $p = $c.Parameters.Add('k', [System.Data.OleDb.OleDbType]::Integer); $p.Value = [int]$r[1]; $p = $c.Parameters.Add('m', [System.Data.OleDb.OleDbType]::VarChar); $p.Value = $r[2].Trim()
                [void]$c.ExecuteNonQuery()
            }
        }
    } finally { $conn.Close() }
    return @($left | ForEach-Object { $_[0] } | Sort-Object -Unique)
}
# The unfinished days, taken out under the lock. Nothing is locked or written when there are none.
function Repair-CooperListLeftover([string]$Root = $script:Site.CooperDataRoot) {
    $lock = Enter-CooperListLock $Root
    try { return @(Clear-CooperListLeftover $Root) } finally { $lock.Dispose() }
}

function Assert-ListTextFits($Records, [string]$Root) {
    # Every text must fit its field and be writable in Big5.
    $len = @{}; foreach ($t in 'E_rc11', 'E_rc12') { foreach ($f in (Get-ListFields (Join-Path $Root "$t.DBF"))) { $len["$t.$($f.Name)"] = $f } }
    $check = { param($t, $k, $v)
        if (-not $len.ContainsKey("$t.$k")) { throw "Cooper 的 $t 沒有「$k」這個欄位了（可能更新過），沒有寫入任何東西。" }
        if ($v -is [string] -and $v) {
            if ($script:ListEnc.GetString($script:ListEnc.GetBytes($v)) -cne $v) { throw "「$k」裡有 Cooper 存不下的字，沒有寫入任何東西。這一天請在 Cooper 用「1.資料轉入選取」產生。" }
            if ($len["$t.$k"].Type -eq 'C' -and $script:ListEnc.GetByteCount($v) -gt $len["$t.$k"].Len) { throw "「$k」超過欄位長度，沒有寫入任何東西。" }
        } }
    foreach ($r in $Records) { foreach ($k in $r.Main.Keys) { & $check 'E_rc11' $k $r.Main[$k] }; foreach ($l in $r.Lines) { foreach ($k in $l.Keys) { & $check 'E_rc12' $k $l[$k] } } }
}
function Add-ListParameter($Cmd, [string]$Field, $Value) {
    $type = $(if ($Field -in $script:ListMemoFields -or $Field -in '變更前', '變更後') { [System.Data.OleDb.OleDbType]::LongVarChar } elseif ($Value -is [bool]) { [System.Data.OleDb.OleDbType]::Boolean } elseif ($Value -is [int]) { [System.Data.OleDb.OleDbType]::Integer } elseif ($Value -is [double]) { [System.Data.OleDb.OleDbType]::Double } elseif ($Value -is [datetime]) { [System.Data.OleDb.OleDbType]::DBTimeStamp } else { [System.Data.OleDb.OleDbType]::VarChar })
    $p = $Cmd.Parameters.Add("p$($Cmd.Parameters.Count)", $type); $p.Value = $(if ($null -eq $Value) { '' } else { $Value })
}
# The rows as they go into the tables: what the chart decides plus what every row has.
function New-ListMainRow($Rec, $Constants, [string]$Stamp, [string]$Pc) {
    $row = [ordered]@{}; foreach ($k in $Rec.Main.Keys) { if ($Rec.Main[$k] -isnot [string] -or $Rec.Main[$k]) { $row[$k] = $Rec.Main[$k] } }
    $row.抽查SW = $false; $row.選取 = $false; $row.產生次數 = 1; $row.醫事機構號 = $Constants.Clinic; $row.院所名稱 = $Constants.ClinicName; $row.建檔日期 = $Stamp; $row.操作電腦 = $Pc
    return $row
}
function New-ListLineRow($Rec, $Line, $Constants, [string]$Roc, [string]$Stamp, [string]$Pc) {
    $row = [ordered]@{}; foreach ($k in $Line.Keys) { if ($Line[$k] -isnot [string] -or $Line[$k]) { $row[$k] = $Line[$k] } }
    $row.醫事機構號 = $Constants.Clinic; $row.就醫日期 = $Roc; $row.病歷編號 = $Rec.Main.病歷編號; $row.就診次數 = $Rec.Main.就診次數; $row.O_IKEY = $Rec.Main.O_IKEY; $row.建檔日期 = $Stamp; $row.操作電腦 = $Pc
    return $row
}
function Get-ListImageFolder($Rec, [string]$Roc, [string]$Root) {
    return Join-Path $Root ('{0}\{1}\{2}_{3}_{4}_{5:D3}' -f $Roc.Substring(0, 3), $Roc, $Rec.Main.姓名.Replace(' ', '_'), $Rec.Main.出生日期, $Rec.Main.病歷編號, $Rec.Main.就診次數)
}
function Invoke-ListInsert($Conn, [string]$Table, $Row) {
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = "INSERT INTO $Table (" + (@($Row.Keys) -join ', ') + ') VALUES (' + ((1..$Row.Count | ForEach-Object { '?' }) -join ', ') + ')'
    foreach ($k in $Row.Keys) {
        Add-ListParameter $cmd $k $Row[$k]
    }
    if ($cmd.ExecuteNonQuery() -ne 1) { throw "$Table 沒有寫進去。" }
}

# Writes the day. $WriteRoot is the real e2_data, or a practice copy of it.
function New-CooperUploadList {
    param([Parameter(Mandatory)]$Plan, [string]$WriteRoot = $script:Site.CooperDataRoot)
    if ([IntPtr]::Size -ne 4) { throw '產生上傳清單要用 32-bit PowerShell 執行（VFP 驅動只有 32-bit）。' }
    if ($Plan.Refuse) { throw $Plan.Refuse }
    $real = $WriteRoot.TrimEnd('\') -ieq $script:Site.CooperDataRoot.TrimEnd('\')
    if ($real) { Assert-CooperCompatible }
    if (-not $script:ListRulesDone) { $script:ListRulesDone = Test-CooperListRules -MainRoot $Plan.MainRoot -E2Root $Plan.E2Root }
    $rules = $script:ListRulesDone
    if (-not $rules.Ok) { throw "產生前的比對沒有通過，沒有寫入任何東西。$($rules.Detail) 這一天請在 Cooper 用「1.資料轉入選取」產生。" }
    Assert-ListTextFits $Plan.Records $WriteRoot

    $lock = Enter-CooperListLock $WriteRoot
    try {
        if ($real -and -not $script:ListBackupDone) { $script:ListBackupDone = Backup-CooperListTables $WriteRoot }
        $backup = $(if ($real) { $script:ListBackupDone } else { '' })
        if ((Get-ListDayState $Plan.Roc $WriteRoot).Exists) { throw "$($Plan.Roc) 剛剛已經有人產生了上傳清單，沒有再寫入。" }
        $pc = Limit-ListText "$env:COMPUTERNAME # $script:ListPcMark" 30
        $made = New-Object System.Collections.ArrayList; $dirs = New-Object System.Collections.ArrayList
        $conn = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$WriteRoot;Collating Sequence=machine;")
        $conn.Open()
        try {
            $c = $conn.CreateCommand(); $c.CommandText = 'SET NULL OFF'; [void]$c.ExecuteNonQuery()    # a column not named is blank, as in Cooper's rows
            foreach ($r in $Plan.Records) {
                $stamp = Get-Date -Format 'yyyyMMddHHmmss'
                [void]$made.Add($r.Main.O_IKEY)
                Invoke-ListInsert $conn 'E_rc11' (New-ListMainRow $r $Plan.Constants $stamp $pc)
                foreach ($l in $r.Lines) { Invoke-ListInsert $conn 'E_rc12' (New-ListLineRow $r $l $Plan.Constants $Plan.Roc $stamp $pc) }
            }
            foreach ($r in $Plan.Records) {
                if (-not ($r.Main.X_RAY -or $r.Main.附件)) { continue }
                $dir = Get-ListImageFolder $r $Plan.Roc $WriteRoot
                if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null; [void]$dirs.Add($dir) }
            }
            $n = $Plan.Records.Count
            Invoke-ListInsert $conn 'E_rc10' ([ordered]@{ 產生日期 = $Plan.Roc; 機構代號 = $Plan.Constants.Clinic; 日期條件 = '就醫日期'; 異動日期起 = $Plan.Roc; 異動日期止 = $Plan.Roc; 件數總計 = $n; 未上傳件數 = $n; 未加簽件數 = $n; 產生次數 = 1; 建檔日期 = (Get-Date -Format 'yyyyMMddHHmmss'); 操作電腦 = $pc })
            $conn.Close()
            $wrong = @(Test-CooperListWritten $Plan $WriteRoot)
            if ($wrong.Count) { throw "寫入後讀回來跟要寫的不一樣（$(($wrong | Select-Object -Unique -First 6) -join '、')）。" }
        } catch {
            $why = $_.Exception.Message; $undo = '這次寫的已經全部退掉。'
            try {
                if ($conn.State -ne 'Open') { $conn.Open() }
                foreach ($t in 'E_rc12', 'E_rc11') { foreach ($k in $made) { $c = $conn.CreateCommand(); $c.CommandText = "DELETE FROM $t WHERE O_IKEY = ? AND 操作電腦 = ?"; $p = $c.Parameters.Add('k', [System.Data.OleDb.OleDbType]::Integer); $p.Value = $k; $p = $c.Parameters.Add('m', [System.Data.OleDb.OleDbType]::VarChar); $p.Value = $pc; [void]$c.ExecuteNonQuery() } }
                $c = $conn.CreateCommand(); $c.CommandText = 'DELETE FROM E_rc10 WHERE 產生日期 = ? AND 操作電腦 = ?'; $p = $c.Parameters.Add('d', [System.Data.OleDb.OleDbType]::VarChar); $p.Value = $Plan.Roc; $p = $c.Parameters.Add('m', [System.Data.OleDb.OleDbType]::VarChar); $p.Value = $pc; [void]$c.ExecuteNonQuery()
                foreach ($d in $dirs) { if ((Test-Path -LiteralPath $d) -and -not @([IO.Directory]::GetFileSystemEntries($d)).Count) { Remove-Item -LiteralPath $d -Force } }
                if ((Get-ListDayState $Plan.Roc $WriteRoot).Exists) { $undo = "這次寫的沒有退乾淨，請到 Cooper 用「刪除」把 $($Plan.Roc) 的清單刪掉。備份在 $backup" }
            } catch { $undo = "退回時又出錯（$($_.Exception.Message)），請到 Cooper 用「刪除」把 $($Plan.Roc) 的清單刪掉。備份在 $backup" }
            throw "產生 $($Plan.Date.ToString('yyyy/MM/dd')) 的上傳清單失敗：$why $undo"
        } finally { if ($conn.State -eq 'Open') { $conn.Close() } }
        if ($real) { [IO.File]::AppendAllText("$PSScriptRoot\cooper_backup\list_log.csv", "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),$($Plan.Roc),$($Plan.Records.Count),$backup`r`n", (New-Object Text.UTF8Encoding($false))) }
        return [pscustomobject]@{ Roc = $Plan.Roc; Date = $Plan.Date; Count = $Plan.Records.Count; Lines = (@($Plan.Records | ForEach-Object { $_.Lines.Count }) | Measure-Object -Sum).Sum; Folders = $dirs.Count; Backup = $backup; Rules = $rules.Detail }
    } finally { $lock.Dispose() }
}

# Reads the day back with the independent reader and compares every field. Returns what differs.
function Test-CooperListWritten($Plan, [string]$Root) {
    $rows = @(Read-ListRows (Join-Path $Root 'E_rc11.DBF') '就醫日期' $Plan.Roc $Plan.Roc $null $null)
    if ($rows.Count -ne $Plan.Records.Count) { "主檔筆數 $($rows.Count)／$($Plan.Records.Count)"; return }
    $by = @{}; foreach ($r in $rows) { $by[$r['O_IKEY']] = $r }
    $memo = [FastDbf]::ReadMemos((Join-Path $Root 'E_rc11.FPT'), [int[]]@($rows | ForEach-Object { $r = $_; foreach ($f in $script:ListMemoFields) { [int]$r[$f] } }))
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($by.Keys))
    $lines = @{}; foreach ($r in (Read-ListRows (Join-Path $Root 'E_rc12.DBF') '' '' '' ([string[]]@('O_IKEY')) $keys)) { if (-not $lines.ContainsKey($r['O_IKEY'])) { $lines[$r['O_IKEY']] = New-Object System.Collections.ArrayList }; [void]$lines[$r['O_IKEY']].Add($r) }
    foreach ($rec in $Plan.Records) { $r = $by[[string]$rec.Main.O_IKEY]; if (-not $r) { '少了一筆就診'; continue }; Compare-ListRecord $rec $r $lines[$r['O_IKEY']] $memo }
    $b = @(Read-ListRows (Join-Path $Root 'E_rc10.DBF') '產生日期' $Plan.Roc $Plan.Roc $null $null)
    if ($b.Count -ne 1 -or [int]$b[0]['件數總計'] -ne $Plan.Records.Count) { '批次記錄' }
}

# Days of a range with claimable visits and no list yet, for the page and the notices. Counts only.
function Get-CooperListMissingDays {
    param([Parameter(Mandatory)][datetime]$From, [Parameter(Mandatory)][datetime]$To, [string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot)
    if ($To.Date -ge (Get-Date).Date) { $To = (Get-Date).Date.AddDays(-1) }
    if ($To -lt $From) { return @() }
    $a = ConvertTo-RocDateString $From.Date; $z = ConvertTo-RocDateString $To.Date
    $have = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $E2Root 'E_rc10.DBF'), [string[]]@('產生日期'), '產生日期', $a, $z, $null, $null)) { [void]$have.Add($r[0]) }
    foreach ($r in [FastDbf]::Scan((Join-Path $E2Root 'E_rc11.DBF'), [string[]]@('就醫日期'), '就醫日期', $a, $z, $null, $null)) { [void]$have.Add($r[0]) }
    $n = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $MainRoot 'operate.DBF'), [string[]]@('就診日期', '申報金額'), '就診日期', $a, $z, $null, $null)) { if (-not $have.Contains($r[0]) -and (ConvertTo-ListNumber $r[1]) -gt 0) { $n[$r[0]] = 1 + [int]$n[$r[0]] } }
    return @($n.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ Roc = $_; Date = [datetime]::new(1911 + [int]$_.Substring(0, 3), [int]$_.Substring(3, 2), [int]$_.Substring(5, 2)); Visits = $n[$_] } })
}
