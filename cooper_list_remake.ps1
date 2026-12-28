# cooper_list_remake.ps1
# Makes the upload list of a day again (2026-12-28, the clinic: 「可以再加個重新產生上傳清單的
# 功能嗎」): the list keeps its own copy of the chart, so a finding or a correction typed after
# the list was made is not in it. 32-bit PowerShell (VFP OLE DB). Needs what
# cooper_list_write.ps1 needs, and that file itself, dot-sourced first.
#
# What Cooper's own 「重新產生」 does (cooper_xemr.exe, comparestatus2), and what this does:
#   - Cooper makes every row of the day again and carries the user's ticks over. Here a visit
#     whose chart did not change since its row was made is not touched at all; of a changed one
#     only the fields that differ are written. The result is the same, with less to go wrong
#     (2026/11-12: 1,088 of 1,090 unchanged visits work out identical in every field).
#   - 選取, 抽查SW, X_RAY and 附件 stay as they are; X_RAY / 附件 are only ever added, and only when
#     the treatment lines changed.
#   - each difference in a field Cooper compares goes into E_rc11_Changed, so it shows in
#     「D.變動資料查詢」 with the text before and after.
#   - E_rc13 (the attached images) and the image folders are never touched: they hang on
#     O_IKEY, which stays.
# Left to Cooper itself (the whole day): any visit of the day signed, waiting to be signed or
# uploaded, a visit that is no longer claimed, a changed name or birthday (the image folder is
# named after them), more than one batch row, or a chart this program is not sure how to write.
# A day cut short (power, a PC shut down) is simply made again: what is done already no longer
# differs. The treatment lines go first and the E_rc11 row last, so it stays on the page until then.

# The fields Cooper compares and shows; the rest is updated without a word.
$script:ListShownFields = '病歷編號', '就診次數', '就醫日期', '結束日期', '出生日期', '健保卡序號', '姓名', 'X00127C', 'X_RAY', '附件', '醫師姓名', '醫師代號', '醫身份證號', '姓名2', '身份證號',
    '身份', '生日', '性別', '住宅電話', '行動電話', '連絡地址', 'EMAIL', '初診日期', '掛號時間', '完診時間', 'ICD', 'ICD1', 'ICD2', 'ICD3', 'ICD4', 'ICD5', '調劑方式', '給藥日份', '主訴', '就診註記', '醫囑暨總結'

# The lists of the days as they are now.
function Read-ListStored([string]$From, [string]$To, [string]$E2Root) {
    $s = @{ Main = @{}; Lines = @{}; Memo = @{}; Batch = @{} }
    $rows = @(Read-ListRows (Join-Path $E2Root 'E_rc11.DBF') '就醫日期' $From $To $null $null)
    foreach ($r in $rows) { $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if ($s.Main.ContainsKey($k)) { $r['重複'] = 'T' }; $s.Main[$k] = $r }
    foreach ($r in (Read-ListRows (Join-Path $E2Root 'E_rc10.DBF') '產生日期' $From $To $null $null)) { $s.Batch[$r['產生日期']] = 1 + [int]$s.Batch[$r['產生日期']] }
    if (-not $rows.Count) { return $s }
    $s.Memo = [FastDbf]::ReadMemos((Join-Path $E2Root 'E_rc11.FPT'), [int[]]@($rows | ForEach-Object { $r = $_; foreach ($f in $script:ListMemoFields) { [int]$r[$f] } }))
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($rows | ForEach-Object { $_['O_IKEY'] }))
    foreach ($r in (Read-ListRows (Join-Path $E2Root 'E_rc12.DBF') '' '' '' ([string[]]@('O_IKEY')) $keys)) { if (-not $s.Lines.ContainsKey($r['O_IKEY'])) { $s.Lines[$r['O_IKEY']] = New-Object System.Collections.ArrayList }; [void]$s.Lines[$r['O_IKEY']].Add($r) }
    return $s
}

# What would be written: one entry per visit that differs. Shown = Cooper would call it changed
# (a new time stamp alone is not). Refuse = day -> why that day is left to Cooper.
function Get-CooperListChanges {
    param([Parameter(Mandatory)][string]$From, [string]$To = $From, [string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot)
    $src = Read-ListSource -From $From -To $To -MainRoot $MainRoot -E2Root $E2Root
    $old = Read-ListStored $From $To $E2Root
    $res = [pscustomobject]@{ Entries = @(); Refuse = @{}; Old = $old }
    $no = { param($roc, $why) if (-not $res.Refuse.ContainsKey($roc)) { $res.Refuse[$roc] = $why } }
    foreach ($d in $old.Batch.Keys) { if ($old.Batch[$d] -ne 1) { & $no $d "這一天有 $($old.Batch[$d]) 批清單" } }
    foreach ($r in $old.Main.Values) {
        $d = $r['就醫日期']
        if (-not $old.Batch.ContainsKey($d)) { & $no $d '這一天的清單是用別的日期條件產生的' }
        if ($r['重複']) { & $no $d '同一次就診在清單裡有兩筆' }
        if ($r['已上傳'] -or $r['簽章狀態'] -or $r['簽章時間'] -or $r['XML_檔名'] -or $r['狀態'] -ne '新增') { & $no $d '有病歷已經加簽、送待簽區或上傳過' }
    }
    $seen = @{}; $out = New-Object System.Collections.ArrayList
    foreach ($v in $src.Visits) {
        if (-not (Test-ListVisit $v)) { continue }
        $roc = $v['就診日期']; $k = "$($v['病歷編號'])|$([int]$v['就診次數'])"; $c = $old.Main[$k]
        if (-not $c) {
            if (-not $old.Batch.ContainsKey($roc)) { continue }    # a day without a list: 「逐日寫入上傳清單」
            $rec = New-ListRecord $src $v
            if ($rec.Problems.Count) { & $no $roc "程式沒有把握寫對（$($rec.Problems -join '、')）" }
            [void]$out.Add([pscustomobject]@{ Roc = $roc; Key = $k; New = $true; Rec = $rec; Row = $null; OldLines = @(); Fields = @(); Lines = $false; Shown = $true }); continue
        }
        $seen[$k] = $true; $made = $c['建檔日期']; $p = $src.Patient[$v['病歷編號']]
        if (-not ($v['異動日期14'] -gt $made -or ($p -and $p['異動日期14'] -gt $made) -or @($src.Chart[$k] | Where-Object { $_ -and $_['異動日期14'] -gt $made }).Count)) { continue }
        $rec = New-ListRecord $src $v; $lines = @($old.Lines[$c['O_IKEY']] | Where-Object { $_ })
        $diff = @(Compare-ListRecord $rec $c $lines $old.Memo -IgnoreTicks); if (-not $diff.Count) { continue }
        if ($rec.Problems.Count) { & $no $roc "程式沒有把握寫對（$($rec.Problems -join '、')）" }
        $fields = @($diff | Where-Object { $_ -like '主檔 *' } | ForEach-Object { $_.Substring(3) }); $ld = @($diff | Where-Object { $_ -like '明細*' }).Count -gt 0
        if (@($fields | Where-Object { $_ -in '姓名', '出生日期', '姓名2', '就醫日期', 'O_IKEY' }).Count) { & $no $roc '有病患的姓名、生日或就診改過，圖檔資料夾的名稱也要跟著改' }
        if ($ld) { foreach ($t in 'X_RAY', '附件') { if ($rec.Main[$t] -and $c[$t] -ne 'T') { $fields += $t } } }
        [void]$out.Add([pscustomobject]@{ Roc = $roc; Key = $k; New = $false; Rec = $rec; Row = $c; OldLines = $lines; Fields = $fields; Lines = $ld; Shown = ($ld -or @($fields | Where-Object { $_ -in $script:ListShownFields }).Count -gt 0) })
    }
    foreach ($k in $old.Main.Keys) { if (-not $seen[$k]) { & $no $old.Main[$k]['就醫日期'] '清單裡有就診已經刪除、改日期或不申報了' } }
    $res.Entries = $out.ToArray(); return $res
}

# Days of a range whose list is older than the chart, for the window. Counts only.
# Late: past the 20th of the next month, when the clinic sends the claim (the assistant, 2026-12-28).
function Get-CooperListRemakeDays {
    param([Parameter(Mandatory)][datetime]$From, [datetime]$To = (Get-Date).Date.AddDays(-1), [string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot)
    if ($To.Date -ge (Get-Date).Date) { $To = (Get-Date).Date.AddDays(-1) }
    $ch = Get-CooperListChanges -From (ConvertTo-RocDateString $From.Date) -To (ConvertTo-RocDateString $To.Date) -MainRoot $MainRoot -E2Root $E2Root
    return @($ch.Entries | Where-Object { $_.Shown } | Group-Object Roc | Sort-Object Name | ForEach-Object {
        $d = [datetime]::new(1911 + [int]$_.Name.Substring(0, 3), [int]$_.Name.Substring(3, 2), [int]$_.Name.Substring(5, 2))
        [pscustomobject]@{ Roc = $_.Name; Date = $d; Count = $_.Count; Added = @($_.Group | Where-Object { $_.New }).Count; Refuse = [string]$ch.Refuse[$_.Name]; Late = (Get-Date).Date -gt [datetime]::new($d.Year, $d.Month, 20).AddMonths(1) }
    })
}

# A stored value (text, as Read-ListRows gives it) as the type its field has, to put it back.
function ConvertTo-ListTyped($Field, [string]$Text) {
    if ($Field.Type -eq 'L') { return ($Text -eq 'T') }
    if ($Field.Type -eq 'I') { return [int](ConvertTo-ListNumber $Text) }
    if ($Field.Type -in 'N', 'F', 'B', 'Y') { return [double](ConvertTo-ListNumber $Text) }
    return $Text
}
function Set-ListMain($Conn, [int]$Key, $Values) {
    $cmd = $Conn.CreateCommand(); $cmd.CommandText = 'UPDATE E_rc11 SET ' + ((@($Values.Keys) | ForEach-Object { "$_ = ?" }) -join ', ') + ' WHERE O_IKEY = ?'
    foreach ($k in $Values.Keys) { Add-ListParameter $cmd $k $Values[$k] }; Add-ListParameter $cmd 'O_IKEY' $Key
    if ($cmd.ExecuteNonQuery() -ne 1) { throw 'E_rc11 沒有更新到剛好一筆。' }
}
function Invoke-ListDelete($Conn, [string]$Table, [string]$Where, $Values) {
    $cmd = $Conn.CreateCommand(); $cmd.CommandText = "DELETE FROM $Table WHERE $Where"; foreach ($v in $Values) { Add-ListParameter $cmd 'v' $v }; return $cmd.ExecuteNonQuery()
}
# A blank tick means the same as an unticked one, and an UPDATE cannot write it back as blank.
function Get-ListRowText($Row) { return (@($Row.Keys | Sort-Object | ForEach-Object { "$_=$(if ($_ -in 'X_RAY', '附件', 'X00127C' -and -not $Row[$_]) { 'F' } else { $Row[$_] })" }) -join "`t") }

# Makes one day again. $WriteRoot is the real e2_data, or a practice copy of it.
function Update-CooperUploadList {
    param([Parameter(Mandatory)][datetime]$Date, [string]$MainRoot = $script:Site.CooperRoot, [string]$WriteRoot = $script:Site.CooperDataRoot)
    if ([IntPtr]::Size -ne 4) { throw '重新產生上傳清單要用 32-bit PowerShell 執行（VFP 驅動只有 32-bit）。' }
    if ($Date.Date -ge (Get-Date).Date) { throw '今天的就診還在看診，不能重新產生。' }
    $roc = ConvertTo-RocDateString $Date.Date; $day = $Date.ToString('yyyy/MM/dd'); $own = '請在 Cooper 選這一天按「重新產生」。'
    $real = $WriteRoot.TrimEnd('\') -ieq $script:Site.CooperDataRoot.TrimEnd('\')
    if ($real) { Assert-CooperCompatible }
    if (-not $script:ListRulesDone) { $script:ListRulesDone = Test-CooperListRules -MainRoot $MainRoot }
    if (-not $script:ListRulesDone.Ok) { throw "重新產生前的比對沒有通過，沒有寫入任何東西。$($script:ListRulesDone.Detail) $own" }

    $lock = Enter-CooperListLock $WriteRoot
    try {
        if ($real -and -not $script:ListBackupDone) { $script:ListBackupDone = Backup-CooperListTables $WriteRoot }
        $backup = $(if ($real) { $script:ListBackupDone } else { '' })
        if (-not (Get-ListDayState $roc $WriteRoot).Exists) { throw "$day 還沒有上傳清單，請用「逐日寫入上傳清單」。" }
        $ch = Get-CooperListChanges -From $roc -MainRoot $MainRoot -E2Root $WriteRoot; $old = $ch.Old
        if ($ch.Refuse.ContainsKey($roc)) { throw "$day 沒有重新產生：$($ch.Refuse[$roc])。$own" }
        $todo = @($ch.Entries)
        if (-not $todo.Count) { return [pscustomobject]@{ Roc = $roc; Date = $Date.Date; Count = 0; Shown = 0; Added = 0; Backup = $backup } }
        Assert-ListTextFits @($todo | ForEach-Object { $_.Rec }) $WriteRoot
        $fld = @{}; foreach ($t in 'E_rc11', 'E_rc12') { $fld[$t] = @{}; foreach ($f in (Get-ListFields (Join-Path $WriteRoot "$t.DBF"))) { $fld[$t][$f.Name] = $f } }
        $logFields = @(Get-ListFields (Join-Path $WriteRoot 'E_rc11_Changed.DBF') | ForEach-Object { $_.Name })
        foreach ($f in '就醫日期', '病歷編號', '病患姓名', '欄位名稱', '變更前', '變更後', '發生日期') { if ($logFields -notcontains $f) { throw "Cooper 的變更記錄沒有「$f」這個欄位了（可能更新過），沒有寫入任何東西。$own" } }

        $any = @($old.Main.Values)[0]; $const = @{ Clinic = $any['醫事機構號']; ClinicName = $any['院所名稱'] }
        $pc = Limit-ListText "$env:COMPUTERNAME # $script:ListPcMark" 30; $now = Get-Date; $now = $now.AddTicks(-($now.Ticks % [TimeSpan]::TicksPerSecond)); $stamp = $now.ToString('yyyyMMddHHmmss')
        $begun = New-Object System.Collections.ArrayList; $dirs = New-Object System.Collections.ArrayList; $counted = $false
        $added = @($todo | Where-Object { $_.New })
        $conn = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$WriteRoot;Collating Sequence=machine;"); $conn.Open()
        try {
            $c = $conn.CreateCommand(); $c.CommandText = 'SET NULL OFF'; [void]$c.ExecuteNonQuery()
            foreach ($e in $todo) {
                [void]$begun.Add($e); $key = [int]$e.Rec.Main.O_IKEY
                if ($e.New) {
                    foreach ($l in $e.Rec.Lines) { Invoke-ListInsert $conn 'E_rc12' (New-ListLineRow $e.Rec $l $const $roc $stamp $pc) }
                    Invoke-ListInsert $conn 'E_rc11' (New-ListMainRow $e.Rec $const $stamp $pc)
                    continue
                }
                if ($e.Lines) {
                    if ((Invoke-ListDelete $conn 'E_rc12' 'O_IKEY = ?' @($key)) -ne $e.OldLines.Count) { throw '清單的處置明細筆數跟剛才讀到的不一樣。' }
                    foreach ($l in $e.Rec.Lines) { Invoke-ListInsert $conn 'E_rc12' (New-ListLineRow $e.Rec $l $const $roc $stamp $pc) }
                }
                foreach ($x in (Get-ListChangeLog $e $old.Memo $now)) { Invoke-ListInsert $conn 'E_rc11_Changed' $x }
                $set = [ordered]@{}; foreach ($f in $e.Fields) { $set[$f] = $e.Rec.Main[$f] }; $set.建檔日期 = $stamp; $set.操作電腦 = $pc
                Set-ListMain $conn $key $set
            }
            foreach ($e in $added) {
                if (-not ($e.Rec.Main.X_RAY -or $e.Rec.Main.附件)) { continue }
                $dir = Get-ListImageFolder $e.Rec $roc $WriteRoot
                if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null; [void]$dirs.Add($dir) }
            }
            if ($added.Count) { $counted = $true; Add-ListBatchCount $conn $roc $added.Count }
            $conn.Close()
            $wrong = @(Test-CooperListRemade $roc $todo $old $WriteRoot)
            if ($wrong.Count) { throw "寫入後讀回來跟要寫的不一樣（$(($wrong | Select-Object -Unique -First 6) -join '、')）。" }
        } catch {
            $why = $_.Exception.Message; $undo = '已經全部恢復成原來的清單。'
            try {
                if ($conn.State -ne 'Open') { $conn.Open(); $c = $conn.CreateCommand(); $c.CommandText = 'SET NULL OFF'; [void]$c.ExecuteNonQuery() }
                foreach ($e in $begun) {
                    $key = [int]$e.Rec.Main.O_IKEY
                    if ($e.New) { foreach ($t in 'E_rc12', 'E_rc11') { [void](Invoke-ListDelete $conn $t 'O_IKEY = ? AND 操作電腦 = ? AND 建檔日期 = ?' @($key, $pc, $stamp)) }; continue }
                    $set = [ordered]@{}; foreach ($f in @($e.Fields) + '建檔日期' + '操作電腦') { $set[$f] = $(if ($f -in $script:ListMemoFields) { [string]$old.Memo[[int]$e.Row[$f]] } else { ConvertTo-ListTyped $fld.E_rc11[$f] $e.Row[$f] }) }
                    Set-ListMain $conn $key $set
                    if ($e.Lines) {
                        [void](Invoke-ListDelete $conn 'E_rc12' 'O_IKEY = ?' @($key))
                        foreach ($l in $e.OldLines) { $row = [ordered]@{}; foreach ($f in $fld.E_rc12.Keys) { if ($fld.E_rc12[$f].Type -eq '0' -or -not $l[$f]) { continue }; $v = ConvertTo-ListTyped $fld.E_rc12[$f] ([string]$l[$f]); if ($v -isnot [string] -or $v) { $row[$f] = $v } }; Invoke-ListInsert $conn 'E_rc12' $row }
                    }
                    [void](Invoke-ListDelete $conn 'E_rc11_Changed' '就醫日期 = ? AND 病歷編號 = ? AND 發生日期 = ?' @($roc, $e.Rec.Main.病歷編號, $now))
                }
                if ($counted) { Add-ListBatchCount $conn $roc (-$added.Count) }
                foreach ($d in $dirs) { if ((Test-Path -LiteralPath $d) -and -not @([IO.Directory]::GetFileSystemEntries($d)).Count) { Remove-Item -LiteralPath $d -Force } }
                $conn.Close()
                if (@(Test-CooperListRemade $roc @() $old $WriteRoot).Count) { $undo = "沒有完全恢復，請在 Cooper 選這一天按「重新產生」。備份在 $backup" }
            } catch { $undo = "恢復時又出錯（$($_.Exception.Message)），請在 Cooper 選這一天按「重新產生」。備份在 $backup" }
            throw "重新產生 $day 失敗：$why $undo"
        } finally { if ($conn.State -eq 'Open') { $conn.Close() } }
        $shown = @($todo | Where-Object { $_.Shown }).Count
        if ($real) { [IO.File]::AppendAllText("$PSScriptRoot\cooper_backup\list_log.csv", "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),$roc,remake $shown,$backup`r`n", (New-Object Text.UTF8Encoding($false))) }
        return [pscustomobject]@{ Roc = $roc; Date = $Date.Date; Count = $todo.Count; Shown = $shown; Added = $added.Count; Backup = $backup }
    } finally { $lock.Dispose() }
}

# The rows for 「D.變動資料查詢」, one per field, as Cooper writes them.
function Get-ListChangeLog($Entry, $Memo, [datetime]$Now) {
    $text = { param($v) if ($v -is [bool]) { if ($v) { '.T.' } else { '.F.' } } else { ([string]$v).TrimEnd() } }
    $rows = @(foreach ($f in $Entry.Fields) {
        if ($f -notin $script:ListShownFields) { continue }
        $was = $(if ($f -in $script:ListMemoFields) { [string]$Memo[[int]$Entry.Row[$f]] } elseif ($Entry.Rec.Main[$f] -is [bool]) { $(if ($Entry.Row[$f] -eq 'T') { '.T.' } else { '.F.' }) } else { $Entry.Row[$f] })
        , @($f, $was, (& $text $Entry.Rec.Main[$f]))
    })
    if (-not $rows.Count -and $Entry.Lines) {    # only the treatment lines changed: code, teeth and quantity of each
        $show = { param($ls) (@($ls | ForEach-Object { "$($_['代號']) $($_['牙位']) x$($_['總量'])" }) -join "`r`n") }
        $rows = @(, @('處置明細', (& $show $Entry.OldLines), (& $show $Entry.Rec.Lines)))
    }
    foreach ($r in $rows) { [ordered]@{ 就醫日期 = $Entry.Roc; 病歷編號 = $Entry.Rec.Main.病歷編號; 病患姓名 = (Limit-ListText ([string]$Entry.Rec.Main.姓名) 10); 欄位名稱 = $r[0]; 變更前 = $r[1]; 變更後 = $r[2]; 發生日期 = $Now } }
}
function Add-ListBatchCount($Conn, [string]$Roc, [int]$By) {
    $cmd = $Conn.CreateCommand(); $cmd.CommandText = 'UPDATE E_rc10 SET 件數總計 = 件數總計 + ?, 未上傳件數 = 未上傳件數 + ?, 未加簽件數 = 未加簽件數 + ? WHERE 產生日期 = ?'
    foreach ($v in $By, $By, $By, $Roc) { Add-ListParameter $cmd 'v' $v }
    if ($cmd.ExecuteNonQuery() -ne 1) { throw 'E_rc10 沒有更新到剛好一筆。' }
}

# Reads the day back with the independent reader: the visits written are what was worked out, every
# other row of the day is what it was, letter for letter. With no $Todo: is the day as it was?
function Test-CooperListRemade([string]$Roc, $Todo, $Old, [string]$Root) {
    $is = Read-ListStored $Roc $Roc $Root; $done = @{}; foreach ($e in $Todo) { $done[$e.Key] = $e }
    $plain = { param($r, $m) $h = @{}; foreach ($k in $r.Keys) { $h[$k] = $(if ($k -in $script:ListMemoFields) { [string]$m[[int]$r[$k]] } else { $r[$k] }) }; Get-ListRowText $h }
    $keep = '選取', '抽查SW', '產生次數', '醫事機構號', '院所名稱', 'O_IKEY'
    foreach ($k in $Old.Main.Keys) {
        $a = $Old.Main[$k]; $b = $is.Main[$k]; if (-not $b) { '少了一筆就診'; continue }
        if ($done.ContainsKey($k)) {
            Compare-ListRecord $done[$k].Rec $b $is.Lines[$b['O_IKEY']] $is.Memo -IgnoreTicks
            foreach ($f in $keep) { if ($a[$f] -cne $b[$f]) { "主檔 $f" } }; foreach ($f in 'X_RAY', '附件') { if ($a[$f] -eq 'T' -and $b[$f] -ne 'T') { "主檔 $f" } }
        } else {
            if ((& $plain $a $Old.Memo) -cne (& $plain $b $is.Memo)) { '沒有要改的就診' }
            if ((@($Old.Lines[$a['O_IKEY']] | Where-Object { $_ } | ForEach-Object { Get-ListRowText $_ }) -join "`n") -cne (@($is.Lines[$b['O_IKEY']] | Where-Object { $_ } | ForEach-Object { Get-ListRowText $_ }) -join "`n")) { '沒有要改的明細' }
        }
    }
    foreach ($e in $Todo) { if ($e.New) { $b = $is.Main[$e.Key]; if (-not $b) { '少了新增的就診' } else { Compare-ListRecord $e.Rec $b $is.Lines[$b['O_IKEY']] $is.Memo } } }
    if ($is.Main.Count -ne $Old.Main.Count + @($Todo | Where-Object { $_.New }).Count) { '筆數' }
    if ([int]$is.Batch[$Roc] -ne [int]$Old.Batch[$Roc]) { '批次記錄' }
}
