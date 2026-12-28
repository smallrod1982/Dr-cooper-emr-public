# sampling_data.ps1
# The cases 健保署 draws for review (抽審), for the 「檢查抽審資料」 page (2026-12-28,
# the clinic: 「新增一個「檢查抽審資料」按鈕，點擊後可調出…抽審病歷，讓醫師檢視 X 光片與
# 病歷內容是否有誤。抽審名單目前僅支援手動匯入」). Read-only: nothing here writes to Cooper.
# Needs site_config, dbflib, fastdbf, cooper_list_make, nhi_rules, attachment_gaps
# and xray_finding_check dot-sourced first.
#
# What was read off the clinic's data (115/11, 69 cases on paper, all found):
#   - a drawn case is named by 費用年月 + 案件分類 + 流水號 of the claim file
#     (RC11TOT, one row per case). The paper list has no 案件分類, and each
#     案件分類 counts from 1, so the 流水號 alone can fit two cases: the dates,
#     birth date or 身分證號 beside it decide.
#   - the claim row's 病歷編號 + 就診次數 is the visit the case hangs on. The
#     other visits of the same course have the same operate.療程序號; those
#     in the claim month are part of this case, the others were claimed in
#     another month (checked against the claim lines' 執行起時 in RC12, which
#     RC12TOT does not keep).
#
# An imported list is kept as <費用年月>.json beside the perio forms (the shared
# folder, so every PC of the clinic sees it): chart numbers and dates, no names
# and no 身分證號.

function Get-SamplingDir { return (Join-Path (Split-Path $script:Site.PerioFormsPath -Parent) 'sampling_lists') }
function Get-SamplingMonths {
    $dir = Get-SamplingDir
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    return @(Get-ChildItem -LiteralPath $dir -File -Filter *.json | Where-Object { $_.BaseName -match '^\d{5}$' } | ForEach-Object { $_.BaseName } | Sort-Object -Descending)
}
function Read-SamplingList([string]$Month) {
    if ($Month -notmatch '^\d{5}$') { throw "費用年月的格式不對：$Month" }
    $p = Join-Path (Get-SamplingDir) "$Month.json"
    if (-not (Test-Path -LiteralPath $p)) { throw "還沒有匯入 $Month 的抽審名單。" }
    return ([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json)
}
function Save-SamplingList([string]$Month, $Cases) {
    $dir = Get-SamplingDir
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $o = [ordered]@{ version = 1; month = $Month; importedAt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME; cases = @($Cases) }
    $p = Join-Path $dir "$Month.json"; $tmp = "$p.$PID.tmp"
    [IO.File]::WriteAllText($tmp, ($o | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($false)))
    Move-Item -LiteralPath $tmp -Destination $p -Force
}

# 「醫師確認」 (2026-12-28, the clinic: 「醫師看過沒問題可以加個 醫師確認 按鈕嗎 ? 讓助理可以知道還有誰還沒看過抽審」):
# one small file per confirmed case, so two PCs confirming at once cannot lose each other's, and apart
# from the list, so importing it again keeps them. The name holds the visit too: a 流水號 that came to
# mean another visit is not confirmed. When: the file's time. Who sat there is not known, only which PC.
function Get-SamplingConfirmPath([string]$Month, $Case) {
    if ($Month -notmatch '^\d{5}$') { throw "費用年月的格式不對：$Month" }
    return (Join-Path (Join-Path (Get-SamplingDir) "${Month}_confirmed") "$($Case.Id)_$($Case.Pid)_$($Case.VisitNo).txt")
}
function Get-SamplingConfirmed([string]$Month, $Cases) {    # case Id -> yyyy/MM/dd HH:mm
    $have = @{}; $dir = Join-Path (Get-SamplingDir) "${Month}_confirmed"; $out = @{}
    if (Test-Path -LiteralPath $dir) { foreach ($f in (Get-ChildItem -LiteralPath $dir -File -Filter *.txt)) { $have[$f.Name] = $f.LastWriteTime } }
    foreach ($c in $Cases) { $n = Split-Path (Get-SamplingConfirmPath $Month $c) -Leaf; if ($have.ContainsKey($n)) { $out[$c.Id] = $have[$n].ToString('yyyy/MM/dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } }
    return $out
}
function Set-SamplingConfirmed([string]$Month, $Case, [bool]$Done) {
    $p = Get-SamplingConfirmPath $Month $Case
    if ($Done) { [void][IO.Directory]::CreateDirectory((Split-Path $p -Parent)); [IO.File]::WriteAllText($p, $env:COMPUTERNAME) }
    elseif (Test-Path -LiteralPath $p) { [IO.File]::Delete($p) }
}

function Test-SamplingRocDate([string]$s) {
    if ($s -notmatch '^\d{6,7}$') { return $false }
    $s = $s.PadLeft(7, '0'); $d = [datetime]::MinValue
    return [datetime]::TryParseExact(('{0:D4}{1}' -f ([int]$s.Substring(0, 3) + 1911), $s.Substring(3)), 'yyyyMMdd', $null, 'None', [ref]$d)
}
# The pasted list, a case per line: 流水號 first, then whatever columns the list has. What is
# recognised: 身分證號 by its shape; dates (民國, 6 or 7 digits) in the list's order -- three are
# 出生／就醫／治療結束, two are 就醫／治療結束 (or 出生／就醫 when the first is not of this claim), one is 就醫.
# Lines that do not start with a number (headings) are skipped.
function ConvertFrom-SamplingText([string]$Text) {
    $rows = New-Object System.Collections.ArrayList; $no = 0
    foreach ($line in ($Text -split "\r?\n")) {
        $no++
        $tok = @($line.Trim() -split '[\s,，、|]+' | Where-Object { $_ })
        if (-not $tok.Count -or $tok[0] -notmatch '^\d{1,6}$') { continue }
        $rest = @($tok | Select-Object -Skip 1)
        $id = [string]@($rest | Where-Object { $_ -match '^[A-Za-z][A-Da-d0-9]\d{8}$' })[0]
        $dates = @($rest | Where-Object { Test-SamplingRocDate $_ } | ForEach-Object { $_.PadLeft(7, '0') })
        [void]$rows.Add([pscustomobject]@{ Line = $no; Serial = [int]$tok[0]; Id = $id.ToUpper(); Dates = $dates })
    }
    return $rows.ToArray()
}

# The list 健保署 lets the clinic download over its VPN: <機構代碼>-13-<費用年月>-1-<日期>.SMP.CSV or
# .SMP.TXT, the same cases in both (checked on 115/11, 70 cases), or the zip it came in. The TXT is
# fixed width in Big5 bytes (HELP_PBC.TXT, which comes with it, lists the columns); the CSV has a heading.
# Told apart by what is inside, not by the name. $null when it is neither.
# Unlike the paper list these name the 案件分類, so a 流水號 fits one case only.
function ConvertFrom-SamplingFile([string]$Name, [byte[]]$Bytes) {
    if ($Bytes.Length -gt 4 -and $Bytes[0] -eq 0x50 -and $Bytes[1] -eq 0x4B) {
        Add-Type -AssemblyName System.IO.Compression
        $zip = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(, $Bytes)), [IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($e in ($zip.Entries | Where-Object { $_.Name -match '\.(csv|txt)$' -and $_.Name -notmatch '^HELP' -and $_.Length -lt 5MB })) {
                $ms = New-Object IO.MemoryStream; $s = $e.Open(); try { $s.CopyTo($ms) } finally { $s.Close() }
                $got = ConvertFrom-SamplingFile $e.Name $ms.ToArray(); if ($got) { return $got }
            }
        } finally { $zip.Dispose() }
        return $null
    }
    $rows = New-Object System.Collections.ArrayList; $no = 0
    $text = [Text.Encoding]::GetEncoding(950).GetString($Bytes)
    if ($text -notmatch '醫事機構代碼') { $u = [Text.Encoding]::UTF8.GetString($Bytes).TrimStart([char]0xFEFF); if ($u -match '醫事機構代碼') { $text = $u } }    # saved again from Excel
    if ($text -match '^\W*醫事機構代碼') {
        $need = '費用年月', '案件分類', '流水號', '身分證號', '出生日期', '就醫日期', '治療結束日期'
        $csv = @($text | ConvertFrom-Csv)
        $miss = @($need | Where-Object { -not $csv.Count -or $_ -notin @($csv[0].PSObject.Properties.Name) })
        if ($miss.Count) { throw "「$Name」少了這些欄位：$($miss -join '、')。請用健保署下載的原始檔案。" }
        foreach ($r in $csv) {
            $no++; $v = @{}; foreach ($k in $need) { $v[$k] = ([string]$r.$k).Trim("' `"".ToCharArray()) }
            if ($v['流水號'] -notmatch '^\d{1,6}$') { continue }
            [void]$rows.Add([pscustomobject]@{ Line = $no; Month = $v['費用年月']; Class = $v['案件分類'].PadLeft(2, '0'); Serial = [int]$v['流水號']; Id = $v['身分證號'].ToUpper(); Dates = @($v['出生日期'], $v['就醫日期'], $v['治療結束日期']) })
        }
    } else {
        # One character per byte, so the columns stay where they are whatever the name holds.
        foreach ($line in ([Text.Encoding]::GetEncoding(28591).GetString($Bytes) -split "\r?\n")) {
            $no++
            if ($line -notmatch '^\s\d{10}(\d{5}).\d{7}(.{2})([ \d]{6}).{2}(.{10}).*?(\d{7})(\d{7})([ \d]{7}).?$') { continue }
            $m = $Matches
            [void]$rows.Add([pscustomobject]@{ Line = $no; Month = $m[1]; Class = $m[2].Trim().PadLeft(2, '0'); Serial = [int]$m[3].Trim(); Id = $m[4].Trim().ToUpper(); Dates = @($m[5], $m[6], $m[7]) })
        }
    }
    if (-not $rows.Count) { return $null }
    foreach ($r in $rows) { $r.Dates = @($r.Dates | Where-Object { Test-SamplingRocDate $_ } | ForEach-Object { $_.PadLeft(7, '0') }) }
    $months = @($rows | ForEach-Object { $_.Month } | Select-Object -Unique)
    if ($months.Count -ne 1 -or $months[0] -notmatch '^1\d{2}(0[1-9]|1[0-2])$') { throw "「$Name」裡的費用年月不對：$($months -join '、')" }
    return [pscustomobject]@{ Name = $Name; Month = $months[0]; Rows = $rows.ToArray() }
}

# The claim cases of a month (one row per case).
function Read-SamplingClaims([string]$Month) {
    $all = @(Read-ListRows (Join-Path $script:Site.CooperRoot 'RC11TOT.DBF') '費用年月' $Month $Month $null $null)
    if (-not $all.Count) { throw "Cooper 裡沒有 $Month 的申報資料（RC11TOT），沒辦法用流水號找病人。" }
    return $all
}

# Pasted rows -> @{ Cases; Problems }. A row is taken only when everything written beside its
# 流水號 agrees with exactly one case of the claim.
function Resolve-SamplingRows([string]$Month, $Rows) {
    $claims = Read-SamplingClaims $Month
    $bySerial = @{}
    foreach ($c in $claims) { $s = [int](ConvertTo-ListNumber $c['流水號']); if (-not $bySerial.ContainsKey($s)) { $bySerial[$s] = New-Object System.Collections.ArrayList }; [void]$bySerial[$s].Add($c) }
    $cases = New-Object System.Collections.ArrayList; $problems = New-Object System.Collections.ArrayList; $seen = @{}
    foreach ($r in $Rows) {
        if (-not $bySerial.ContainsKey($r.Serial)) { [void]$problems.Add("流水號 $($r.Serial)：$Month 的申報資料裡沒有這個流水號"); continue }
        if (-not $r.Id -and -not $r.Dates.Count) { [void]$problems.Add("流水號 $($r.Serial)：只有流水號，沒有日期或身分證號可以核對"); continue }
        $hit = @($bySerial[$r.Serial] | Where-Object {
            $c = $_; $d = @($r.Dates); $birth = ([string]$c['出生日期']).PadLeft(7, '0'); $visit = $c['就醫日期']; $ends = @($c['治療結束日'], $c['結束日期'])
            $ok = ((-not $r.Id) -or $r.Id -eq $c['身份證號']) -and ((-not $r.Class) -or $r.Class -eq $c['案件分類'])    # only the downloaded list has the 案件分類
            if ($d.Count -ge 3) { $ok = $ok -and $d[0] -eq $birth -and $d[1] -eq $visit -and $d[2] -in $ends }
            elseif ($d.Count -eq 2) { $ok = $ok -and (($d[0] -eq $visit -and $d[1] -in $ends) -or ($d[0] -eq $birth -and $d[1] -eq $visit)) }
            elseif ($d.Count -eq 1) { $ok = $ok -and $d[0] -eq $visit }
            $ok
        })
        if ($hit.Count -eq 0) { [void]$problems.Add("流水號 $($r.Serial)：名單上的日期或身分證號，跟申報資料裡這個流水號的病人不一樣"); continue }
        if ($hit.Count -gt 1) { [void]$problems.Add("流水號 $($r.Serial)：申報資料裡有 $($hit.Count) 件都符合，請在這一行加上身分證號"); continue }
        $c = $hit[0]; $key = "$($c['案件分類'])|$($r.Serial)"
        if ($seen[$key]) { [void]$problems.Add("流水號 $($r.Serial)：名單上重複，只算一次"); continue }
        $seen[$key] = $true
        [void]$cases.Add([ordered]@{ class = $c['案件分類']; serial = $r.Serial; pid = $c['病歷編號']; visitNo = [int]$c['就診次數']; visitDate = $c['就醫日期']; endDate = $(if ($c['治療結束日'] -ge $c['結束日期']) { $c['治療結束日'] } else { $c['結束日期'] }) })
    }
    return [pscustomobject]@{ Cases = @($cases | Sort-Object { $_.class }, { $_.serial }); Problems = $problems.ToArray() }
}

# The claim lines of the cases, per "案件分類|流水號": @{ Code; Tooth }. RC12TOT holds five lines to a row.
function Read-SamplingClaimLines([string]$Month, $Keys) {
    $out = @{}
    foreach ($r in (Read-ListRows (Join-Path $script:Site.CooperRoot 'RC12TOT.DBF') '費用年月' $Month $Month $null $null)) {
        $k = "$($r['案件分類'])|$([int](ConvertTo-ListNumber $r['流水號']))"
        if (-not $Keys.Contains($k)) { continue }
        if (-not $out.ContainsKey($k)) { $out[$k] = New-Object System.Collections.ArrayList }
        foreach ($i in 1..5) {
            $code = $r["藥品代號$i"]; if (-not $code) { continue }
            [void]$out[$k].Add([pscustomobject]@{ Code = $code; Tooth = $(if ($code.Length -ge 10) { '' } else { $r["藥品用量$i"] }) })    # a drug has its dose there
        }
    }
    return $out
}

function ConvertTo-SamplingAge([string]$Birth, [string]$Day) {
    $b = $Birth.PadLeft(7, '0'); if ($b -notmatch '^\d{7}$' -or $Day -notmatch '^\d{7}$') { return $null }
    return [int][Math]::Floor(([int]$Day - [int]$b) / 10000)
}

# Everything the page shows of the cases, except the films: the patient, the visits of the course,
# each visit's chart as the doctor wrote it, what is attached.
function Get-SamplingCases([string]$Month) {
    $list = Read-SamplingList $Month; $root = $script:Site.CooperRoot; $e2 = $script:Site.CooperDataRoot
    $cases = @($list.cases)
    $pids = [System.Collections.Generic.HashSet[string]]::new([string[]]@($cases | ForEach-Object { $_.pid }))
    $caseKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($cases | ForEach-Object { "$($_.class)|$($_.serial)" }))
    $claimLines = Read-SamplingClaimLines $Month $caseKeys

    $patient = @{}; foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '出生日期', '性別'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) { $patient[$r[0].Trim()] = $r }
    $doctor = @{}; foreach ($d in (Read-Dbf (Join-Path $root 'DOCTOR.DBF'))) { $c = ([string]$d.醫師代號).Trim(); if ($c) { $doctor[$c] = (([string]$d.醫師姓名).Trim() -replace '-\d+$', '') } }
    # Every visit of these patients, then only those of the cases' courses.
    $visit = @{}; $byPid = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '療程序號', '醫師代號', '健保診察碼'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) {
        $v = [pscustomobject]@{ Pid = $r[0].Trim(); VisitNo = [int]$r[1]; Roc = $r[2].Trim(); Course = $r[3].Trim(); Doctor = $r[4].Trim(); Exam = $r[5].Trim() }
        $visit["$($v.Pid)|$($v.VisitNo)"] = $v
        if (-not $byPid.ContainsKey($v.Pid)) { $byPid[$v.Pid] = New-Object System.Collections.ArrayList }; [void]$byPid[$v.Pid].Add($v)
    }
    $courseOf = @{}; $want = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($c in $cases) {
        $main = $visit["$($c.pid)|$($c.visitNo)"]; $vs = @()
        if ($main) {
            # A 療程序號 is the card year + card number; a card replaced within the year may start again at 1, hence the half year.
            $vs = @($byPid[$c.pid] | Where-Object { $_.VisitNo -eq $main.VisitNo -or ($main.Course -and $_.Course -eq $main.Course -and [Math]::Abs((ConvertTo-SamplingDate $_.Roc).Subtract((ConvertTo-SamplingDate $main.Roc)).TotalDays) -le 183) } | Sort-Object Roc, VisitNo)
        }
        $courseOf["$($c.class)|$($c.serial)"] = $vs
        foreach ($v in $vs) { [void]$want.Add("$($v.Pid)|$($v.VisitNo)") }
    }
    $two = [string[]]@('病歷編號', '就診次數')
    $lines = @{}; $all = @(Read-ListRows (Join-Path $root 'op_opasm.DBF') '' '' '' $two $want)
    $memoFields = '處置病歷S', '處置病歷O', '處置病歷A', '處置病歷', '處置病歷R', '處置病歷P'
    $memo = [FastDbf]::ReadMemos((Join-Path $root 'op_opasm.FPT'), [int[]]@($all | ForEach-Object { $r = $_; foreach ($f in $memoFields) { [int](ConvertTo-ListNumber $r[$f]) } }))
    foreach ($r in $all) { $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $lines.ContainsKey($k)) { $lines[$k] = New-Object System.Collections.ArrayList }; [void]$lines[$k].Add($r) }
    $drugs = @{}; $codes = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in (Read-ListRows (Join-Path $root 'OP_DRUG.DBF') '' '' '' $two $want)) { $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $drugs.ContainsKey($k)) { $drugs[$k] = New-Object System.Collections.ArrayList }; [void]$drugs[$k].Add($r); [void]$codes.Add($r['健保藥品碼']) }
    $drugName = @{}; if ($codes.Count) { foreach ($r in [FastDbf]::Scan((Join-Path $root 'DRUG.DBF'), [string[]]@('藥品代號', '藥品名稱'), $null, $null, $null, [string[]]@('藥品代號'), $codes)) { $drugName[$r[0].Trim()] = $r[1].Trim().TrimEnd('?') } }
    $item = @{}; foreach ($r in [FastDbf]::Scan((Join-Path $root 'operasm.DBF'), [string[]]@('複合處置碼', '中文說明'), $null, $null, $null, $null, $null)) { $item[$r[0].Trim()] = $r[1].Trim() }
    $icd = @{}; foreach ($r in [FastDbf]::Scan((Join-Path $root 'ICD10_CM.DBF'), [string[]]@('ICD10_CM', '中文名稱10'), $null, $null, $null, $null, $null)) { $icd[$r[0].Trim()] = $r[1].Trim() }
    $attached = @{}
    foreach ($a in [FastDbf]::Scan((Join-Path $e2 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名', 'FILE_PATH', 'FDI'), $null, $null, $null, $two, $want)) {
        $k = "$($a[0].Trim())|$([int]$a[1])"; if (-not $attached.ContainsKey($k)) { $attached[$k] = New-Object System.Collections.ArrayList }
        [void]$attached[$k].Add([pscustomobject]@{ Name = $a[2].Trim(); Path = $a[3].Trim(); Fdi = $a[4].Trim() })
    }

    foreach ($c in $cases) {
        $key = "$($c.class)|$($c.serial)"; $p = $patient[$c.pid]; $main = $visit["$($c.pid)|$($c.visitNo)"]
        $claimed = @($claimLines[$key] | Where-Object { $_ })
        $warn = New-Object System.Collections.ArrayList
        if (-not $main) { [void]$warn.Add('病歷裡找不到申報資料寫的那次就診（可能申報後改過），請到 Cooper 查這位病人。') }
        $visits = foreach ($v in $courseOf[$key]) {
            $k = "$($v.Pid)|$($v.VisitNo)"
            $in = $v.VisitNo -eq $c.visitNo -or $v.Roc.StartsWith($Month)
            $rows = @(@($lines[$k]) | Where-Object { $_ } | Sort-Object { [int](ConvertTo-ListNumber $_['診斷順序']) } | ForEach-Object {
                $l = $_; $teeth = ConvertTo-ListTeeth $l['位置代號'] ' '; if (-not $teeth) { $teeth = $l['位置代號'].Trim() }
                $text = { param($f) ([string]$memo[[int](ConvertTo-ListNumber $l[$f])]).Trim("`r", "`n", ' ', "`0") }
                $dx = $l['國際病碼A1']
                [ordered]@{ ikey = [int](ConvertTo-ListNumber $l['IKEY']); item = $l['處置代號']; name = [string]$item[$l['處置代號']]; tooth = ($teeth -replace '^99$', ''); part = $l['部位']
                    icd = $dx; icdName = [string]$icd[$dx]; codes = @(1..4 | ForEach-Object { $l["健保代號$_"] } | Where-Object { $_ })
                    s = (& $text '處置病歷S'); o = (& $text '處置病歷O'); a = (& $text '處置病歷A'); t = (& $text '處置病歷'); p = (& $text '處置病歷P'); r = (& $text '處置病歷R') }
            })
            $rx = @(@($drugs[$k]) | Where-Object { $_ } | Sort-Object { [int](ConvertTo-ListNumber $_['開藥順序']) } | ForEach-Object { [ordered]@{ code = $_['健保藥品碼']; name = [string]$drugName[$_['健保藥品碼']]; dose = $_['每次劑量']; freq = $_['使用頻率']; days = $_['天數'] } })
            [ordered]@{ key = $k; visitNo = $v.VisitNo; roc = $v.Roc; date = (ConvertFrom-RocDate $v.Roc); inCase = $in; exam = $v.Exam
                doctor = $(if ($doctor[$v.Doctor]) { $doctor[$v.Doctor] } else { "（代號 $($v.Doctor)）" }); lines = $rows; drugs = $rx
                attached = @(@($attached[$k]) | Where-Object { $_ }) }
        }
        $visits = @($visits)
        # Claimed, but on no chart of the case.
        $have = @($visits | Where-Object { $_.inCase } | ForEach-Object { $_.exam; $_.lines | ForEach-Object { $_.codes }; $_.drugs | ForEach-Object { $_.code } })
        if ($visits.Count) { foreach ($code in @($claimed | ForEach-Object { $_.Code } | Select-Object -Unique)) { if ($code -notin $have) { [void]$warn.Add("申報了 $code，病歷裡沒有這個代碼。") } } }
        foreach ($v in $visits) { if ($v.inCase -and -not $v.lines.Count) { [void]$warn.Add("$($v.date) 的病歷沒有任何處置內容。") } }
        $mainVisit = @($visits | Where-Object { $_.visitNo -eq $c.visitNo })[0]
        [pscustomobject]@{ Id = "$($c.class)-$($c.serial)"; Class = $c.class; Serial = [int]$c.serial; Pid = $c.pid; VisitNo = [int]$c.visitNo
            Name = $(if ($p) { $p[1].Trim() } else { '' }); Birth = $(if ($p) { $p[2].Trim() } else { '' }); Sex = $(if ($p) { $p[3].Trim() } else { '' })
            Age = $(if ($p) { ConvertTo-SamplingAge $p[2].Trim() $c.visitDate } else { $null }); From = (ConvertFrom-RocDate $c.visitDate); To = (ConvertFrom-RocDate $c.endDate)
            Doctor = $(if ($mainVisit) { $mainVisit.doctor } else { '（找不到就診）' }); Visits = $visits; Warn = $warn }
    }
}
function ConvertTo-SamplingDate([string]$Roc) { return [datetime]::ParseExact(('{0:D4}{1}' -f ([int]$Roc.Substring(0, 3) + 1911), $Roc.Substring(3)), 'yyyyMMdd', $null) }

function Get-SamplingAttachedPath($a) { return (Join-Path (ConvertTo-CooperLocalPath $a.Path) $a.Name) }

# What the clinic's own rules say is still missing on the visits of the cases: attachments
# (attachment_gaps.ps1) and X-ray findings (xray_finding_check.ps1). Adds to each case's Warn.
function Add-SamplingChecks($Cases) {
    $days = @($Cases | ForEach-Object { $_.Visits } | Where-Object { $_.inCase } | ForEach-Object { $_.roc } | Sort-Object)
    if (-not $days.Count) { return }
    $from = ConvertTo-SamplingDate $days[0]; $to = ConvertTo-SamplingDate $days[-1]
    $gap = @{}; foreach ($g in (Get-AttachmentGaps -StartDate $from -EndDate $to)) { $gap["$($g.病歷號)|$($g.次數)"] = $g }
    $find = @{}; foreach ($f in (Find-UnwrittenFindings -StartDate $from -EndDate $to).Rows) { $k = "$($f.Pid)|$($f.VisitNo)"; if (-not $find.ContainsKey($k)) { $find[$k] = New-Object System.Collections.ArrayList }; [void]$find[$k].Add($f) }
    foreach ($c in $Cases) {
        foreach ($v in $c.Visits) {
            if (-not $v.inCase) { continue }
            # A record in E_rc13 whose picture is not in the folder (2026-12-28: one visit had 14 of them).
            $gone = @(@($v.attached) | Where-Object { -not (Test-Path -LiteralPath (Get-SamplingAttachedPath $_)) }).Count
            if ($gone) { [void]$c.Warn.Add("$($v.date) Cooper 記錄附了 $(@($v.attached).Count) 張圖，其中 $gone 張在資料夾裡找不到檔案。") }
            if ($gap.ContainsKey($v.key)) { $g = $gap[$v.key]; [void]$c.Warn.Add("$($v.date) 附件可能不齊：$($g.相關代碼) 需要 $($g.需要)，目前 $(@($v.attached).Count) 件。") }
            foreach ($f in @($find[$v.key] | Where-Object { $_ })) { [void]$c.Warn.Add("$($v.date) $($f.Code) $($f.CodeName) 的 finding 還沒填。") }
        }
    }
}
