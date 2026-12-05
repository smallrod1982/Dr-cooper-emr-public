# xray_finding_check.ps1
# Lists the X-ray lines whose finding the doctor has not written yet
# (2026-12-04, the clinic: 「電子病歷如果有申報x光片 醫師需要寫finding … finding 有
# 預設的範本 醫師需要再填入 我想找出還沒填入的」; 「還有一個pano的範本」; 「環口片應該是
# 01271」). Read-only: nothing is written to Cooper.
#
# Where things are in Cooper:
#   - operasm.DBF (+ .FPT): the procedure codes. 對應病歷O is the template that
#     goes into the chart's O field when the code is entered. The X-ray codes
#     whose template has a "finding" line are the ones checked here -- at the
#     clinic 34001C 根尖片, 34002C 咬翼片, 34004C 環口片, and the first-visit
#     codes 012711 (01271C, with pano), 012721, 012722 (with periapicals).
#     34003C's template has the finding line in 對應病歷, not O; not checked.
#   - op_opasm.DBF (+ .FPT): one row per code of a visit; 處置病歷O is the O
#     text of that line, the template plus what the doctor wrote.
# 「Not written」: after taking out every line of the template (spaces and case
# ignored) nothing is left -- no text after "caries :", no box ticked in
# "[]healthy" -- or the O field is empty. If another field of the line (S, A,
# P, R, 處置病歷) has text beyond its own template the row is still listed,
# marked 「別的欄位有字」, as the finding may have been written there.
# 2026/09/01-12/04 at the clinic: 511 such lines, 107 not written. No 34004C
# line of its own in that time; the panos were all in 012711.
#
#   powershell -ExecutionPolicy Bypass -File .\xray_finding_check.ps1 [-StartDate 2026-11-01] [-EndDate 2026-12-04] [-NoOpen]
# Writes finding_reports\X光finding未填_<from>_<to>.html (patient names: not in git) and opens it.

param(
    [datetime]$StartDate = (Get-Date -Day 1).Date.AddMonths(-1),    # the 1st of last month
    [datetime]$EndDate = (Get-Date).Date,
    [switch]$NoOpen
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot\site_config.ps1"
. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"

function Get-FindingNorm([string]$Line) { return (($Line -replace '\s+', ' ').Trim().ToLower()) }
# What is left of a text once the template's lines are taken out.
function Get-FindingResidue([string]$Text, [string]$Template) {
    $tl = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($l in ($Template -split "`r?`n")) { $n = Get-FindingNorm $l; if ($n) { [void]$tl.Add($n) } }
    $left = foreach ($l in ($Text -split "`r?`n")) { $n = Get-FindingNorm $l; if ($n -and -not $tl.Contains($n)) { $n } }
    return (@($left) -join ' / ')
}
function ConvertFrom-RocDate([string]$Roc) {
    $Roc = $Roc.Trim()
    return '{0:D4}/{1}/{2}' -f ([int]$Roc.Substring(0, 3) + 1911), $Roc.Substring(3, 2), $Roc.Substring(5, 2)
}
function ConvertTo-HtmlText([string]$s) { return [Net.WebUtility]::HtmlEncode($s) }

function Find-UnwrittenFindings {
    param([datetime]$StartDate, [datetime]$EndDate)
    Assert-CooperReachable
    $root = $script:Site.CooperRoot
    # 1. The templates with a finding line.
    $tplRows = [FastDbf]::Scan((Join-Path $root 'operasm.DBF'), [string[]]@('複合處置碼', '中文說明', '對應病歷', '對應病歷S', '對應病歷O', '對應病歷A', '對應病歷R'), $null, $null, $null, $null, $null)
    $memo = [FastDbf]::ReadMemos((Join-Path $root 'operasm.FPT'), [int[]]@(foreach ($r in $tplRows) { foreach ($i in 2..6) { [int]$r[$i] } }))
    $tpl = @{}
    foreach ($r in $tplRows) {
        $o = $memo[[int]$r[4]]
        if ($o -notmatch '(?i)finding') { continue }
        $tpl[$r[0].Trim()] = @{ Name = $r[1].Trim(); Main = $memo[[int]$r[2]]; S = $memo[[int]$r[3]]; O = $o; A = $memo[[int]$r[5]]; R = $memo[[int]$r[6]] }
    }
    if (-not $tpl.Count) { throw 'Cooper 的處置代碼表（operasm）裡找不到有 finding 範本的代碼。' }
    # 2. The visits of the range.
    $rocFrom = ConvertTo-RocDateString $StartDate; $rocTo = ConvertTo-RocDateString $EndDate
    $visits = [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號', 'IKEY'), '就診日期', $rocFrom, $rocTo, $null, $null)
    $keys = [System.Collections.Generic.HashSet[string]]::new(); $visitOf = @{}
    foreach ($v in $visits) { $k = "$($v[0].Trim())|$([int]$v[1])"; [void]$keys.Add($k); $visitOf[$k] = $v }
    # 3. Their X-ray lines and the lines' texts.
    $fields = [string[]]@('病歷編號', '就診次數', '處置代號', '位置代號', '處置病歷O', '處置病歷', '處置病歷S', '處置病歷A', '處置病歷R', '處置病歷P', 'IKEY', '診斷順序')
    $lines = @()
    if ($keys.Count) { $lines = @([FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), $fields, $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys) | Where-Object { $tpl.ContainsKey($_[2].Trim()) }) }
    $texts = [FastDbf]::ReadMemos((Join-Path $root 'op_opasm.FPT'), [int[]]@($lines | ForEach-Object { $l = $_; 4..9 | ForEach-Object { [int]$l[$_] } }))
    # 4. Doctors' and patients' names.
    $doctor = @{}
    foreach ($d in (Read-Dbf (Join-Path $root 'DOCTOR.DBF'))) { $c = ([string]$d.醫師代號).Trim(); if ($c) { $doctor[$c] = (([string]$d.醫師姓名).Trim() -replace '-\d+$', '') } }
    $notDone = New-Object System.Collections.ArrayList; $total = 0
    foreach ($l in $lines) {
        $total++
        $code = $l[2].Trim(); $t = $tpl[$code]
        $o = $texts[[int]$l[4]]
        $state = $null
        if (-not $o.Trim()) { $state = 'O 欄是空的（範本也被刪了）' }
        elseif (-not (Get-FindingResidue $o $t.O)) { $state = '只有範本，還沒填' }
        if (-not $state) { continue }
        $elsewhere = @(@{ i = 5; t = $t.Main }, @{ i = 6; t = $t.S }, @{ i = 7; t = $t.A }, @{ i = 8; t = $t.R }, @{ i = 9; t = '' } | Where-Object { $x = $texts[[int]$l[$_.i]]; $x.Trim() -and (Get-FindingResidue $x ([string]$_.t)) }).Count -gt 0
        $k = "$($l[0].Trim())|$([int]$l[1])"; $v = $visitOf[$k]
        [void]$notDone.Add([pscustomobject]@{
            Pid = $l[0].Trim(); VisitNo = [int]$l[1]; Roc = $v[2].Trim(); Date = ConvertFrom-RocDate $v[2]
            Doctor = $(if ($doctor[$v[3].Trim()]) { $doctor[$v[3].Trim()] } else { "（代號 $($v[3].Trim())）" })
            Code = $code; CodeName = $t.Name; Tooth = $l[3].Trim(); State = $state; Elsewhere = $elsewhere
            # For the fill-in page (finding_server.ps1): which line this is, what it holds now, its template.
            LineIkey = [int]$l[10]; Seq = [int]$l[11]; OpIkey = [int]$v[4]; OText = $o; Template = $t.O
        })
    }
    $names = @{}
    $want = [System.Collections.Generic.HashSet[string]]::new([string[]]@($notDone | ForEach-Object Pid))
    if ($want.Count) { foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $want)) { $names[$r[0].Trim()] = $r[1].Trim() } }
    foreach ($n in $notDone) { $n | Add-Member -NotePropertyName Name -NotePropertyValue ([string]$names[$n.Pid]) }
    # Already in Cooper's upload list? The list keeps its own copy of the chart text, made when
    # the list is generated (「1.資料轉入選取」); a finding written after that reaches Cooper's chart
    # but not that copy (measured 2026-12-04: a visit of 11/03, list made 11/26, finding written
    # in Cooper 12/04 -- the list's 主訴 still held the bare template).
    # Signed? The upload program (北昕電子病歷系統) sends a day's visits to the 待簽區
    # (「4.資料上傳待簽區」: E_rc11.已上傳 = Y, 簽章狀態 = 待簽) and the signing system
    # then signs them (簽章狀態 = 已簽, 簽章OK = Y). The clinic showed that screen
    # 2026-12-04 (「簽章可能是在這邊」). In the data that day: visits up to 114/11/29
    # were sent 114/12/22-26 (Sept-Nov 114: 2,123 已簽, 429 待簽); nothing from
    # 114/12/01 on has been sent. A visit that was sent is not written to here.
    $inList = [System.Collections.Generic.HashSet[string]]::new(); $signOf = @{}
    $vk = [System.Collections.Generic.HashSet[string]]::new([string[]]@($notDone | ForEach-Object { "$($_.Pid)|$($_.VisitNo)" }))
    if ($vk.Count) {
        foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', '已上傳', '簽章狀態'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $vk)) {
            $k = "$($r[0].Trim())|$([int]$r[1])"; [void]$inList.Add($k)
            $st = $r[3].Trim(); if (-not $st -and $r[2].Trim()) { $st = '待簽' }
            if ($st -and $signOf[$k] -ne '已簽') { $signOf[$k] = $st }
        }
    }
    foreach ($n in $notDone) {
        $k = "$($n.Pid)|$($n.VisitNo)"
        $n | Add-Member -NotePropertyName InList -NotePropertyValue ($inList.Contains($k))
        $n | Add-Member -NotePropertyName Sign -NotePropertyValue ([string]$signOf[$k])    # '' / 待簽 / 已簽
    }
    return [pscustomobject]@{ Rows = @($notDone | Sort-Object Doctor, Roc, Pid, VisitNo); Total = $total; Codes = $tpl }
}

function Write-FindingReport($Result, [datetime]$StartDate, [datetime]$EndDate) {
    $dir = Join-Path $PSScriptRoot 'finding_reports'
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    $path = Join-Path $dir ('X光finding未填_{0:yyyyMMdd}_{1:yyyyMMdd}.html' -f $StartDate, $EndDate)
    $today = (Get-Date).ToString('yyyy/MM/dd')
    $codesText = (($Result.Codes.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name) $($_.Value.Name)" }) -join '、')
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append(@"
<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><title>X 光 finding 還沒填</title>
<style>
body{font-family:"Microsoft JhengHei",sans-serif;margin:24px;color:#1f2937;background:#f8fafc}
h1{font-size:22px;margin:0 0 6px} .sub{color:#64748b;margin-bottom:18px;line-height:1.6}
h2{font-size:19px;margin:28px 0 6px;padding-top:10px;border-top:3px solid #7c3aed}
h3{font-size:16px;margin:14px 0 4px;color:#7c3aed} h4{font-size:15px;margin:12px 0 4px}
table{border-collapse:collapse;background:#fff;width:100%;max-width:1100px}
th,td{border:1px solid #e2e8f0;padding:6px 10px;text-align:left;font-size:15px;vertical-align:top} th{background:#f1f5f9;white-space:nowrap}
table.list td:nth-child(-n+3),table.list td:nth-child(5){white-space:nowrap}
.note{background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:6px 16px;max-width:1100px}
.line{display:flex;gap:14px;padding:7px 0;border-bottom:1px dashed #e2e8f0;font-size:17px;line-height:1.6}
.line:last-child{border-bottom:none} .line .day{flex:none;width:96px;font-weight:700;white-space:nowrap} .line .day small{font-weight:400;color:#64748b}
.line .names{flex:1} .line.today .day{color:#b45309} .line>small{color:#b45309;white-space:nowrap}
.who{white-space:nowrap} .who sup{margin-left:1px}
details{margin:10px 0 0;max-width:1100px} summary{cursor:pointer;color:#475569}
.dates a{display:inline-block;margin:2px 8px 2px 0;color:#1d4ed8;text-decoration:none;white-space:nowrap} .dates a:hover{text-decoration:underline}
.today{color:#b45309;font-weight:700} .else{color:#2563eb} .empty{color:#b91c1c}
.ok{font-size:18px;color:#15803d;font-weight:700}
@media print{body{background:#fff;margin:0} .doc{page-break-before:always} details{display:none} .dates a{color:#1f2937}}
</style></head><body>
<h1>X 光 finding 還沒填</h1><button onclick="print()" style="float:right;margin-top:-34px;font-size:15px;padding:6px 14px">列印（每位醫師一頁）</button>
<div class="sub">就診日期 $($StartDate.ToString('yyyy/MM/dd')) ～ $($EndDate.ToString('yyyy/MM/dd'))　·　這段日期有 finding 範本的 X 光處置共 $($Result.Total) 筆，還沒填 <b>$($Result.Rows.Count)</b> 筆。<br>
檢查的代碼：$(ConvertTo-HtmlText $codesText)。「只有範本，還沒填」＝ O 欄跟範本一樣，沒有加任何字、也沒勾選項。<br>
補法：在 Cooper 打開那次就診，在那個 X 光處置的 O 欄填 finding。改好後再按一次就會從清單消失。　產生時間：$((Get-Date).ToString('yyyy/MM/dd HH:mm'))</div>
"@)
    if (-not $Result.Rows.Count) { [void]$sb.Append('<p class="ok">✓ 都填好了。</p>') }
    # Doctor -> month -> day (2026-12-04, the clinic: 「依照醫師 跟 日期 分類 某醫師 哪一天
    # 當天中有哪些病人還沒填 然後把該月份還沒填的日期列出來」).
    $wd = '日一二三四五六'
    $byDoc = @($Result.Rows | Group-Object Doctor | Sort-Object Name)
    $anchor = @{}; $n = 0
    foreach ($g in $byDoc) { foreach ($d in ($g.Group | Group-Object Date)) { $n++; $anchor["$($g.Name)|$($d.Name)"] = "d$n" } }
    $people = { param($rows) @($rows | ForEach-Object { "$($_.Pid)|$($_.VisitNo)" } | Select-Object -Unique).Count }
    $dayLink = { param($doc, $d) $dt = [datetime]::ParseExact($d.Name, 'yyyy/MM/dd', $null); "<a href=`"#$($anchor["$doc|$($d.Name)"])`">$($dt.ToString('M/d'))（$(& $people $d.Group) 位）</a>" }
    if ($byDoc.Count) {
        # Overview: every doctor's days still open, month by month.
        [void]$sb.Append('<h3 style="color:#1f2937">總覽：每位醫師、每個月還沒填的日期（點日期跳到那天）</h3><table><tr><th>醫師</th><th>月份</th><th>還沒填的日期（那天幾位病人）</th><th>合計</th></tr>')
        foreach ($g in $byDoc) {
            foreach ($mo in ($g.Group | Group-Object { $_.Date.Substring(0, 7) } | Sort-Object Name)) {
                $days = @($mo.Group | Group-Object Date | Sort-Object Name)
                $links = ($days | ForEach-Object { & $dayLink $g.Name $_ }) -join ''
                [void]$sb.Append("<tr><td style=`"white-space:nowrap`">$(ConvertTo-HtmlText $g.Name)</td><td style=`"white-space:nowrap`">$([int]$mo.Name.Substring(0, 4)) 年 $([int]$mo.Name.Substring(5, 2)) 月</td><td class=`"dates`">$links</td><td style=`"white-space:nowrap`">$($days.Count) 天、$(& $people $mo.Group) 位病人</td></tr>")
            }
        }
        [void]$sb.Append('</table>')
    }
    # Each doctor: one line per day with the patients' names, like the note the
    # clinic writes by hand (「類似這樣」: 「11/5 姓名、姓名、姓名」); one page each when printed.
    foreach ($g in $byDoc) {
        $allDays = @($g.Group | Group-Object Date)
        [void]$sb.Append("<section class=`"doc`"><h2>$(ConvertTo-HtmlText $g.Name) 醫師：$($allDays.Count) 天、$(& $people $g.Group) 位病人的 X 光 finding 還沒填</h2>")
        foreach ($mo in ($g.Group | Group-Object { $_.Date.Substring(0, 7) } | Sort-Object Name)) {
            $days = @($mo.Group | Group-Object Date | Sort-Object Name)
            [void]$sb.Append("<h3>$([int]$mo.Name.Substring(0, 4)) 年 $([int]$mo.Name.Substring(5, 2)) 月（$($days.Count) 天）</h3><div class=`"note`">")
            foreach ($d in $days) {
                $dt = [datetime]::ParseExact($d.Name, 'yyyy/MM/dd', $null)
                $who = foreach ($v in ($d.Group | Sort-Object Pid, VisitNo | Group-Object { "$($_.Pid)|$($_.VisitNo)" })) {
                    $r = $v.Group[0]
                    $mark = $(if (@($v.Group | Where-Object Elsewhere).Count) { '<sup class="else" title="別的欄位有字，finding 可能寫在別的地方">？</sup>' })
                    if ($r.Sign) { $mark += "<sup class=`"empty`" title=`"電子病歷$($r.Sign)（已經送到待簽區）`">$(ConvertTo-HtmlText $r.Sign)</sup>" }
                    "<span class=`"who`" title=`"$(ConvertTo-HtmlText ("病歷編號 $($r.Pid)　" + (($v.Group | ForEach-Object { "$($_.Code) $($_.Tooth)".Trim() }) -join '、')))`">$(ConvertTo-HtmlText $(if ($r.Name) { $r.Name } else { $r.Pid }))$mark</span>"
                }
                $cls = $(if ($d.Name -eq $today) { ' today' } else { '' })
                [void]$sb.Append("<div class=`"line$cls`" id=`"$($anchor["$($g.Name)|$($d.Name)"])`"><span class=`"day`">$($dt.ToString('M/d'))<small>（$($wd[[int]$dt.DayOfWeek])）</small></span><span class=`"names`">$($who -join '、')</span>$(if ($cls) { '<small>今天，可能還沒寫完</small>' })</div>")
            }
            [void]$sb.Append('</div>')
        }
        # The same rows with chart numbers, codes and teeth, for finding them in Cooper.
        [void]$sb.Append("<details><summary>明細（病歷編號、處置、牙位）</summary><table class=`"list`"><tr><th>日期</th><th>病歷編號</th><th>姓名</th><th>處置</th><th>牙位</th><th>狀態</th></tr>")
        foreach ($r in ($g.Group | Sort-Object Roc, Pid, VisitNo, Code)) {
            $st = ConvertTo-HtmlText $r.State
            if ($r.State -like 'O 欄是空的*') { $st = "<span class=`"empty`">$st</span>" }
            if ($r.Elsewhere) { $st += '<br><span class="else">（別的欄位有字，finding 可能寫在別的地方，請看一下）</span>' }
            if ($r.Sign) { $st += "<br><span class=`"empty`">電子病歷$(ConvertTo-HtmlText $r.Sign)（已經送到待簽區）</span>" }
            [void]$sb.Append("<tr><td>$(ConvertTo-HtmlText $r.Date)</td><td>$(ConvertTo-HtmlText $r.Pid)</td><td>$(ConvertTo-HtmlText $r.Name)</td><td>$(ConvertTo-HtmlText "$($r.Code) $($r.CodeName)")</td><td>$(ConvertTo-HtmlText $r.Tooth)</td><td>$st</td></tr>")
        }
        [void]$sb.Append('</table></details></section>')
    }
    [void]$sb.Append('</body></html>')
    [IO.File]::WriteAllText($path, $sb.ToString(), (New-Object Text.UTF8Encoding($true)))
    return $path
}

if ($MyInvocation.InvocationName -ne '.') {
    try {
        try { & "$PSScriptRoot\cleanup_old_files.ps1" -Auto } catch {}    # old lists, films and logs on this PC
        if ($StartDate -gt $EndDate) { throw '開始日期不能晚於結束日期。' }
        Write-Host ("讀取 Cooper 病歷：{0:yyyy/MM/dd} ～ {1:yyyy/MM/dd}…" -f $StartDate, $EndDate)
        $res = Find-UnwrittenFindings -StartDate $StartDate -EndDate $EndDate
        $path = Write-FindingReport $res $StartDate $EndDate
        Write-Host ("X 光 finding：共 {0} 筆，還沒填 {1} 筆。" -f $res.Total, $res.Rows.Count)
        foreach ($g in ($res.Rows | Group-Object Doctor)) { Write-Host ("  {0}：{1} 筆" -f $g.Name, $g.Count) }
        Write-Host "清單：$path"
        if (-not $NoOpen) { Start-Process $path }
    } catch {
        Write-Host "執行中斷：$($_.Exception.Message)"
        exit 1
    }
}
