# cooper_list_make.ps1
# Makes one day's upload list (what Cooper's 「1.資料轉入選取」 makes) from the
# chart tables (2026-12-22, the clinic: 「上傳清單只產生到12/16，所以希望可以在附件工具
# 產生上傳清單 一天一個清單」, and asked how: 「工具自己寫進酷博士」).
# Needs site_config.ps1 and fastdbf.ps1 dot-sourced first.
#
# This file only WORKS OUT the records; nothing here writes. The rules were all
# read off Cooper's own records, see cooper_list_verify.ps1 (which compares the
# two field by field) and README「由程式產生上傳清單」. What was still open there
# and is settled here (2026-12-22):
#   - 說明 of a line = 名稱 + ',' + OPERASMC_<newest>.檢附說明, cut to the field's
#     80 bytes; no comma when the code has no row there
#   - X_RAY / 附件 of a line = that table's 檢附Ｘ光 / 其他附件 = Y; the
#     exam code that includes films has no row there and is always X_RAY
#   - 院內碼 = the first 6 characters of the code; on a treatment line 給藥途徑 holds the 部位 and
#     使用頻率 the 支付成數 (100 / 130), on a drug line what their names say
#   - 名稱: ( ) and the - before 單面 etc. are written full width
#   - 醫囑暨總結 / 主訴: 10 spaces before a label, 16 before text, long lines wrapped
# Fields that are the same on every record of the clinic (院所名稱, 醫事機構號 ...)
# are taken from the newest record Cooper made itself, so no clinic is written
# into the program.

$script:ListEnc = [Text.Encoding]::GetEncoding(950)
$script:ListWrapOrders = 70      # columns of text on a line of 醫囑暨總結, after the indent
$script:ListWrapLabel = 80      # and of a Ｄｘ / Ｔｘ line, label included
$script:ListWrapComplaint = 70   # and of 主訴
# operate.治療代號 (the disability class an exam fee is raised for) -> the sentence Cooper's program
# puts first in 醫囑暨總結. Its own wording, read off its records of 2024/01-2026/12.
$script:ListClassNote = @{
    FD = '使用中度以上精神疾病患者診察費'; FI = '使用中度特定身心障礙診察費'; FV = '使用中度特定身心障礙診察費'; FJ = '使用輕度特定身心障礙診察費'
    FG = '使用自閉症、失智症及極重度特定身心障礙(非精神疾病)者診察費'; LN = '使用自閉症、失智症及極重度特定身心障礙(非精神疾病)者診察費'
}
$script:ListFilmExam = '00315C', '00316C'
# The first-visit film exams, by the clinic's item on the chart line: the sentence Cooper starts
# 醫囑暨總結 with, and the 名稱 it gives 00316C (two kinds under one code).
$script:ListExamItem = @{
    '012711' = @{ First = 'Check Panoramic radiography films for initial examination'; Name = '' }
    '012721' = @{ First = 'Check four pieces of periapical films for initial examination'; Name = '感染管制年度X光片診察費含根尖周X光*4' }
    '012722' = @{ First = 'Check bite-wing and periapical films for initial examination'; Name = '感染管制年度X光片診察費含咬翼式X光*2+根尖周X光*2' }
}
$script:ListCopay = @{ '1' = 'H10'; '4' = 'H10'; '18' = 'H10'; '2' = '004'; '3' = '003'; '10' = '902' }

function Get-ListFields([string]$Path) {
    $fs = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        $h = New-Object byte[] 32; [void]$fs.Read($h, 0, 32); $out = @()
        while ($true) {
            $d = New-Object byte[] 32
            if ($fs.Read($d, 0, 32) -lt 32 -or $d[0] -eq 0x0D) { break }
            $n = [Array]::IndexOf($d, [byte]0, 0, 11); if ($n -lt 0) { $n = 11 }
            $out += [pscustomobject]@{ Name = $script:ListEnc.GetString($d, 0, $n); Type = [string][char]$d[11]; Len = [int]$d[16] }
        }
        return $out
    } finally { $fs.Close() }
}
# Rows of a table as hashtables, field name -> trimmed text.
function Read-ListRows([string]$Path, [string]$DateField, [string]$From, [string]$To, [string[]]$KeyFields, $KeySet) {
    $names = [string[]]@(Get-ListFields $Path | Where-Object { $_.Type -ne '0' } | ForEach-Object { $_.Name })
    $df = $(if ($DateField) { $DateField } else { $null })
    foreach ($r in [FastDbf]::Scan($Path, $names, $df, $From, $To, $KeyFields, $KeySet)) {
        $h = @{}; for ($i = 0; $i -lt $names.Count; $i++) { $n = $names[$i].Trim([char]0x3000, [char]' '); $h[$n] = $(if ($n -eq '位置代號') { $r[$i] } else { $r[$i].Trim() }) }    # 位置代號: leading blanks say which quadrant
        $h
    }
}
function ConvertTo-ListNumber($v) { $d = 0.0; if ([double]::TryParse(([string]$v).Trim(), [ref]$d)) { return $d }; return 0.0 }
function ConvertTo-ListAd([string]$roc) { if ($roc -match '^\d{7}$') { return (1911 + [int]$roc.Substring(0, 3)).ToString() + $roc.Substring(3) }; return '' }
function ConvertTo-ListTime([string]$t) { if ($t -match '^\d{4}$') { return $t.Substring(0, 2) + ':' + $t.Substring(2, 2) + ':00' }; return '' }
# Cut to a field's length in bytes without leaving half a character.
function Limit-ListText([string]$s, [int]$Bytes) {
    if ($script:ListEnc.GetByteCount($s) -le $Bytes) { return $s }
    $n = 0; $out = New-Object Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) { $b = $script:ListEnc.GetByteCount([string]$ch); if ($n + $b -gt $Bytes) { break }; $n += $b; [void]$out.Append($ch) }
    return $out.ToString()
}
# 位置代號 (12 characters, three per quadrant: UR UL LL LR) -> the teeth.
function ConvertTo-ListTeeth([string]$Raw, [string]$Between = '') {
    $s = $Raw.PadRight(12).Substring(0, 12); $flat = $s -replace ' ', ''
    if ($flat -eq '') { return '' }
    if ($flat -match '^(FM|UN|U[RLAB]|L[RLAB])+$') { return (@([regex]::Matches($flat, '..') | ForEach-Object { $_.Value -replace 'UN', '99' }) -join $Between) }
    $out = @()
    for ($q = 0; $q -lt 4; $q++) { foreach ($ch in $s.Substring($q * 3, 3).ToCharArray()) { if ($ch -match '[1-9]') { $out += "$($q + 1)$ch" } elseif ($ch -match '[A-E]') { $out += "$($q + 5)$([int][char]$ch - 64)" } } }
    return ($out -join $Between)
}
function ConvertTo-ListWide([string]$s) { return $s.Replace('(', '（').Replace(')', '）').Replace('-', '－') }
# 姓名2: every character whose second Big5 byte is 5C becomes XX, a blank becomes _.
function ConvertTo-ListName2([string]$Name) { return -join ($Name.ToCharArray() | ForEach-Object { $b = $script:ListEnc.GetBytes([string]$_); if ($b.Length -eq 2 -and $b[1] -eq 0x5C) { 'XX' } elseif ($_ -eq ' ') { '_' } else { [string]$_ } }) }

# Wraps one line to $script:ListWrapOrders columns the way Cooper does: at the last blank that fits,
# else (no blank) between two characters.
function Split-ListLine([string]$Line, [int]$Width, [int]$Skip = 0) {    # $Skip: a blank this near the start (after "Ｔｘ:") is no place to break
    $out = New-Object System.Collections.ArrayList
    $rest = $Line
    while ($script:ListEnc.GetByteCount($rest) -gt $Width) {
        $n = 0; $cut = 0; $blank = -1
        for ($i = 0; $i -lt $rest.Length; $i++) {
            $b = $script:ListEnc.GetByteCount([string]$rest[$i])
            if ($n + $b -gt $Width) { break }
            $n += $b; $cut = $i + 1
            if ($rest[$i] -eq ' ') { $blank = $i }
        }
        if ($cut -lt $rest.Length -and $rest[$cut] -eq ' ') { $blank = -1 }    # a full line that ends with a word: cut there, the blank starts the next line
        if ($blank -gt $Skip) { [void]$out.Add($rest.Substring(0, $blank).TrimEnd()); $rest = $rest.Substring($blank + 1) }
        else { [void]$out.Add($rest.Substring(0, $cut)); $rest = $rest.Substring($cut) }
    }
    [void]$out.Add($rest.TrimEnd())
    return $out.ToArray()
}
# A Ｄｘ / Ｔｘ line: 10 spaces, its further lines 16; as wide as the text lines.
function Format-ListLabel([string]$Text) {
    $l = @(Split-ListLine $Text.TrimEnd() $script:ListWrapLabel 3)
    return ((0..($l.Count - 1) | ForEach-Object { $(if ($_) { ' ' * 16 } else { ' ' * 10 }) + $l[$_] }) -join "`r`n")
}
function Format-ListText([string]$Text, [int]$Indent, [int]$Width) {
    $pad = ' ' * $Indent
    $lines = foreach ($l in ($Text.TrimEnd() -split "\r?\n")) { Split-ListLine $l $Width }
    return ((@($lines) | ForEach-Object { ($pad + $_).TrimEnd() }) -join "`r`n")
}

# Everything needed to work out the lists of the days From..To (民國 7 碼).
function Read-ListSource {
    param([Parameter(Mandatory)][string]$From, [string]$To = $From, [string]$MainRoot = $script:Site.CooperRoot, [string]$E2Root = $script:Site.CooperDataRoot)
    $s = @{ From = $From; To = $To; MainRoot = $MainRoot; E2Root = $E2Root }
    $s.Visits = @(Read-ListRows (Join-Path $MainRoot 'operate.DBF') '就診日期' $From $To $null $null)
    $vk = [System.Collections.Generic.HashSet[string]]::new([string[]]@($s.Visits | ForEach-Object { "$($_['病歷編號'])|$([int]$_['就診次數'])" }))
    $pk = [System.Collections.Generic.HashSet[string]]::new([string[]]@($s.Visits | ForEach-Object { $_['病歷編號'] }))
    $two = [string[]]@('病歷編號', '就診次數')
    $s.Patient = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'PATIENT.DBF') '' '' '' ([string[]]@('病歷編號')) $pk)) { $s.Patient[$r['病歷編號']] = $r }
    $s.Card = @{}
    foreach ($r in (Read-ListRows (Join-Path $MainRoot 'IC2TREAT.DBF') '' '' '' $two $vk)) {
        $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $s.Card.ContainsKey($k)) { $s.Card[$k] = $r }
    }
    $s.Doctor = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'DOCTOR.DBF') '' '' '' $null $null)) { $s.Doctor[$r['醫師代號']] = $r }
    $s.Chart = @{}; $all = @(Read-ListRows (Join-Path $MainRoot 'op_opasm.DBF') '' '' '' $two $vk)
    $s.Memo = [FastDbf]::ReadMemos((Join-Path $MainRoot 'op_opasm.FPT'), [int[]]@($all | ForEach-Object { $r = $_; foreach ($f in '處置病歷', '處置病歷S', '處置病歷O', '處置病歷A', '處置病歷R') { [int](ConvertTo-ListNumber $r[$f]) } }))
    foreach ($r in $all) { $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $s.Chart.ContainsKey($k)) { $s.Chart[$k] = New-Object System.Collections.ArrayList }; [void]$s.Chart[$k].Add($r) }
    $s.Drug = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'OP_DRUG.DBF') '' '' '' $two $vk)) { $k = "$($r['病歷編號'])|$([int]$r['就診次數'])"; if (-not $s.Drug.ContainsKey($k)) { $s.Drug[$k] = New-Object System.Collections.ArrayList }; [void]$s.Drug[$k].Add($r) }
    $s.DrugInfo = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'DRUG.DBF') '' '' '' $null $null)) { $s.DrugInfo[$r['藥品代號']] = $r }
    $s.Icd = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'ICD10_CM.DBF') '' '' '' $null $null)) { $s.Icd[$r['ICD10_CM']] = $r }
    $s.Fee = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'operlist_new.dbf') '' '' '' $null $null)) { $k = $r['健保處置碼']; if (-not $s.Fee.ContainsKey($k)) { $s.Fee[$k] = New-Object System.Collections.ArrayList }; [void]$s.Fee[$k].Add($r) }
    # Its name in 醫囑暨總結: the fee schedule's name + what the clinic's own item says after the exam.
    $s.Item = @{}; foreach ($r in (Read-ListRows (Join-Path $MainRoot 'operasm.DBF') '' '' '' $null $null)) { $s.Item[$r['複合處置碼']] = $r['中文說明'] }
    # The newest of OPERASMC_109, _110, _1102, _112, _113, _1132 ... (year of the fee schedule, then a revision).
    $noteFile = Get-ChildItem -LiteralPath $MainRoot -File | Where-Object { $_.Name -match '^operasmc_(\d+)\.dbf$' } | Sort-Object { [regex]::Match($_.Name, '\d+').Value } -Descending | Select-Object -First 1
    if (-not $noteFile) { throw "在 $MainRoot 找不到 OPERASMC_<年度>.DBF（檢附說明的對照表），沒有辦法產生上傳清單。" }
    $s.NoteFile = $noteFile.Name
    $s.Note = @{}; foreach ($r in (Read-ListRows $noteFile.FullName '' '' '' $null $null)) { if (-not $s.Note.ContainsKey($r['醫令編號'])) { $s.Note[$r['醫令編號']] = $r } }
    # 名稱: a few codes have a name of Cooper's own (00315C, 92005C, 91011C). The name on the newest
    # record Cooper made before these days wins over the fee schedule's; a year back is enough.
    $s.Name = @{}; $latest = @{}; $back = ([int]$From - 10000).ToString('0000000'); $before = ([int]$From - 1).ToString('0000000')
    foreach ($r in [FastDbf]::Scan((Join-Path $E2Root 'E_rc12.DBF'), [string[]]@('代號', '名稱', '就醫日期', '類別', '建檔日期', '操作電腦'), '就醫日期', $back, $before, $null, $null)) {
        if ($r[3] -eq '4' -or -not $r[4] -or -not $r[1].Trim() -or $r[5].Trim().EndsWith('# 附件工具')) { continue }    # not from a list this tool made (cooper_list_write.ps1)
        $c0 = $r[0].Trim(); if (-not $latest.ContainsKey($c0) -or $r[2] -ge $latest[$c0]) { $latest[$c0] = $r[2]; $s.Name[$c0] = $r[1].Trim() }
    }
    return $s
}
function Get-ListFee($Source, [string]$Code, [string]$Roc) {
    if (-not $Source.Fee.ContainsKey($Code)) { return $null }
    return @($Source.Fee[$Code] | Where-Object { $_['開始日期'] -le $Roc -and ($_['結束日期'] -eq '' -or $_['結束日期'] -ge $Roc) } | Sort-Object { $_['開始日期'] } -Descending)[0]
}

# Does Cooper put this visit on the list?
function Test-ListVisit($Visit) { return ((ConvertTo-ListNumber $Visit['申報金額']) -gt 0) }    # 健保否 = N with a claim is on it too (18 of 18)

# One visit -> @{ Main = E_rc11 fields; Lines = E_rc12 rows; Problems }. Only the fields the chart decides.
function New-ListRecord($Source, $Visit) {
    $k = "$($Visit['病歷編號'])|$([int]$Visit['就診次數'])"; $roc = $Visit['就診日期']
    $p = $Source.Patient[$Visit['病歷編號']]; $d = $Source.Doctor[$Visit['醫師代號']]; $card = $Source.Card[$k]
    $problems = @()
    if (-not $p) { $problems += '找不到病患資料'; $p = @{} }
    if (-not $d) { $problems += '找不到醫師資料'; $d = @{} }
    # 療程序號 = the card year (3) and card number (4) the course was begun with; a later visit of
    # the course may have no card reading of its own.
    $course = $Visit['療程序號']; $cardYear = $roc.Substring(0, 3)
    if ($course -match '^(\d{3})(\S{2,4})$') { $cardYear = $Matches[1]; if (-not $card) { $card = @{ 就醫序號 = $Matches[2] } } }
    if (-not $card) { $card = @{} }
    $chart = @(); if ($Source.Chart.ContainsKey($k)) { $chart = @($Source.Chart[$k] | Sort-Object { [int]$_['診斷順序'] }) }
    $drugs = @(); if ($Source.Drug.ContainsKey($k)) { $drugs = @($Source.Drug[$k] | Sort-Object { [int]$_['開藥順序'] }) }
    # 支付成數 (kept in 使用頻率): under 4 the raised fee is written as the plain fee + 130; everything
    # else, fillings (89...) of the under-4s too, as the chart's price + 100. 2025/12-2026/12, 17,367 lines.
    $under4 = $p['出生日期'] -match '^\d{7}$' -and ([int]$roc - [int]$p['出生日期']) -lt 40000
    $first = @(); $rest = @(); $complaint = @(); $orders = @(); $remarks = @()
    foreach ($a in $chart) {
        $teeth = ConvertTo-ListTeeth $a['位置代號']; $teethText = ConvertTo-ListTeeth $a['位置代號'] ' '; if (-not $teethText) { $teethText = $a['位置代號'].Trim() }; $part = $a['部位']
        $memo = { param($f) [string]$Source.Memo[[int](ConvertTo-ListNumber $a[$f])] }
        foreach ($pair in @('C.C.', '處置病歷S'), @('C.F.', '處置病歷O')) {
            $t = & $memo $pair[1]
            if ($t.Trim()) { $complaint += (' ' * 10) + $pair[0] + ': ' + (Format-ListText $t 16 $script:ListWrapComplaint).TrimStart(' ') }
        }
        $t = & $memo '處置病歷R'; if ($t.Trim()) { $remarks += (Format-ListText "MEMO: $t" 16 $script:ListWrapOrders).Substring(6) }
        foreach ($j in 1..4) {
            $code = $a["健保代號$j"]; if (-not $code) { continue }
            $fee = Get-ListFee $Source $code $roc; $note = $Source.Note[$code]
            $price = ConvertTo-ListNumber $a["健保單價$j"]; $qty = [int](ConvertTo-ListNumber $a["健保數量$j"])
            $isFilmExam = $script:ListFilmExam -contains $code
            $isExam = -not $isFilmExam -and $code -match '^0[01]\d{3}C$'    # an exam code without films: in the text, not a line
            if (-not $fee -and -not $isExam) { $problems += "支付標準表沒有代碼 $code" }
            $name = $(if ($Source.Name.ContainsKey($code)) { $Source.Name[$code] } elseif ($fee) { ConvertTo-ListWide $fee['中文說明'] } else { ConvertTo-ListWide ([string]$Source.Item[$code]) })
            if (-not $isExam) {
            if ($isFilmExam -and $script:ListExamItem.ContainsKey($a['處置代號']) -and $script:ListExamItem[$a['處置代號']].Name) { $name = $script:ListExamItem[$a['處置代號']].Name }
            $line = [ordered]@{ 代號 = $code; 牙位 = $teeth; 名稱 = (Limit-ListText $name 80) }
            if ($isFilmExam) {
                $line.部位 = 'FM'; $line.類別 = '0'; $line.單價 = [int](ConvertTo-ListNumber $Visit['診察費']); $line.總量 = 1; $line.金額 = $line.單價
            } else {
                $feePrice = $(if ($fee) { ConvertTo-ListNumber $fee['健保金額'] } else { 0 })
                $line.部位 = $part; $line.類別 = '2'; $raised = $under4 -and $feePrice -gt 0 -and $code -notlike '89*' -and [Math]::Round(100 * $price / $feePrice) -eq 130
                $line.單價 = [int]$(if ($raised) { $feePrice } else { $price }); $line.使用頻率 = $(if ($raised) { '130' } else { '100' }); $line.給藥途徑 = $part.Substring(0, [Math]::Min(4, $part.Length))
               ; $line.總量 = $qty; $line.金額 = [int]($price * $qty)
            }
            $line.院內碼 = $code.Substring(0, [Math]::Min(6, $code.Length)); $line.次量 = 0.0
            $line.說明 = Limit-ListText $(if ($note) { "$name,$($note['檢附說明'])" } else { $name }) 80
            $line.X_RAY = [bool]($isFilmExam -or ($note -and $note['檢附Ｘ光'] -eq 'Y')); $line.附件 = [bool]($note -and $note['其他附件'] -eq 'Y')
            if ($isFilmExam) { $first += $line } else { $rest += $line }
            }
            # 醫囑暨總結: Ｄｘ, the text of the A field, Ｔｘ, the text of the chart line
            $icd = $a['國際病碼A1']; $icdRow = $Source.Icd[$icd]; $partText = $(if ($part) { "($part) " } else { '' })
            $orders += Format-ListLabel "Ｄｘ: $teethText $partText$(if ($icdRow) { $icdRow['中文名稱10'] + ' ' })$(if ($icd) { "($icd)" })"
            $t = & $memo '處置病歷A'; if ($t.Trim()) { $orders += Format-ListText $t 16 $script:ListWrapOrders }
            $txName = $(if ($isFilmExam) { (ConvertTo-ListWide $(if ($fee) { $fee['中文說明'] } else { '' })) + '-' + ([string]$Source.Item[$a['處置代號']] -replace '^[^-]*-', '') } else { $name })
            $tx = & $memo '處置病歷'
            if (-not $tx.Trim() -and $code -notlike '89*') { $partText = '' }    # no treatment text, no 部位 either (92001C 12 of 12; fillings always show it)
            $orders += Format-ListLabel "Ｔｘ: $txName $partText($code)"
            if ($tx.Trim()) { $orders += Format-ListText $tx 16 $script:ListWrapOrders }
        }
    }
    foreach ($x in $drugs) {
        $code = $x['健保藥品碼']; $info = $Source.DrugInfo[$code]
        if (-not $info) { $problems += "藥品表沒有代碼 $code" }
        $name = Limit-ListText $(if ($info) { $info['藥品名稱'].TrimEnd('?') } else { '' }) 80
        $rest += [ordered]@{ 代號 = $code; 牙位 = ''; 名稱 = $name; 部位 = ''; 類別 = '4'; 單價 = [int][Math]::Floor((ConvertTo-ListNumber $x['健保單價'])); 總量 = [int]((ConvertTo-ListNumber $x['每日用量']) * [int](ConvertTo-ListNumber $x['天數'])); 金額 = 0
                             說明 = $name; X_RAY = $false; 調劑方式 = '交付調劑'; 院內碼 = $code.Substring(0, [Math]::Min(6, $code.Length)); 次量 = (ConvertTo-ListNumber $x['每次劑量']); 天數 = [int](ConvertTo-ListNumber $Visit['處方天數']); 使用頻率 = $x['使用頻率']; 給藥途徑 = $x['給藥途徑'] }
    }
    # Cooper starts the text of a first-visit film exam with these two lines, its own (the break is not at the wrap width).
    if ($script:ListFilmExam -contains $Visit['健保診察碼']) {
        $item = @($chart | ForEach-Object { $_['處置代號'] } | Where-Object { $script:ListExamItem.ContainsKey($_) })[0]
        if (-not $item) { $problems += "診察碼 $($Visit['健保診察碼']) 沒有對應的 X 光診察處置（012711／012721／012722）" }
        else { $orders = @(("{0}Ｔｘ: {2}`r`n{1}in this year ({3})" -f (' ' * 10), (' ' * 16), $script:ListExamItem[$item].First, $Visit['健保診察碼'])) + $orders }
    }
    $class = $Visit['治療代號']
    if ($class -and $script:ListClassNote.ContainsKey($class)) { $orders = @(Format-ListLabel "註: $($script:ListClassNote[$class])") + $orders }
    elseif ($class) { $problems += "治療代號 $class 的寫法還沒有跟 Cooper 比對過" }
    $lines = @($first) + @($rest); $codes = @($lines | ForEach-Object { $_.代號 })
    $icds = @($chart | ForEach-Object { $_['國際病碼A1']; $_['國際病碼A2'] } | Where-Object { $_ } | Select-Object -Unique)
    $copay = $(if ($codes -contains '81') { '009' } else { [string]$script:ListCopay[(ConvertTo-ListNumber $Visit['部份負擔碼']).ToString('0')] })
    if (-not $copay) { $problems += "不認識的部份負擔碼 $($Visit['部份負擔碼'])" }
    $num = { param($f) [int](ConvertTo-ListNumber $Visit[$f]) }
    $main = [ordered]@{
        病歷編號 = $Visit['病歷編號']; 就診次數 = [int]$Visit['就診次數']; 就醫日期 = $roc; 結束日期 = $roc; 出生日期 = $p['出生日期']; 健保卡序號 = $card['就醫序號']
        姓名 = $p['病患姓名']; X00127C = [bool]($script:ListFilmExam -contains $Visit['健保診察碼'])
        X_RAY = [bool](@($lines | Where-Object { $_.X_RAY }).Count); 附件 = [bool](@($lines | Where-Object { $_.附件 }).Count)
        醫師姓名 = $d['醫師姓名']; 狀態 = '新增'; 醫師代號 = $Visit['醫師代號']; 醫身份證號 = $d['身份證號']; 姓名2 = (ConvertTo-ListName2 ([string]$p['病患姓名']))
        異動日期 = $(if ($Visit['異動日期14'].Length -ge 8) { $Visit['異動日期14'].Substring(0, 8) } else { '' }); 產生日期 = $roc; 身份證號 = $p['身份證號']
        診察費代號 = $Visit['健保診察碼']; 部份負擔號 = $copay; 診察費 = (& $num '診察費'); 藥事服務費 = (& $num '藥事服務費'); 用藥金額 = (& $num '用藥明細費'); 診療金額 = (& $num '診療明細費')
        合計金額 = (& $num '健保金額'); 部份負擔額 = (& $num '自付金額'); 申請金額 = (& $num '申報金額'); 卡年度 = $cardYear; 身份 = '健保'
        生日 = (ConvertTo-ListAd $p['出生日期']); 性別 = $p['性別']; 住宅電話 = $p['住宅電話']; 行動電話 = $p['行動電話']; 公司電話 = $p['公司電話']; 連絡地址 = $p['地址']; EMAIL = $p['EMAIL']
        初診日期 = (ConvertTo-ListAd $p['初診日期']); 掛號時間 = (ConvertTo-ListTime $Visit['掛號時間']); 完診時間 = (ConvertTo-ListTime $Visit['結束時間'])
        ICD = [string]$icds[0]; ICD1 = [string]$icds[1]; ICD2 = [string]$icds[2]; ICD3 = [string]$icds[3]; ICD4 = [string]$icds[4]; ICD5 = [string]$icds[5]
        調劑方式 = $(if ($drugs.Count) { '交付調劑' } else { '' }); 給藥日份 = (& $num '處方天數'); 案件分類 = $(if ($codes.Count -and @($codes | Where-Object { $_ -ne '92005C' }).Count -eq 0) { '11' } else { '19' })
        給付類別 = $Visit['給付類別']; 部分負擔號 = $copay
        主訴 = $(if ($complaint.Count) { $complaint -join "`r`n" } else { 'C.C' }); 就診註記 = ($remarks -join "`r`n"); 醫囑暨總結 = ($orders -join "`r`n")
        異動方式14 = $Visit['異動方式14']; 異動日期14 = $Visit['異動日期14']; O_IKEY = [int]$Visit['IKEY']
    }
    return [pscustomobject]@{ Key = $k; Main = $main; Lines = $lines; Problems = @($problems | Select-Object -Unique) }
}
