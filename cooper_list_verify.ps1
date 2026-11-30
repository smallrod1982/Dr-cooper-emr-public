# cooper_list_verify.ps1
# READ-ONLY experiment (2026-11-28): could this tool produce what Cooper's
# 「1.資料轉入選取」 produces, instead of a person pressing that button?
#
# It derives, in memory, what each visit's upload-list record (E_rc11) and
# treatment lines (E_rc12) should be from the chart tables, compares that with
# what Cooper itself generated, and prints for every field how many records
# agree. It writes nothing anywhere and prints no patient values -- only field
# names, codes and counts.
#
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File cooper_list_verify.ps1 -From 1151101 -To 1151125 [-Diag] [-NoText]
#   ... -Dates 1151124,1151125
#
# The rules, all read off Cooper's own records (README「能不能由程式自己產生上傳
# 清單」has how each was found):
#   main record (E_rc11)
#   - copies of operate / PATIENT / DOCTOR / IC2TREAT fields; money fields from operate
#   - 生日, 初診日期 (PATIENT.初診日期), 異動日期: 西元 8 digits; 卡年度 = 民國年
#   - 掛號時間 / 完診時間 = operate.掛號時間 / 結束時間 as HH:mm:00
#   - 姓名2 = 姓名 with every character whose Big5 second byte is 5C written as XX
#   - ICD…ICD5 = the lines' 國際病碼A1, A2 in 診斷順序, without repeats
#   - X00127C = the exam code is one that includes the first-visit film (00315C, 00316C)
#   - 部份負擔號 = 009 when the visit has code 81, otherwise by operate.部份負擔碼
#     (1, 4, 18 -> H10; 2 -> 004; 3 -> 003; 10 -> 902)
#   - 案件分類 = 11 when the only code is 92005C, otherwise 19
#   - 調劑方式 = 交付調劑 when there are drugs
#   treatment lines (E_rc12)
#   - the film exam code first (類別 0, 部位 FM, price = operate.診察費), then the
#     lines' 健保代號1..4 in 診斷順序 (類別 2; other 0xxxxC exam codes are left out),
#     then the drugs (類別 4)
#   - 牙位 from the 12-character 位置代號: three characters per quadrant in the order
#     UR, UL, LL, LR; A-E are primary teeth (quadrants 5-8); area codes kept, UN -> 99
#   - 單價 = the fee schedule (operlist_new) on that date, 金額 = chart price x quantity
#   - drugs: 單價 = whole part of the price, 次量 = 每次劑量, 天數 = operate.處方天數,
#     總量 = 每日用量 x the drug's own 天數, 金額 = 0
#   text
#   - 主訴: per line "          C.C.: " + 處置病歷S and "          C.F.: " + 處置病歷O,
#     joined by CRLF, further lines of a text indented 16 spaces; "C.C" when empty
#   - 醫囑暨總結: per code "Ｄｘ: teeth (部位) diagnosis (ICD)" + 處置病歷A, then
#     "Ｔｘ: name (部位) (code)" + the treatment text, word-wrapped by Cooper
# Not reproduced: Cooper's word-wrapping of 醫囑暨總結 (compared without white
# space), where the per-line X_RAY / 附件 flags come from, the batch record
# (E_rc10), and the 35 fields that hold the time and PC of generating, fixed
# clinic settings, or upload / signing state filled in later. Records whose
# 建檔日期 is blank were not made by the normal program and are left out.

param(
    [string[]]$Dates,                    # 民國 7 碼 visit dates, or use -From / -To
    [string]$From, [string]$To,
    [switch]$NoText,                     # skip the two text fields (they need the memo files; slower)
    [switch]$Diag                        # for what differs: the shape of both values, and whether the chart was changed after Cooper generated
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
if ([IntPtr]::Size -ne 4) { throw '請用 32-bit PowerShell 執行（讀文字欄位要用 VFP OLE DB）。' }
$Dates = @($Dates | ForEach-Object { $_ -split '[,\s]+' } | Where-Object { $_ })    # -File passes "a,b,c" as one string
if (-not $From -and -not $Dates.Count) { $Dates = @('1151125') }
if ($From -and -not $To) { $To = $From }
. "$PSScriptRoot\site_config.ps1"
. "$PSScriptRoot\fastdbf.ps1"
$root = $script:Site.CooperRoot; $e2 = $script:Site.CooperDataRoot

function Get-DbfFieldInfo([string]$path) {
    $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite')
    try {
        $h = New-Object byte[] 32; [void]$fs.Read($h, 0, 32); $big5 = [Text.Encoding]::GetEncoding(950); $out = @()
        while ($true) { $d = New-Object byte[] 32; if ($fs.Read($d, 0, 32) -lt 32 -or $d[0] -eq 0x0D) { break }; $n = [Array]::IndexOf($d, [byte]0, 0, 11); if ($n -lt 0) { $n = 11 }; $out += [pscustomobject]@{ Name = $big5.GetString($d, 0, $n); Type = [string][char]$d[11] } }
        return $out
    } finally { $fs.Close() }
}
function Read-Vfp([string]$dir, [string]$sql) {
    $c = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$dir;Collating Sequence=machine;Mode=Read;")
    $c.Open()
    try { $da = New-Object System.Data.OleDb.OleDbDataAdapter($sql, $c); $t = New-Object System.Data.DataTable; [void]$da.Fill($t); return ,$t } finally { $c.Close() }
}
# A table's rows as hashtables (field name -> raw string). By visit date (the dates or the range asked for), by key set, or all.
function Read-Rows([string]$path, [string]$dateField, [string[]]$keyFields, $keySet) {
    $f = [string[]]@((Get-DbfFieldInfo $path) | Where-Object { $_.Type -ne 'M' } | ForEach-Object { $_.Name }); $out = New-Object System.Collections.ArrayList
    $raw = if ($dateField -and $From) { [FastDbf]::Scan($path, $f, $dateField, $From, $To, $null, $null) }
           elseif ($dateField) { foreach ($d in $Dates) { [FastDbf]::Scan($path, $f, $dateField, $d, $d, $null, $null) } }
           else { [FastDbf]::Scan($path, $f, $null, $null, $null, $keyFields, $keySet) }
    foreach ($r in $raw) { $h = @{}; for ($i = 0; $i -lt $f.Count; $i++) { $h[$f[$i]] = $r[$i] }; [void]$out.Add($h) }
    return ,$out
}
function T($v) { ([string]$v).Trim() }
function Roc-ToAd([string]$roc) { $r = T $roc; if ($r -match '^\d{7}$') { return (1911 + [int]$r.Substring(0, 3)).ToString() + $r.Substring(3) }; return '' }
function Hm([string]$t) { $x = T $t; if ($x -match '^\d{4}$') { return $x.Substring(0, 2) + ':' + $x.Substring(2, 2) + ':00' }; return '' }
function Num($v) { $d = 0.0; if ([double]::TryParse((T $v), [ref]$d)) { return $d.ToString('0.####') }; return (T $v) }
function Get-Shape([string]$v) { $x = (T $v); $x = [regex]::Replace($x, '[\u3400-\u9fff\uf900-\ufaff]', '中'); $x = [regex]::Replace($x, '[0-9]', '9'); $x = [regex]::Replace($x, '[a-z]', 'a'); return [regex]::Replace($x, '[A-Z]', 'A') }
# 位置代號 -> the teeth, one entry each. See the header for the layout.
function Convert-Tooth([string]$raw) {
    $s = ([string]$raw).PadRight(12).Substring(0, 12); $flat = $s -replace ' ', ''
    if ($flat -eq '') { return @() }
    if ($flat -match '^(FM|UN|U[RLAB]|L[RLAB])+$') { return @([regex]::Matches($flat, '..') | ForEach-Object { $_.Value -replace 'UN', '99' }) }
    $out = @()
    for ($q = 0; $q -lt 4; $q++) { foreach ($ch in $s.Substring($q * 3, 3).ToCharArray()) { if ($ch -match '[1-8]') { $out += "$($q + 1)$ch" } elseif ($ch -match '[A-E]') { $out += "$($q + 5)$([int][char]$ch - 64)" } } }
    return $out
}
$big5 = [Text.Encoding]::GetEncoding(950)
function Convert-Name2([string]$name) { -join ((T $name).ToCharArray() | ForEach-Object { $b = $big5.GetBytes([string]$_); if ($b.Length -eq 2 -and $b[1] -eq 0x5C) { 'XX' } else { [string]$_ } }) }

# ---- load (read-only) ----
$E = Read-Rows (Join-Path $e2 'E_rc11.DBF') '就醫日期' $null $null
$normal = @($E | Where-Object { T $_.建檔日期 })
"就醫日期 $(if ($From) { "$From ～ $To" } else { $Dates -join '、' })：Cooper 產生的主檔 $($E.Count) 筆，其中用平常的程式產生（有建檔日期）$($normal.Count) 筆"
if ($normal.Count -eq 0) { return }
$visitSet = [System.Collections.Generic.HashSet[string]]::new([string[]]@($normal | ForEach-Object { "$(T $_.病歷編號)|$([int]$_.就診次數)" }))
$pidSet = [System.Collections.Generic.HashSet[string]]::new([string[]]@($normal | ForEach-Object { T $_.病歷編號 }))
$ikeySet = [System.Collections.Generic.HashSet[string]]::new([string[]]@($normal | ForEach-Object { T $_.O_IKEY }))
function Index-One($rows, [scriptblock]$key) { $h = @{}; foreach ($r in $rows) { $k = & $key $r; if (-not $h.ContainsKey($k)) { $h[$k] = $r } }; return $h }
function Index-Many($rows, [scriptblock]$key) { $h = @{}; foreach ($r in $rows) { $k = & $key $r; if (-not $h.ContainsKey($k)) { $h[$k] = New-Object System.Collections.ArrayList }; [void]$h[$k].Add($r) }; return $h }
$vk = { param($r) "$(T $r.病歷編號)|$([int]$r.就診次數)" }
$opBy = Index-One (Read-Rows (Join-Path $root 'operate.DBF') '就診日期' $null $null) $vk
$ptBy = Index-One (Read-Rows (Join-Path $root 'PATIENT.DBF') $null ([string[]]@('病歷編號')) $pidSet) { param($r) T $r.病歷編號 }
$icBy = Index-One (Read-Rows (Join-Path $root 'IC2TREAT.DBF') $null ([string[]]@('病歷編號', '就診次數')) $visitSet) $vk
$docBy = Index-One (Read-Rows (Join-Path $root 'DOCTOR.DBF') $null $null $null) { param($r) T $r.醫師代號 }
$asmBy = Index-Many (Read-Rows (Join-Path $root 'op_opasm.DBF') $null ([string[]]@('病歷編號', '就診次數')) $visitSet) $vk
$drugBy = Index-Many (Read-Rows (Join-Path $root 'OP_DRUG.DBF') $null ([string[]]@('病歷編號', '就診次數')) $visitSet) $vk
$lineBy = Index-Many (Read-Rows (Join-Path $e2 'E_rc12.DBF') $null ([string[]]@('O_IKEY')) $ikeySet) { param($r) T $r.O_IKEY }
$feeBy = Index-Many (Read-Rows (Join-Path $root 'operlist_new.dbf') $null $null $null) { param($r) T $r.健保處置碼 }
$drugInfo = Index-One (Read-Rows (Join-Path $root 'DRUG.DBF') $null $null $null) { param($r) T $r.藥品代號 }
$icdName = Index-One (Read-Rows (Join-Path $root 'ICD10_CM.DBF') $null $null $null) { param($r) T $r.ICD10_CM }
$itemBy = Index-One (Read-Rows (Join-Path $root 'operasm.DBF') $null $null $null) { param($r) T $r.複合處置碼 }
# The fee schedule row in force on a date: the latest that has started and not ended.
function Get-Fee([string]$code, [string]$roc) { @(@($feeBy[$code]) | Where-Object { $_ -and (T $_.開始日期) -le $roc -and ((T $_.結束日期) -eq '' -or (T $_.結束日期) -ge $roc) } | Sort-Object { T $_.開始日期 } -Descending)[0] }

$filmExam = '00315C', '00316C'
$copayByCode = @{ '1' = 'H10'; '4' = 'H10'; '18' = 'H10'; '2' = '004'; '3' = '003'; '10' = '902' }
# What the visit's lines should be, in Cooper's order.
function Get-ExpectedLines($c) {
    $roc = T $c.O.就診日期; $first = New-Object System.Collections.ArrayList; $rest = New-Object System.Collections.ArrayList
    foreach ($a in $c.Asm) {
        foreach ($j in 1..4) {
            $code = T $a."健保代號$j"; if (-not $code) { continue }
            $fee = Get-Fee $code $roc; $price = [double](Num $a."健保單價$j"); $qty = [int][double](Num $a."健保數量$j")
            if ($filmExam -contains $code) { [void]$first.Add(@{ Code = $code; Kind = '0'; Tooth = (Convert-Tooth $a.位置代號) -join ''; Part = 'FM'; Price = [int][double](Num $c.O.診察費); Qty = 1; Amount = [int][double](Num $c.O.診察費); Name = $(if ($fee) { T $fee.中文說明 }); A = $a }) }
            elseif ($code -match '^0[01]\d{3}C$') { continue }
            else { [void]$rest.Add(@{ Code = $code; Kind = '2'; Tooth = (Convert-Tooth $a.位置代號) -join ''; Part = (T $a.部位); Price = $(if ($fee) { [int][double](Num $fee.健保金額) } else { [int]$price }); Qty = $qty; Amount = [int]($price * $qty); Name = $(if ($fee) { T $fee.中文說明 }); A = $a }) }
        }
    }
    $out = @($first) + @($rest)
    foreach ($d in $c.Drugs) { $m = $drugInfo[(T $d.健保藥品碼)]
        $out += @{ Code = (T $d.健保藥品碼); Kind = '4'; Tooth = ''; Part = ''; Price = [int][Math]::Floor([double](Num $d.健保單價)); Qty = [double](Num $d.每日用量) * [int][double](Num $d.天數); Amount = 0; Name = $(if ($m) { T $m.藥品名稱 })
                  Dose = (Num $d.每次劑量); Days = (Num $c.O.處方天數); Freq = (T $d.使用頻率); Route = (T $d.給藥途徑); InCode = $(if ($m) { T $m.院內碼 }) } }
    return ,$out
}

# ---- the main record: field -> what the chart says it should be ----
$rules = [ordered]@{
    '就醫日期'   = { param($c) T $c.O.就診日期 }
    '結束日期'   = { param($c) T $c.O.就診日期 }
    '出生日期'   = { param($c) T $c.P.出生日期 }
    '健保卡序號' = { param($c) T $c.IC.就醫序號 }
    '姓名'       = { param($c) T $c.P.病患姓名 }
    '姓名2'      = { param($c) Convert-Name2 $c.P.病患姓名 }
    'X00127C'    = { param($c) if ($filmExam -contains (T $c.O.健保診察碼)) { 'T' } else { 'F' } }
    '醫師姓名'   = { param($c) T $c.D.醫師姓名 }
    '醫師代號'   = { param($c) T $c.O.醫師代號 }
    '醫身份證號' = { param($c) T $c.D.身份證號 }
    '身份證號'   = { param($c) T $c.P.身份證號 }
    '診察費代號' = { param($c) T $c.O.健保診察碼 }
    '部份負擔號' = { param($c) if ($c.Codes -contains '81') { '009' } else { [string]$copayByCode[(Num $c.O.部份負擔碼)] } }
    '部分負擔號' = { param($c) if ($c.Codes -contains '81') { '009' } else { [string]$copayByCode[(Num $c.O.部份負擔碼)] } }
    '診察費'     = { param($c) Num $c.O.診察費 }
    '藥事服務費' = { param($c) Num $c.O.藥事服務費 }
    '用藥金額'   = { param($c) Num $c.O.用藥明細費 }
    '診療金額'   = { param($c) Num $c.O.診療明細費 }
    '合計金額'   = { param($c) Num $c.O.健保金額 }
    '部份負擔額' = { param($c) Num $c.O.自付金額 }
    '申請金額'   = { param($c) Num $c.O.申報金額 }
    '卡年度'     = { param($c) (T $c.O.就診日期).Substring(0, 3) }
    '生日'       = { param($c) Roc-ToAd $c.P.出生日期 }
    '性別'       = { param($c) T $c.P.性別 }
    '住宅電話'   = { param($c) T $c.P.住宅電話 }
    '行動電話'   = { param($c) T $c.P.行動電話 }
    '公司電話'   = { param($c) T $c.P.公司電話 }
    '連絡地址'   = { param($c) T $c.P.地址 }
    'EMAIL'      = { param($c) T $c.P.EMAIL }
    '初診日期'   = { param($c) Roc-ToAd $c.P.初診日期 }
    '掛號時間'   = { param($c) Hm $c.O.掛號時間 }
    '完診時間'   = { param($c) Hm $c.O.結束時間 }
    'ICD'        = { param($c) [string]$c.Icd[0] }
    'ICD1'       = { param($c) [string]$c.Icd[1] }
    'ICD2'       = { param($c) [string]$c.Icd[2] }
    'ICD3'       = { param($c) [string]$c.Icd[3] }
    'ICD4'       = { param($c) [string]$c.Icd[4] }
    'ICD5'       = { param($c) [string]$c.Icd[5] }
    '調劑方式'   = { param($c) if ($c.Drugs.Count) { '交付調劑' } else { '' } }
    '給藥日份'   = { param($c) Num $c.O.處方天數 }
    '案件分類'   = { param($c) if ($c.Codes.Count -and @($c.Codes | Where-Object { $_ -ne '92005C' }).Count -eq 0) { '11' } else { '19' } }
    '給付類別'   = { param($c) Num $c.O.給付類別 }
    '異動方式14' = { param($c) T $c.O.異動方式14 }
    '異動日期14' = { param($c) T $c.O.異動日期14 }
    '異動日期'   = { param($c) $x = T $c.O.異動日期14; if ($x.Length -ge 8) { $x.Substring(0, 8) } else { '' } }
    'O_IKEY'     = { param($c) Num $c.O.IKEY }
    '產生日期'   = { param($c) T $c.O.就診日期 }
    '身份'       = { param($c) '健保' }
    '狀態'       = { param($c) '新增' }
    'X_RAY'      = { param($c) if (@($c.Lines | Where-Object { (T $_.X_RAY) -eq 'T' }).Count) { 'T' } else { 'F' } }    # from Cooper's own lines; a person can also tick it later
    '附件'       = { param($c) if (@($c.Lines | Where-Object { (T $_.附件) -eq 'T' }).Count) { 'T' } else { 'F' } }
}
$notDerived = 35

# ---- compare ----
$numeric11 = @((Get-DbfFieldInfo (Join-Path $e2 'E_rc11.DBF')) | Where-Object { 'NIFBY'.Contains($_.Type) } | ForEach-Object { $_.Name })
$notes = New-Object System.Collections.ArrayList
# Was the chart touched after Cooper generated this record? (then a difference says nothing about the rule)
function Get-EditNote($c) {
    $made = T $c.E.建檔日期; $n = @()
    if ((T $c.O.異動日期14) -gt $made) { $n += '就診後改' }
    if ($c.P -and (T $c.P.異動日期14) -gt $made) { $n += '病患資料後改' }
    if (@($c.Asm | Where-Object { (T $_.異動日期14) -gt $made }).Count) { $n += '處置後改' }
    if ($n.Count) { return ($n -join '+') }; return '產生後沒改過'
}
$agree = @{}; $agreeClean = @{}; $total = 0; $clean = 0
$lineFields = '牙位', '部位', '類別', '單價', '總量', '金額', '名稱', '說明＝名稱'; $drugFields = '次量', '天數', '使用頻率', '給藥途徑', '院內碼'
$lineStat = @{}; $lineN = 0; $drugN = 0; $orderOk = 0; $orderOkClean = 0; $flagX = @{}; $flagA = @{}
$ctxBy = @{}
foreach ($r in $normal) {
    $k = & $vk $r; $o = $opBy[$k]; if (-not $o) { continue }
    $asm = @(@($asmBy[$k]) | Where-Object { $_ } | Sort-Object { [int]$_.診斷順序 })
    $drugs = @(@($drugBy[$k]) | Where-Object { $_ } | Sort-Object { [int]$_.開藥順序 })
    $c = @{ E = $r; O = $o; P = $ptBy[(T $r.病歷編號)]; IC = $icBy[$k]; D = $docBy[(T $o.醫師代號)]; Drugs = $drugs; Asm = $asm
            Lines = @(@($lineBy[(T $r.O_IKEY)]) | Where-Object { $_ })
            Icd = @($asm | ForEach-Object { T $_.國際病碼A1; T $_.國際病碼A2 } | Where-Object { $_ } | Select-Object -Unique) }
    if (-not $c.P) { $c.P = @{} }; if (-not $c.IC) { $c.IC = @{} }; if (-not $c.D) { $c.D = @{} }
    $c.Want = Get-ExpectedLines $c; $c.Codes = @($c.Want | ForEach-Object { $_.Code }); $c.Edit = Get-EditNote $c
    $total++; $isClean = $c.Edit -eq '產生後沒改過'; if ($isClean) { $clean++ }; $ctxBy[$k] = $c
    # Numbers are compared as numbers (blank = 0) only where Cooper's field is numeric; text keeps its leading zeros.
    foreach ($name in $rules.Keys) {
        $exp = [string](& $rules[$name] $c); $act = $r[$name]
        $same = if ($numeric11 -contains $name) { $x = Num $exp; $y = Num $act; if ($x -eq '') { $x = '0' }; if ($y -eq '') { $y = '0' }; $x -eq $y } else { (T $exp) -eq (T $act) }
        if ($same) { $agree[$name] = 1 + [int]$agree[$name]; if ($isClean) { $agreeClean[$name] = 1 + [int]$agreeClean[$name] } } elseif ($Diag) { [void]$notes.Add("主檔 $name｜算出來[$(Get-Shape $exp)] Cooper[$(Get-Shape $act)]｜$($c.Edit)") }
    }
    # treatment lines
    $got = $c.Lines
    foreach ($L in $got) { $cd = T $L.代號; if (-not $flagX.ContainsKey($cd)) { $flagX[$cd] = @{}; $flagA[$cd] = @{} }; $flagX[$cd][(T $L.X_RAY)] = 1; $flagA[$cd][(T $L.附件)] = 1 }
    if ((@($got | ForEach-Object { T $_.代號 }) -join ',') -ne ($c.Codes -join ',')) { if ($Diag) { [void]$notes.Add("明細代號｜算出來[$($c.Codes -join ',')] Cooper[$(@($got | ForEach-Object { T $_.代號 }) -join ',')]｜$($c.Edit)") }; continue }
    $orderOk++; if ($isClean) { $orderOkClean++ }
    for ($i = 0; $i -lt $got.Count; $i++) {
        $L = $got[$i]; $W = $c.Want[$i]; $lineN++
        $tests = [ordered]@{ '牙位' = ((T $L.牙位) -eq $W.Tooth); '部位' = ((T $L.部位) -eq $W.Part); '類別' = ((T $L.類別) -eq $W.Kind); '單價' = ([int][double](Num $L.單價) -eq [int]$W.Price); '總量' = ([double](Num $L.總量) -eq [double]$W.Qty); '金額' = ([int][double](Num $L.金額) -eq [int]$W.Amount); '名稱' = ((T $L.名稱) -eq [string]$W.Name); '說明＝名稱' = ((T $L.說明) -eq (T $L.名稱)) }
        if ($W.Kind -eq '4') { $drugN++; $tests['次量'] = ((Num $L.次量) -eq $W.Dose); $tests['天數'] = ((Num $L.天數) -eq $W.Days); $tests['使用頻率'] = ((T $L.使用頻率) -eq $W.Freq); $tests['給藥途徑'] = ((T $L.給藥途徑) -eq $W.Route); $tests['院內碼'] = ((T $L.院內碼) -eq [string]$W.InCode) }
        foreach ($t in $tests.Keys) { if ($tests[$t]) { $lineStat[$t] = 1 + [int]$lineStat[$t] } elseif ($Diag) { [void]$notes.Add("明細 $t｜$($W.Code)（類別$($W.Kind)）｜$(if ($t -in '名稱', '說明＝名稱', '院內碼') { "算出來[$(Get-Shape ([string]$W.Name))] Cooper名稱[$(Get-Shape $L.名稱)] 說明[$(Get-Shape $L.說明)]" } else { "算出來[$(@{ '牙位' = $W.Tooth; '部位' = $W.Part; '單價' = $W.Price; '總量' = $W.Qty; '金額' = $W.Amount; '次量' = $W.Dose; '天數' = $W.Days; '使用頻率' = $W.Freq; '給藥途徑' = $W.Route; '類別' = $W.Kind }[$t])] Cooper[$(T $L[$(if ($t -eq '說明＝名稱') { '說明' } else { $t })])]" })｜$($c.Edit)") } }
    }
}
"其中 $clean 筆產生之後病歷沒有再改過（下面括號裡是只看這些的結果）"
"`n=== 主檔（E_rc11）：$total 筆，每個欄位照規則算出來的值跟 Cooper 相同的筆數 ==="
$bad = @($rules.Keys | Where-Object { [int]$agree[$_] -ne $total })
"完全相同的欄位：$($rules.Count - $bad.Count) 個（共比 $($rules.Count) 個）"
if ($bad.Count) { "有不同的欄位："; foreach ($b in $bad) { '  {0,-12} {1}/{2}   （沒改過的 {3}/{4}）' -f $b, [int]$agree[$b], $total, [int]$agreeClean[$b], $clean } }
"沒有納入比對（產生當下的時間和電腦、固定設定值、之後才填的上傳／簽章狀態）：$notDerived 個"

"`n=== 治療明細（E_rc12）==="
"代號和順序相同：$orderOk/$total 次就診（沒改過的 $orderOkClean/$clean）；其中逐列比對 $lineN 列（藥品 $drugN 列）："
foreach ($n in $lineFields) { '  {0,-10} {1}/{2}' -f $n, [int]$lineStat[$n], $lineN }
foreach ($n in $drugFields) { '  {0,-10} {1}/{2}（藥品）' -f $n, [int]$lineStat[$n], $drugN }
$mixX = @($flagX.Keys | Where-Object { $flagX[$_].Count -gt 1 }); $mixA = @($flagA.Keys | Where-Object { $flagA[$_].Count -gt 1 })
"X_RAY／附件 旗標（來源還不知道）：出現過的 $($flagX.Count) 個代號裡，X_RAY 永遠同一個值的 $($flagX.Count - $mixX.Count) 個、附件 永遠同一個值的 $($flagA.Count - $mixA.Count) 個"
if ($Diag) { "  X_RAY 是 T 的代號：" + ((@($flagX.Keys | Where-Object { $flagX[$_].ContainsKey('T') }) | Sort-Object) -join ' '); "  附件 是 T 的代號：" + ((@($flagA.Keys | Where-Object { $flagA[$_].ContainsKey('T') }) | Sort-Object) -join ' '); "  X_RAY 有時 T 有時 F：" + (($mixX | Sort-Object) -join ' ') }

if (-not $NoText) {
    $where = if ($From) { "就醫日期 >= '$From' AND 就醫日期 <= '$To'" } else { "INLIST(就醫日期, $(($Dates | ForEach-Object { "'$_'" }) -join ', '))" }
    $eText = Read-Vfp $e2 "SELECT 病歷編號, 就診次數, 主訴, 醫囑暨總結 FROM E_rc11 WHERE $where"
    $minAd = Roc-ToAd $(if ($From) { $From } else { ($Dates | Sort-Object)[0] })
    $aText = Read-Vfp $root "SELECT 病歷編號, 就診次數, 診斷順序, 處置病歷, 處置病歷S, 處置病歷O, 處置病歷A, 處置病歷P, 處置病歷R FROM op_opasm WHERE 異動日期14 >= '$minAd' OR 建檔日期14 >= '$minAd'"
    $tBy = @{}; foreach ($a in $aText.Rows) { $tBy["$(T $a.病歷編號)|$([int]$a.就診次數)|$([int]$a.診斷順序)"] = $a }
    $strip = { param($s) ([string]$s) -replace '\s', '' }
    # One labelled block of 主訴: further lines of the text are indented 16 spaces.
    $block = { param($tag, $text) $lines = @(([string]$text).TrimEnd() -split "\r?\n"); (' ' * 10) + $tag + ': ' + ($lines -join ("`r`n" + (' ' * 16))) }
    $ccExact = 0; $ccLoose = 0; $n = 0; $ccExactClean = 0; $ccLooseClean = 0; $nClean = 0
    $tailFields = '處置病歷', '處置病歷P', '處置病歷R'; $nameKinds = '支付標準表中文', '院內處置中文', '院內處置英文'; $sumHit = @{}; $sumHitClean = @{}
    foreach ($r in $eText.Rows) {
        $k = "$(T $r.病歷編號)|$([int]$r.就診次數)"; $c = $ctxBy[$k]; if (-not $c) { continue }
        $n++; $isClean = $c.Edit -eq '產生後沒改過'; if ($isClean) { $nClean++ }
        $parts = New-Object System.Collections.ArrayList
        foreach ($a in $c.Asm) { $m = $tBy["$k|$([int]$a.診斷順序)"]; if (-not $m) { continue }; if (([string]$m.處置病歷S).Trim()) { [void]$parts.Add((& $block 'C.C.' $m.處置病歷S)) }; if (([string]$m.處置病歷O).Trim()) { [void]$parts.Add((& $block 'C.F.' $m.處置病歷O)) } }
        $exp = if ($parts.Count) { $parts -join "`r`n" } else { 'C.C' }
        $act = ([string]$r.主訴)
        $ex = $act.TrimEnd() -eq $exp.TrimEnd(); $lo = (& $strip $act) -eq (& $strip $exp)
        if ($ex) { $ccExact++; if ($isClean) { $ccExactClean++ } }; if ($lo) { $ccLoose++; if ($isClean) { $ccLooseClean++ } }
        if ($Diag -and -not $lo) { [void]$notes.Add("主訴內容不同｜長度差[$((& $strip $act).Length - (& $strip $exp).Length)]｜$($c.Edit)") } elseif ($Diag -and -not $ex) { [void]$notes.Add("主訴只有空白不同｜$($c.Edit)") }
        # 醫囑暨總結, without white space, under each guess of where the name and the text under Ｔｘ come from.
        $actSum = & $strip $r.醫囑暨總結
        foreach ($tf in $tailFields) { foreach ($nk in $nameKinds) {
            $s = ''
            foreach ($w in @($c.Want | Where-Object { $_.Kind -ne '4' })) {
                $a = $w.A; $m = $tBy["$k|$([int]$a.診斷順序)"]; $item = $itemBy[(T $a.處置代號)]
                $name = switch ($nk) { '支付標準表中文' { [string]$w.Name } '院內處置中文' { if ($item) { T $item.中文說明 } } '院內處置英文' { if ($item) { T $item.英文說明 } } }
                $part = if (T $a.部位) { "($(T $a.部位))" } else { '' }
                if ($w.Kind -ne '0') { $icd = T $a.國際病碼A1; $dn = $icdName[$icd]; $s += 'Ｄｘ:' + ((Convert-Tooth $a.位置代號) -join '') + $part + $(if ($dn) { T $dn.中文名稱10 }) + "($icd)" + $(if ($m) { & $strip $m.處置病歷A }) }
                $s += 'Ｔｘ:' + (& $strip $name) + $part + "($($w.Code))" + $(if ($m) { & $strip $m.$tf })
            }
            if ($s -eq $actSum) { $sumHit["$nk＋$tf"] = 1 + [int]$sumHit["$nk＋$tf"]; if ($isClean) { $sumHitClean["$nk＋$tf"] = 1 + [int]$sumHitClean["$nk＋$tf"] } }
        } }
    }
    "`n=== 文字（$n 筆，沒改過的 $nClean 筆）==="
    "主訴：連空白換行都相同 $ccExact/$n（沒改過的 $ccExactClean/$nClean）；不計空白換行相同 $ccLoose/$n（沒改過的 $ccLooseClean/$nClean）"
    "醫囑暨總結（不計空白換行）在各種猜測下相同的筆數："
    foreach ($key in ($sumHit.Keys | Sort-Object { $sumHit[$_] } -Descending)) { '  {0,-26} {1}/{2}（沒改過的 {3}/{4}）' -f $key, $sumHit[$key], $n, [int]$sumHitClean[$key], $nClean }
    if (-not $sumHit.Count) { '  沒有任何一種猜測對得上。' }
}
if ($Diag) { "`n=== 不一樣的那些，是什麼情況（只有格式和代號）==="; $notes | Group-Object | Sort-Object Count -Descending | Select-Object -First 60 | ForEach-Object { "  x$($_.Count)  $($_.Name)" } }
