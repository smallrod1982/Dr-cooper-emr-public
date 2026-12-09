# doc_photo_match.ps1
# Finds the photographed paper record sheets a visit has to be claimed with
# (nhi_rules.ps1 $docTypesByCode: perio consent sheet, periodontal / pocket
# chart, plaque record) among the clinic camera's photos, and works out whose
# they are.
#
# How the clinic works (2026-11-28): staff photograph the sheet with the
# clinic camera and leave it in the camera folder, not renamed. The photo is
# often taken on a different day from the visit it is claimed with -- the
# consent sheet around stage 1 but claimed with stage 3 a month or two later,
# the charts a week or two after the stage-3 visit -- so this looks from
# -LookbackDays before the visit to -LookaheadDays after it.
#
# Whose sheet it is comes from what is written on it, read by the AI
# (photo_identify.ps1, remembered per photo). Handwriting is not reliable, so
# a sheet counts as identified without a person looking only when two
# independent things agree with the patient record:
#   - the ID number on the sheet is a patient's ID number, or
#   - chart number and name both match, or
#   - name and birth date both match.
# Anything less -- name only, one character off, a sheet with nothing
# readable shot in the same burst as an identified one, a sheet nobody can be
# matched to -- is still offered, marked for a person to check.
#
# Read-only: nothing is written to Cooper here.

param(
    [Parameter(Mandatory)][datetime]$StartDate,
    [Parameter(Mandatory)][datetime]$EndDate,
    [int]$LookbackDays = 180,
    [int]$LookaheadDays = 45,
    # Return @{ Matches; Missing } to the caller instead of building and
    # opening a review page (run_attachment_review.ps1 builds one page for
    # everything).
    [switch]$PassThru,
    [string]$PerioFormsPath    # testing: read finished perio sheets from here instead of $Site.PerioFormsPath
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot\nhi_rules.ps1"
. "$PSScriptRoot\site_config.ps1"
Assert-CooperReachable
. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"
. "$PSScriptRoot\nas_photo_scan.ps1"
. "$PSScriptRoot\photo_identify.ps1"
. "$PSScriptRoot\build_review_tool.ps1"
. "$PSScriptRoot\perio_data.ps1"
if ($PerioFormsPath) { $script:Site.PerioFormsPath = $PerioFormsPath }

function Get-DocKey($pid_, $visitNo) { "$(([string]$pid_).Trim())|$([int]$visitNo)" }
function ConvertTo-RocDate([string]$roc) {
    $roc = $roc.Trim()
    return [datetime]::ParseExact(('{0:D4}{1}' -f ([int]$roc.Substring(0, 3) + 1911), $roc.Substring(3, 4)), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
}
function Format-PersonName([string]$n) { return ($n -replace '\s', '') }
# Same length and at most one character different.
function Test-NameNear([string]$a, [string]$b) {
    if (-not $a -or -not $b -or $a.Length -ne $b.Length -or $a.Length -lt 2) { return $false }
    $diff = 0
    for ($i = 0; $i -lt $a.Length; $i++) { if ($a[$i] -ne $b[$i]) { $diff++ } }
    return ($diff -le 1)
}

$empty = [pscustomobject]@{ Matches = @(); Missing = @() }
$rocStart = ConvertTo-RocDateString $StartDate
$rocEnd = ConvertTo-RocDateString $EndDate

# ---- 1. visits in the range that need record sheets and are still short ----
$visitRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期'), '就診日期', $rocStart, $rocEnd, $null, $null)
$visitKeys = [System.Collections.Generic.HashSet[string]]::new()
$dateByKey = @{}
foreach ($r in $visitRows) { $k = Get-DocKey $r[0] $r[1]; [void]$visitKeys.Add($k); $dateByKey[$k] = $r[2].Trim() }
# Perio sheets finished on the form page lately: their stage-2/3 visits are
# looked at too, even outside the dates asked for -- the stage-3 chart is often
# finished a week or two after the 91023C visit. Never today's visits.
if ($script:Site.PerioFormsFallback) { Write-Warning "連不到共用的牙周填表資料夾，這次找不到醫師在填表頁面送出的牙周表單（只會找相機資料夾的照片）。" }
$finishedPids = @(Get-PerioRecentlyFinished -Days 60)
if ($finishedPids.Count -gt 0) {
    $todayRoc = ConvertTo-RocDateString (Get-Date)
    $extra = 0
    foreach ($c in @(Get-PerioCourses -SinceDays 400 | Where-Object { $_.Pid -in $finishedPids })) {
        foreach ($v in $c.Visits) {
            $k = Get-DocKey $v.Pid $v.VisitNo
            if ($visitKeys.Contains($k) -or $v.RocDate -ge $todayRoc -or -not ($v.Codes -contains '91022C' -or $v.Codes -contains '91023C')) { continue }
            [void]$visitKeys.Add($k); $dateByKey[$k] = $v.RocDate; $extra++
        }
    }
    if ($extra -gt 0) { Write-Host "另外檢查 $extra 筆不在這段日期、但牙周表單最近才送出的就診" }
}
$codesByKey = @{}
if ($visitKeys.Count -gt 0) {
    foreach ($o in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $visitKeys)) {
        $k = Get-DocKey $o[0] $o[1]
        if (-not $codesByKey.ContainsKey($k)) { $codesByKey[$k] = New-Object System.Collections.ArrayList }
        [void]$codesByKey[$k].Add($o[2].Trim())
    }
}
$docKeys = [System.Collections.Generic.HashSet[string]]::new()
foreach ($k in $codesByKey.Keys) { if (@(Get-RequiredDocTypes -Codes @($codesByKey[$k])).Count -gt 0) { [void]$docKeys.Add($k) } }
Write-Host "需要記錄表的就診：$($docKeys.Count) 筆"
if ($docKeys.Count -eq 0) { if ($PassThru) { return $empty }; Write-Host '沒有需要處理的項目。'; return }

$attachCount = @{}
foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $docKeys)) { $k = Get-DocKey $r[0] $r[1]; $attachCount[$k] = 1 + [int]$attachCount[$k] }
$todoKeys = @($docKeys | Where-Object { [int]$attachCount[$_] -lt (Get-RequiredEvidence -Codes @($codesByKey[$_])).Total } | Sort-Object { $dateByKey[$_] }, { $_ })
Write-Host "其中附件還不齊的：$($todoKeys.Count) 筆"
if ($todoKeys.Count -eq 0) { if ($PassThru) { return $empty }; Write-Host '沒有需要處理的項目。'; return }

# ---- 2. every patient, so a sheet that plainly belongs to someone else is not offered around ----
$patients = New-Object System.Collections.ArrayList
$byId = @{}; $byChart = @{}; $byName = @{}; $byPid = @{}
# Ten characters: a national ID (letter + 9 digits) or the older resident
# certificate number (2 letters + 8 digits) -- about 1,100 of the clinic's
# 20,000 patient records carry the second form.
$idPattern = '^[A-Z][A-Z0-9][0-9]{8}$'
foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '出生日期', '身份證號'), $null, $null, $null, $null, $null)) {
    $p = [pscustomobject]@{ Pid = $r[0].Trim(); Name = (Format-PersonName $r[1]); Birth = $r[2].Trim(); IdNo = $r[3].Trim().ToUpper() }
    if (-not $p.Pid) { continue }
    [void]$patients.Add($p)
    $byPid[$p.Pid] = $p
    if ($p.IdNo -match $idPattern) { $byId[$p.IdNo] = $p }
    $chart = 0L; if ([long]::TryParse($p.Pid, [ref]$chart) -and $chart -gt 0) { $byChart[$chart] = $p }
    if ($p.Name) { if (-not $byName.ContainsKey($p.Name)) { $byName[$p.Name] = New-Object System.Collections.ArrayList }; [void]$byName[$p.Name].Add($p) }
}
$todoPatients = @($todoKeys | ForEach-Object { $byPid[($_ -split '\|')[0]] } | Where-Object { $_ } | Sort-Object Pid -Unique)

# ---- 3. camera photos in the window, and which of them are record sheets ----
$visitDates = @($todoKeys | ForEach-Object { ConvertTo-RocDate $dateByKey[$_] })
$from = ($visitDates | Sort-Object | Select-Object -First 1).AddDays(-$LookbackDays)
$to = ($visitDates | Sort-Object | Select-Object -Last 1).AddDays($LookaheadDays)
if ($to -gt (Get-Date).Date) { $to = (Get-Date).Date }
$photos = @(Get-CameraPhotosInRange -From $from -To $to)
Write-Host ("相機資料夾 {0} ~ {1}：{2} 張照片，逐張看是不是記錄表（看過的不會再送 AI）..." -f $from.ToString('yyyy/MM/dd'), $to.ToString('yyyy/MM/dd'), $photos.Count)

# Say up front how many have never been read: those are the ones that cost a
# call and a few seconds each (first run over a long span only).
if ($null -eq $script:PhotoCache) { $null = Get-PhotoCacheCount }
$unread = @($photos | Where-Object { -not $script:PhotoCache.ContainsKey(('{0}|{1}|{2}' -f $_.FullName.ToLower(), $_.Length, $_.LastWriteTimeUtc.Ticks)) }).Count
$docNoAi = -not (Test-VisionReady)
if ($unread -gt 0 -and $docNoAi) { Write-Host ("其中 {0} 張還沒辨識過；沒有 AI 的 API key，這些照片認不出是不是記錄表，缺的表請在審核頁面用「自己選檔案」補。" -f $unread) -ForegroundColor Yellow }
elseif ($unread -gt 0) { Write-Host ("其中 {0} 張還沒辨識過，這次會送去 AI（每張約 5 秒，大約 {1} 分鐘；之後不會再送）。" -f $unread, [Math]::Max(1, [int][Math]::Ceiling($unread * 5.5 / 60))) -ForegroundColor Yellow }

$formTypes = @($docTypeLabel.Keys)
$docs = New-Object System.Collections.ArrayList
$groupId = 0; $lastTime = $null; $n = 0
foreach ($f in $photos) {
    $n++
    if ($n % 25 -eq 0) { Write-Host "  $n / $($photos.Count)" }
    if ($env:DRCOOPER_PROGRESS -and ($n % 3 -eq 0 -or $n -eq 1)) { Write-Host "##progress 3 $n $($photos.Count) 第 $n／$($photos.Count) 張照片" }    # the launcher's progress bar
    $t = ConvertFrom-CameraFileName $f.Name
    if (-not $t) { continue }
    if (-not $lastTime -or ($t - $lastTime).TotalSeconds -gt 120) { $groupId++ }    # same burst = shot within two minutes of the previous one
    $lastTime = $t
    $idn = Get-PhotoPatientIdentityCached -ImagePath $f.FullName
    if ($idn.DocType -notin $formTypes) { continue }
    # Read before the prompt asked for what is written on a form: once more.
    if ($idn.FromCache -and $idn.PromptVersion -lt 2) { $idn = Get-PhotoPatientIdentityCached -ImagePath $f.FullName -Fresh; if ($idn.DocType -notin $formTypes) { continue } }
    $chart = 0L; [void][long]::TryParse(([string]$idn.ChartNo), [ref]$chart)
    $birth = ([string]$idn.BirthDate) -replace '\D', ''; if ($birth) { $birth = $birth.PadLeft(7, '0') }
    [void]$docs.Add([pscustomobject]@{
        Path = $f.FullName; Time = $t; Group = $groupId; Type = $idn.DocType
        Name = (Format-PersonName ([string]$idn.Name)); IdNo = (([string]$idn.IdNumber) -replace '[^A-Za-z0-9]', '').ToUpper(); Birth = $birth; Chart = $chart
        Note = $idn.Note; OwnerPid = $null; Strength = ''; Reason = ''
    })
}
Write-Host ("記錄表照片：{0} 張（{1}）" -f $docs.Count, ((($docs | Group-Object Type | ForEach-Object { "$($docTypeLabel[$_.Name]) $($_.Count)" }) -join '、')))
Write-Host ("AI 辨識：這次實際送出 {0} 張，沿用之前的辨識紀錄 {1} 張" -f $script:PhotoAiCalls, $script:PhotoCacheHits)

# ---- 4. whose is each sheet ----
# Strength: verified = two independent things agree; likely / weak = a person must check.
foreach ($d in $docs) {
    $shownName = $(if ($d.Name) { $d.Name } else { '（讀不到）' })
    if ($d.IdNo -match $idPattern -and $byId.ContainsKey($d.IdNo)) {
        $p = $byId[$d.IdNo]
        $d.OwnerPid = $p.Pid; $d.Strength = 'verified'
        $d.Reason = $(if ($d.Name -eq $p.Name) { '表單上的身分證字號、姓名都跟病歷相符' } else { "表單上的身分證字號跟病歷相符（姓名讀到：$shownName）" })
    } elseif ($d.Chart -gt 0 -and $byChart.ContainsKey($d.Chart)) {
        $p = $byChart[$d.Chart]
        if ($d.Name -and $d.Name -eq $p.Name) { $d.OwnerPid = $p.Pid; $d.Strength = 'verified'; $d.Reason = '表單上的病歷號碼、姓名都跟病歷相符' }
        elseif (Test-NameNear $d.Name $p.Name) { $d.OwnerPid = $p.Pid; $d.Strength = 'likely'; $d.Reason = "病歷號碼相符，但姓名差一個字（讀到：$shownName），請人工核對" }
        else { $d.OwnerPid = $p.Pid; $d.Strength = 'weak'; $d.Reason = "只有病歷號碼相符，姓名對不上（讀到：$shownName），可能是號碼讀錯，請人工核對" }
    } elseif ($d.Name -and $byName.ContainsKey($d.Name)) {
        $same = @($byName[$d.Name])
        $birthHit = @($same | Where-Object { $d.Birth -and $_.Birth -eq $d.Birth })
        if ($birthHit.Count -eq 1) { $d.OwnerPid = $birthHit[0].Pid; $d.Strength = 'verified'; $d.Reason = '表單上的姓名、生日都跟病歷相符' }
        else {
            # Namesakes: prefer the one who actually has a visit waiting for a sheet.
            $waiting = @($same | Where-Object { $_.Pid -in $todoPatients.Pid })
            $p = $(if ($waiting.Count -ge 1) { $waiting[0] } else { $same[0] })
            $d.OwnerPid = $p.Pid
            if ($same.Count -eq 1) { $d.Strength = 'likely'; $d.Reason = '只有手寫姓名跟病歷相符，沒有身分證字號或生日可以再核對，請人工核對' }
            else { $d.Strength = 'weak'; $d.Reason = "手寫姓名相符，但診所有 $($same.Count) 位同名病患，請人工核對是不是這一位" }
        }
    } else {
        $near = @($todoPatients | Where-Object { Test-NameNear $d.Name $_.Name })
        if ($near.Count -eq 1) { $d.OwnerPid = $near[0].Pid; $d.Strength = 'weak'; $d.Reason = "姓名只差一個字（讀到：$shownName），可能是手寫字辨識錯誤，請人工核對" }
    }
}
# A sheet with nothing usable on it, shot in the same burst as sheets that all
# point at one patient, is probably that patient's next page.
foreach ($d in @($docs | Where-Object { -not $_.OwnerPid })) {
    $owners = @($docs | Where-Object { $_.Group -eq $d.Group -and $_.OwnerPid -and $_.Strength -in @('verified', 'likely') } | ForEach-Object { $_.OwnerPid } | Select-Object -Unique)
    if ($owners.Count -ne 1) { continue }
    $p = $byPid[$owners[0]]
    if ($d.Name -and -not (Test-NameNear $d.Name $p.Name)) { continue }    # it does carry a name, and a different one
    $d.OwnerPid = $p.Pid; $d.Strength = 'weak'; $d.Reason = '這張本身讀不到可核對的資料，是跟這位病患的其他表單連續拍的，請人工核對'
}

# ---- 5. per visit, per sheet it needs ----
$abbr = @{ perio_consent = 'consent'; perio_chart = 'chart'; plaque_record = 'plaque' }
$found = New-Object System.Collections.ArrayList    # not $matches: that is PowerShell's own -match result variable
$missing = New-Object System.Collections.ArrayList
foreach ($k in $todoKeys) {
    $pid_, $visitNo = $k -split '\|'
    $p = $byPid[$pid_]
    $name = $(if ($p) { $p.Name } else { $pid_ })
    $rocDate = $dateByKey[$k]
    $visitDay = ConvertTo-RocDate $rocDate
    $display = $visitDay.ToString('yyyy/MM/dd')
    $codes = @($codesByKey[$k])
    $winFrom = $visitDay.AddDays(-$LookbackDays); $winTo = $visitDay.AddDays($LookaheadDays + 1)
    # Sheets the dentist finished on the perio form page (perio_server.ps1)
    # are typed, not handwritten: whose they are is certain.
    $eform = $null
    if (@($codes | Where-Object { $_ -in $PerioCodes }).Count -gt 0) { try { $eform = Get-PerioFinishedSheets $pid_ $rocDate } catch { Write-Warning "讀不到牙周填表資料：$($_.Exception.Message)" } }
    # 91018C (2026-12-09, the clinic): the sheets of the patient's course serve again while the
    # record on them is within a year before this visit (perio_data.ps1 Get-PerioReusableSheets).
    $reusable = @{}
    if ($codes -contains $PerioMaintenanceCode) { try { $reusable = Get-PerioReusableSheets $pid_ $rocDate } catch { Write-Warning "讀不到牙周填表資料：$($_.Exception.Message)" } }
    foreach ($type in (Get-RequiredDocTypes -Codes $codes)) {
        $code = @($codes | Where-Object { $docTypesByCode.ContainsKey($_) -and $docTypesByCode[$_] -contains $type } | Select-Object -First 1)[0]
        $label = $docTypeLabel[$type]
        $baseId = '{0}_{1}_{2:D3}_d{3}' -f $pid_, $rocDate, [int]$visitNo, $abbr[$type]
        if ($eform -and $eform[$type]) {
            $sm = $eform.Summary
            $done = ([datetime]$eform.Info.finishedAt).ToString('yyyy/MM/dd HH:mm')
            # Stage 3 claims the chart after treatment: say so when the post-treatment part is empty.
            $gap = ''
            if ($eform.Stale) { $gap = "送出之後又改過（$(([datetime]$eform.Info.savedAt).ToString('yyyy/MM/dd HH:mm'))），這張圖是舊的；請醫師重新鎖定後，在牙周填表的病患清單再按一次「批次送出給助理審核」，然後重新找片" }
            elseif ($codes -contains '91023C') {
                # The post-op chart has its own tooth list since 2026-12-09 (a tooth extracted during
                # treatment), so its own count of sites; a record saved before that has only .sites.
                $postSites = $(if ($null -ne $sm.postSites) { [int]$sm.postSites } else { [int]$sm.sites })
                if ($type -eq 'perio_chart' -and [int]$sm.postFilled -lt $postSites) { $gap = "術後囊袋只填了 $([int]$sm.postFilled)/$postSites 個部位" }
                if ($type -eq 'plaque_record' -and [int]$sm.plaqueDone -lt 2) { $gap = "牙菌斑只記了 $([int]$sm.plaqueDone) 次（第三階段要術前、術後各一次）" }
            }
            [void]$found.Add([pscustomobject]@{
                Id = "${baseId}1"; Name = $name; VisitDate = $display; Code = $code; DocType = $type
                Via = "牙周填表頁面產生的「$label」（$done 送出）" + $(if ($gap) { "：$gap，請確認" } else { '' })
                Confidence = $(if ($gap) { 'mid' } else { 'high' })
                Source = $eform[$type]; PhotoPath = $eform[$type]
                Status = $(if ($type -eq 'plaque_record') { 'Plaque Score：' + ((@($sm.plaque) | Where-Object { [int]$_.recorded -gt 0 } | ForEach-Object { "$($_.score)%" }) -join ' → ') }
                           elseif ($sm -and $null -ne $sm.rate) { "改善率 $($sm.rate)%（$($sm.improved)／$($sm.deep) 顆）" } else { '' })
                IdentityVerified = (-not $gap)
            })
            continue
        }
        $inWindow = @($docs | Where-Object { $_.Type -eq $type -and $_.Time -ge $winFrom -and $_.Time -lt $winTo })
        $own = @($inWindow | Where-Object { $_.OwnerPid -eq $pid_ } | Sort-Object { [Math]::Abs(($_.Time - $visitDay).TotalDays) })
        # 91018C: the course's sheet from the form page, unless it is more than a year old or the
        # patient has a sheet photographed after it (a newer record: that one is offered as usual).
        $reuse = $reusable[$type]    # empty unless the visit has 91018C
        $reuseNote = ''
        # Nothing on the form page at all and no photo either: the dentist can make the chart there.
        $fillHint = $(if (-not $reuse -and $type -eq 'perio_chart' -and $codes -contains $PerioMaintenanceCode) { '這位病患在牙周填表頁面沒有一年內的囊袋紀錄表：也可以請醫師在牙周填表頁面填一張 91018C 的囊袋紀錄表（病患清單上標著「91018C 需要囊袋紀錄表」），送出後再重新找片。' } else { '' })
        if ($reuse) {
            $recDay = $reuse.Date.ToString('yyyy/MM/dd')
            # The pocket chart goes without the improvement rate (the clinic, 2026-12-09): a 91018C
            # chart never had one, a course's chart is offered as a copy with that line painted over.
            $sheetPath = $reuse.Path; $noRate = ''
            if ($type -eq 'perio_chart' -and -not $reuse.TooOld) {
                try { $sheetPath = Get-PerioChartFor91018 $reuse } catch { $sheetPath = $null; $noRate = "牙周填表頁面有紀錄日期 $recDay 的「$label」，但做不出去掉改善率的版本（$($_.Exception.Message)），沒有採用。" }
            }
            if ($reuse.TooOld) { $reuseNote = "牙周填表頁面有這位病患的「$label」，但紀錄日期 $recDay 距離這次就診超過一年，沒有採用。" + $(if ($type -eq 'perio_chart') { '請醫師在牙周填表頁面填一張 91018C 的囊袋紀錄表（病患清單上標著「91018C 需要囊袋紀錄表」）。' } else { '' }) }
            elseif (-not $sheetPath) { $reuseNote = $noRate }
            elseif (@($own | Where-Object { $_.Time.Date -gt $reuse.Date }).Count -gt 0) { $reuseNote = "牙周填表頁面另有紀錄日期 $recDay 的「$label」，比拍照的這張舊，沒有採用。" }
            else {
                $sm = $reuse.Summary
                $done = ([datetime]$reuse.Info.finishedAt).ToString('yyyy/MM/dd HH:mm')
                $gap = $(if ($reuse.Stale) { "送出之後又改過（$(([datetime]$reuse.Info.savedAt).ToString('yyyy/MM/dd HH:mm'))），這張圖是舊的；請醫師重新鎖定後，在牙周填表的病患清單再按一次「批次送出給助理審核」，然後重新找片" } else { '' })
                [void]$found.Add([pscustomobject]@{
                    Id = "${baseId}1"; Name = $name; VisitDate = $display; Code = $code; DocType = $type
                    Via = "牙周填表頁面產生的「$label」（紀錄日期 $recDay，在這次就診前一年內；$done 送出" + $(if ($type -eq 'perio_chart') { $(if ($reuse.IsMaint) { '；91018C 的囊袋紀錄表' } else { '；統合治療的表，已去掉改善率' }) } else { '' }) + '）' + $(if ($gap) { "：$gap，請確認" } else { '' })
                    Confidence = $(if ($gap) { 'mid' } else { 'high' })
                    Source = $sheetPath; PhotoPath = $sheetPath
                    Status = $(if ($type -eq 'plaque_record') { 'Plaque Score：' + ((@($sm.plaque) | Where-Object { [int]$_.recorded -gt 0 } | ForEach-Object { "$($_.score)%" }) -join ' → ') } else { '' })
                    IdentityVerified = (-not $gap)
                })
                continue
            }
        }
        if ($own.Count -gt 0) {
            $i = 0
            foreach ($d in ($own | Select-Object -First 3)) {
                $i++
                $several = $(if ($own.Count -gt 1) { "　這位病患在這段期間有 $($own.Count) 張「$label」，請選正確的一張。" } else { '' })
                [void]$found.Add([pscustomobject]@{
                    Id = "$baseId$i"; Name = $name; VisitDate = $display; Code = $code; DocType = $type
                    Via = "$label（$($d.Time.ToString('yyyy/MM/dd')) 拍）：$($d.Reason)"
                    Confidence = @{ verified = 'high'; likely = 'mid'; weak = 'low' }[$d.Strength]
                    Source = $d.Path; PhotoPath = $d.Path
                    Status = "辨識備註：$($d.Note)$several" + $(if ($reuseNote) { "　$reuseNote" } else { '' })
                    IdentityVerified = [bool]($d.Strength -eq 'verified' -and $own.Count -eq 1)
                })
            }
            continue
        }
        # Nobody's for certain: sheets of this type that could not be tied to any patient.
        $orphans = @($inWindow | Where-Object { -not $_.OwnerPid } | Sort-Object { [Math]::Abs(($_.Time - $visitDay).TotalDays) } | Select-Object -First 3)
        if ($orphans.Count -eq 0) {
            $shownTo = $winTo.AddDays(-1); if ($shownTo -gt $to) { $shownTo = $to }
            [void]$missing.Add([pscustomobject]@{ Id = $baseId; Name = $name; VisitDate = $display; Code = $code; Note = $(if ($docNoAi) { "沒有 AI 辨識，認不出相機資料夾裡哪張是「$label」（$($winFrom.ToString('yyyy/MM/dd')) ~ $($shownTo.ToString('yyyy/MM/dd'))）：請用「自己選檔案」選表單照片；牙周病檢查紀錄表、牙菌斑控制紀錄表也可以改用牙周填表頁面產生。" } else { "找不到「$label」的照片（相機資料夾 $($winFrom.ToString('yyyy/MM/dd')) ~ $($shownTo.ToString('yyyy/MM/dd'))）。請確認表單拍了沒有、照片有沒有留在相機資料夾。" }) + $reuseNote + $fillHint })
            continue
        }
        $i = 0
        foreach ($d in $orphans) {
            $i++
            [void]$found.Add([pscustomobject]@{
                Id = "${baseId}_g$i"; Name = $name; VisitDate = $display; Code = $code; DocType = $type
                Via = "$label（$($d.Time.ToString('yyyy/MM/dd')) 拍）：認不出是誰的，請人工核對（姓名讀到：$(if ($d.Name) { $d.Name } else { '讀不到' })）"
                Confidence = 'low'; Source = $d.Path; PhotoPath = $d.Path
                Status = "辨識備註：$($d.Note)"
                IdentityVerified = $false
            })
        }
    }
}

Write-Host ("記錄表配對/候選：{0} 項（其中兩項資料相符、不用人看的 {1} 項）；找不到照片：{2} 項" -f $found.Count, @($found | Where-Object { $_.IdentityVerified }).Count, $missing.Count)
if ($PassThru) { return [pscustomobject]@{ Matches = $found.ToArray(); Missing = $missing.ToArray() } }
New-ReviewToolHtml -Matches $found.ToArray() -Missing $missing.ToArray() -Check @()
