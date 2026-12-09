# perio_data.ps1
# The data side of the perio form page (perio_server.ps1 + perio_form.html):
# which patients are in a 牙周病統合治療 course, and where each course's chart
# is kept.
#
# A course is one patient's 91021C -> 91022C -> 91023C. Cooper has no course
# id, so visits are grouped here: a new course starts at each 91021C, or when
# the gap since the previous perio visit is longer than $PerioCourseGapDays.
# A course is named after its first visit: "<chart no>_<ROC date>".
#
# Stored per course under $Site.PerioFormsPath (the NAS by default):
#   <chart no>\<course>.json               what the dentist typed (perio_form.html's state)
#   <chart no>\<course>_perio_chart.jpg    the finished 牙周病檢查紀錄表
#   <chart no>\<course>_plaque_record.jpg  the finished 牙菌斑控制紀錄表
# The JSON keeps no name or ID number (those are read from Cooper each time);
# the two sheet images do, because the official sheets carry them.
# The JSON also says when the sheets were last made (finishedAt) and what the
# chart said then (finishedSummary); a save after that means the images are
# out of date until the chart is sent again (「批次送出給助理審核」 on the patient list).
#
# Read-only towards Cooper. Dot-source after site_config.ps1, dbflib.ps1 and fastdbf.ps1.

$PerioCodes = @('91021C', '91022C', '91023C')
$PerioCourseGapDays = 180

function ConvertFrom-PerioRocDate([string]$roc) {
    $roc = $roc.Trim()
    if ($roc -notmatch '^\d{7}$') { return $null }
    return [datetime]::ParseExact(('{0:D4}{1}' -f ([int]$roc.Substring(0, 3) + 1911), $roc.Substring(3, 4)), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
}

# Doctor code -> display name. Cooper keeps extra codes per doctor for other
# rooms/shifts ("王醫師-3"); they are the same person, so the suffix is dropped.
function Get-PerioDoctorNames {
    $names = @{}
    foreach ($r in (Read-Dbf (Join-Path $script:Site.CooperRoot 'DOCTOR.DBF'))) {
        $code = ([string]$r.醫師代號).Trim()
        if ($code) { $names[$code] = (([string]$r.醫師姓名).Trim() -replace '-\d+$', '') }
    }
    return $names
}

# Every course with a perio visit in the last $SinceDays days (today included:
# the chart is often filled in during the visit itself). Visits are read from
# further back ($GroupDays) so a course whose first visit is older than
# $SinceDays keeps the same name (and so its saved chart).
function Get-PerioCourses {
    param([int]$SinceDays = 240, [int]$GroupDays = 450)
    $today = (Get-Date).Date
    $rocFrom = ConvertTo-RocDateString $today.AddDays(-[Math]::Max($SinceDays, $GroupDays))
    $rocTo = ConvertTo-RocDateString $today
    $root = $script:Site.CooperRoot
    $visits = @{}
    $keys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), '就診日期', $rocFrom, $rocTo, $null, $null)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        [void]$keys.Add($k)
        $visits[$k] = [pscustomobject]@{ Pid = $r[0].Trim(); VisitNo = [int]$r[1]; RocDate = $r[2].Trim(); Doctor = $r[3].Trim(); Codes = New-Object System.Collections.ArrayList }
    }
    if ($keys.Count -eq 0) { return @() }
    foreach ($o in [FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $c = $o[2].Trim()
        if ($c -in $PerioCodes) { $v = $visits["$($o[0].Trim())|$([int]$o[1])"]; if ($v -and -not $v.Codes.Contains($c)) { [void]$v.Codes.Add($c) } }
    }
    $perioVisits = @($visits.Values | Where-Object { $_.Codes.Count -gt 0 })
    if ($perioVisits.Count -eq 0) { return @() }

    $pids = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($v in $perioVisits) { [void]$pids.Add($v.Pid) }
    $people = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '性別', '出生日期', '身份證號'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) {
        $people[$r[0].Trim()] = [pscustomobject]@{ Name = ($r[1] -replace '\s', ''); Sex = $r[2].Trim(); Birth = $r[3].Trim(); IdNo = $r[4].Trim().ToUpper() }
    }
    $doctors = Get-PerioDoctorNames

    $courses = New-Object System.Collections.ArrayList
    foreach ($g in ($perioVisits | Group-Object Pid)) {
        $list = @($g.Group | Sort-Object RocDate, VisitNo)
        $cur = $null; $last = $null
        foreach ($v in $list) {
            $d = ConvertFrom-PerioRocDate $v.RocDate
            $startNew = (-not $cur) -or ($v.Codes -contains '91021C' -and @($cur.Visits | Where-Object { $_.Codes -contains '91021C' }).Count -gt 0) -or (($d - $last).TotalDays -gt $PerioCourseGapDays)
            if ($startNew) {
                $p = $people[$v.Pid]
                $age = $null
                $bd = $(if ($p) { ConvertFrom-PerioRocDate $p.Birth } else { $null })
                if ($bd) { $age = $d.Year - $bd.Year; if ($d.DayOfYear -lt $bd.DayOfYear) { $age-- } }
                $cur = [pscustomobject]@{
                    Key = "$($v.Pid)_$($v.RocDate)"; Pid = $v.Pid; StartRoc = $v.RocDate
                    Name = $(if ($p) { $p.Name } else { '' }); Sex = $(if ($p) { $p.Sex } else { '' }); Age = $age; IdNo = $(if ($p) { $p.IdNo } else { '' })
                    DoctorCode = $v.Doctor; Doctor = [string]$doctors[$v.Doctor]
                    Visits = New-Object System.Collections.ArrayList
                }
                [void]$courses.Add($cur)
            }
            [void]$cur.Visits.Add($v)
            $last = $d
        }
    }
    $rocSince = ConvertTo-RocDateString $today.AddDays(-$SinceDays)
    return @($courses | Where-Object { $_.Visits[$_.Visits.Count - 1].RocDate -ge $rocSince })
}

# A course for a patient whose perio code is not in Cooper yet: the chart is
# often begun during the first visit, before the treatment is entered. Named
# after today, which is what the course will be called once 91021C is in.
function New-PerioManualCourse([string]$PatientId) {
    if ($PatientId -notmatch '^\d{9}$') { return $null }
    $set = [System.Collections.Generic.HashSet[string]]::new(); [void]$set.Add($PatientId)
    $r = @([FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '性別', '出生日期', '身份證號', '主治醫師'), $null, $null, $null, [string[]]@('病歷編號'), $set))
    if ($r.Count -eq 0) { return $null }
    $r = $r[0]
    $today = (Get-Date).Date
    $age = $null; $bd = ConvertFrom-PerioRocDate $r[3]
    if ($bd) { $age = $today.Year - $bd.Year; if ($today.DayOfYear -lt $bd.DayOfYear) { $age-- } }
    $doctors = Get-PerioDoctorNames
    $roc = ConvertTo-RocDateString $today
    return [pscustomobject]@{
        Key = "${PatientId}_$roc"; Pid = $PatientId; StartRoc = $roc
        Name = ($r[1] -replace '\s', ''); Sex = $r[2].Trim(); Age = $age; IdNo = $r[4].Trim().ToUpper()
        DoctorCode = $r[5].Trim(); Doctor = [string]$doctors[$r[5].Trim()]
        Visits = New-Object System.Collections.ArrayList
    }
}

function Get-PerioCourseFolder([string]$PatientId) {
    if ($PatientId -notmatch '^\d{1,12}$') { throw '病歷編號格式不正確' }
    return Join-Path $script:Site.PerioFormsPath $PatientId
}
# "<chart no>_<ROC date>" is a course; with an "m" at the end it is a 91018C pocket chart
# (2026-12-09, see the 91018C part below), named after the 91018C visit it was made for.
function Test-PerioCourseKey([string]$Key) { return ($Key -match '^\d{1,12}_\d{7}m?$') }
function Test-PerioMaintKey([string]$Key) { return ($Key -match '^\d{1,12}_\d{7}m$') }
function Get-PerioRecordPath([string]$Key) { if (-not (Test-PerioCourseKey $Key)) { throw '療程代號格式不正確' }; Join-Path (Get-PerioCourseFolder ($Key -split '_')[0]) "$Key.json" }
function Get-PerioSheetPath([string]$Key, [string]$Type) { if (-not (Test-PerioCourseKey $Key)) { throw '療程代號格式不正確' }; Join-Path (Get-PerioCourseFolder ($Key -split '_')[0]) "${Key}_$Type.jpg" }

function Read-PerioRecord([string]$Key) {
    $p = Get-PerioRecordPath $Key
    if (-not [IO.File]::Exists($p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
# Written to a temporary file first, so a PC that drops off the network halfway
# never leaves half a chart behind.
function Write-PerioFileAtomic([string]$Path, [byte[]]$Bytes) {
    $dir = Split-Path $Path -Parent
    if (-not [IO.Directory]::Exists($dir)) { [void][IO.Directory]::CreateDirectory($dir) }
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    [IO.File]::WriteAllBytes($tmp, $Bytes)
    # [NullString]: a plain $null would reach .NET as "" (an invalid backup path).
    if ([IO.File]::Exists($Path)) { [IO.File]::Replace($tmp, $Path, [NullString]::Value) } else { [IO.File]::Move($tmp, $Path) }
}

# The finished sheets a visit can be claimed with, for doc_photo_match.ps1:
# the course this visit belongs to, if its sheets were finished. Returns
# @{ perio_chart = path; plaque_record = path; Info = <record json object> } or $null.
function Get-PerioFinishedSheets([string]$PatientId, [string]$VisitRoc) {
    $dir = $null; try { $dir = Get-PerioCourseFolder $PatientId } catch { return $null }
    if (-not [IO.Directory]::Exists($dir)) { return $null }
    $visitDay = ConvertFrom-PerioRocDate $VisitRoc
    # The course that started on or before this visit, most recent first.
    $best = $null
    foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
        $key = [IO.Path]::GetFileNameWithoutExtension($f)
        if (-not (Test-PerioCourseKey $key) -or (Test-PerioMaintKey $key)) { continue }    # a 91018C chart is not a course
        $start = ConvertFrom-PerioRocDate ($key -split '_')[1]
        # A course can run past $PerioCourseGapDays in total (the gap rule is between visits).
        if (-not $start -or $start -gt $visitDay -or ($visitDay - $start).TotalDays -gt 365) { continue }
        if (-not $best -or $start -gt $best.Start) { $best = [pscustomobject]@{ Key = $key; Start = $start; Path = $f } }
    }
    if (-not $best) { return $null }
    $rec = $null; try { $rec = [IO.File]::ReadAllText($best.Path, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { return $null }
    if (-not $rec.finishedAt) { return $null }
    # What the images show is the chart as it was at finishedAt.
    $summary = $(if ($rec.finishedSummary) { $rec.finishedSummary } else { $rec.summary })
    $out = @{ Info = $rec; Key = $best.Key; Summary = $summary; Stale = ([string]$rec.savedAt -gt [string]$rec.finishedAt) }
    foreach ($t in 'perio_chart', 'plaque_record') { $p = Get-PerioSheetPath $best.Key $t; if ([IO.File]::Exists($p)) { $out[$t] = $p } }
    return $out
}

# ---- 91018C: a course's finished sheets used again, for a year ----
# The clinic, 2026-12-09: 「牙周填表頁面做出來的表單也要給91018C使用，而且要特別保存一年在電腦
# 裡面，一年內申報91018C可以自動附件上去」. 91018C (支持性治療) is claimed with a pocket chart and
# a plaque record (nhi_rules.ps1 $docTypesByCode); the sheets a patient's 91021C-23C course
# was sent with serve for it while the record on them is no more than a year older than the
# 91018C visit. "A year" is counted from the date of the record the sheet shows (the post-op
# examination when it is filled in, otherwise the pre-op one; the last plaque record) -- my
# reading of 「一年內」, not a rule looked up.
# Kept: nothing in this program deletes a course's JSON or its two sheets, so they stay in
# $Site.PerioFormsPath for as long as the folder does (longer than the year they are used for).
#
# The same day, more: 「做完牙周統合三階段 之後每三個月回診做91018C，91018C可以使用一年內的牙周
# 囊袋紀錄表格，91018C的表格最下方不需要填治療改善率，所以原本若有填改善率的地方要移除。如果
# 沒有一年內的牙周囊袋紀錄表，需要請醫師填寫 牙周囊袋紀錄表格 (不用計算改善率)，可以套用之前
# 牙周統合三階段術後的表格為草稿，之後再請醫師修改」. So:
#   - the course's chart is offered for 91018C as a copy without the improvement line
#     (Get-PerioChartFor91018: <course>_perio_chart_91018.jpg, made from the sheet that was sent);
#   - a patient with a 91018C visit and no pocket chart within the year gets a chart of its own
#     on the form page (Get-PerioMaintenanceCharts lists them): one examination, no rate,
#     stored as <chart no>_<ROC date of the 91018C visit>m.json and ..m_perio_chart.jpg, and
#     started from the patient's previous record (Get-PerioPreviousRecordText) as a draft.
$PerioMaintenanceCode = '91018C'

function ConvertFrom-PerioIsoDate($Value) {
    if ($Value -is [datetime]) { return $Value.Date }
    $s = [string]$Value; $d = [datetime]::MinValue
    if ($s.Length -ge 10 -and [datetime]::TryParseExact($s.Substring(0, 10), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}
# The date of the record a finished sheet shows; the day it was sent when the chart has no date.
function Get-PerioSheetRecordDate($Summary, [string]$Type, $FinishedAt) {
    $dates = @()
    if ($Summary) {
        if ($Type -eq 'perio_chart') {
            if ([int]$Summary.postFilled -gt 0) { $dates += ConvertFrom-PerioIsoDate $Summary.postDate }
            if ([int]$Summary.preFilled -gt 0) { $dates += ConvertFrom-PerioIsoDate $Summary.preDate }
        } else {
            foreach ($p in @($Summary.plaque)) { if ($p -and [int]$p.recorded -gt 0) { $dates += ConvertFrom-PerioIsoDate $p.date } }
        }
    }
    $dates = @($dates | Where-Object { $_ } | Sort-Object)
    if ($dates.Count) { return $dates[-1] }
    return (ConvertFrom-PerioIsoDate $FinishedAt)
}
# For a 91018C visit: per sheet type, the patient's finished sheet with the latest record on or
# before the visit, from any of their courses. Returns @{ perio_chart = <o>; plaque_record = <o> }
# (a type is left out when there is none), each <o> with Path, Date, Key, Info, Summary, Stale
# and TooOld (the record is more than a year before the visit: say so, do not use it).
function Get-PerioReusableSheets([string]$PatientId, [string]$VisitRoc) {
    $out = @{}
    $dir = $null; try { $dir = Get-PerioCourseFolder $PatientId } catch { return $out }
    if (-not [IO.Directory]::Exists($dir)) { return $out }
    $visitDay = ConvertFrom-PerioRocDate $VisitRoc
    if (-not $visitDay) { return $out }
    foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
        $key = [IO.Path]::GetFileNameWithoutExtension($f)
        if (-not (Test-PerioCourseKey $key)) { continue }
        $rec = $null; try { $rec = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
        if (-not $rec.finishedAt) { continue }
        $summary = $(if ($rec.finishedSummary) { $rec.finishedSummary } else { $rec.summary })
        foreach ($t in 'perio_chart', 'plaque_record') {
            $p = Get-PerioSheetPath $key $t
            if (-not [IO.File]::Exists($p)) { continue }
            $date = Get-PerioSheetRecordDate $summary $t $rec.finishedAt
            if (-not $date -or $date -gt $visitDay) { continue }
            if ($out[$t] -and $out[$t].Date -ge $date) { continue }
            $out[$t] = [pscustomobject]@{ Path = $p; Date = $date; Key = $key; Info = $rec; Summary = $summary; IsMaint = (Test-PerioMaintKey $key)
                Stale = ([string]$rec.savedAt -gt [string]$rec.finishedAt); TooOld = ($date -lt $visitDay.AddYears(-1)) }
        }
    }
    return $out
}

# The pocket chart as 91018C is claimed with: no improvement rate at the bottom. A 91018C chart
# of its own never had one. A course's chart has, so a copy is made with the whole Note box
# painted over, frame and all -- the first version kept its first line (治療前總齒數、治療前囊袋
# ≧5mm 齒數) and the clinic said the same day: 「91018C 的表格第一行「治療前總齒數、治療前囊袋
# ≥5mm 齒數」也不用留」. Made from the image that was sent, so it also works for the courses sent
# before 2026-12-09, and made again when the course is sent again. The file name carries a "b"
# so a copy of the first version (first line kept) is never taken for this one.
# Where the Note box is: perio_form.html drawSheets puts it in the summary (note.y, note.h)
# since 2026-12-09; before that it was always at y 1264, 110 high (two blocks of 490 under a head of 284).
function Get-PerioChartFor91018($Sheet) {
    if ($Sheet.IsMaint) { return $Sheet.Path }
    $src = $Sheet.Path; $dst = Get-PerioSheetPath $Sheet.Key 'perio_chart_91018b'
    if ([IO.File]::Exists($dst) -and [IO.File]::GetLastWriteTimeUtc($dst) -ge [IO.File]::GetLastWriteTimeUtc($src)) { return $dst }
    Add-Type -AssemblyName System.Drawing
    $y = 1264; $h = 110
    if ($Sheet.Summary -and $Sheet.Summary.note -and [int]$Sheet.Summary.note.h -gt 0) { $y = [int]$Sheet.Summary.note.y; $h = [int]$Sheet.Summary.note.h }
    $in = New-Object IO.MemoryStream(, [IO.File]::ReadAllBytes($src))
    $img = [Drawing.Image]::FromStream($in)
    try {
        if ($img.Width -ne 1600 -or $img.Height -ne 2140 -or $y + $h -gt 2140) { throw '牙周病檢查紀錄表的圖檔大小跟預期的不一樣，沒辦法去掉改善率' }
        $bmp = New-Object Drawing.Bitmap(1600, 2140, [Drawing.Imaging.PixelFormat]::Format24bppRgb)
        try {
            $g = [Drawing.Graphics]::FromImage($bmp)
            $g.DrawImage($img, (New-Object Drawing.Rectangle(0, 0, 1600, 2140)))
            $g.FillRectangle([Drawing.Brushes]::White, 56, $y - 4, 1600 - 112, $h + 10)
            $g.Dispose()
            $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
            $ep = New-Object Drawing.Imaging.EncoderParameters(1)
            $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]92)
            $ms = New-Object IO.MemoryStream
            $bmp.Save($ms, $codec, $ep)
            Write-PerioFileAtomic $dst $ms.ToArray()
        } finally { $bmp.Dispose() }
    } finally { $img.Dispose(); $in.Dispose() }
    return $dst
}

# The patient's record before this one (a course, or an earlier 91018C chart), as saved: what a
# new 91018C chart is started from. $null when there is none.
function Get-PerioPreviousRecordText([string]$Key) {
    if (-not (Test-PerioCourseKey $Key)) { return $null }
    $dir = $null; try { $dir = Get-PerioCourseFolder ($Key -split '_')[0] } catch { return $null }
    if (-not [IO.Directory]::Exists($dir)) { return $null }
    $mine = (($Key -split '_')[1]).TrimEnd('m')
    $best = $null
    foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
        $k = [IO.Path]::GetFileNameWithoutExtension($f)
        if ($k -eq $Key -or -not (Test-PerioCourseKey $k)) { continue }
        $roc = (($k -split '_')[1]).TrimEnd('m')
        if ($roc -gt $mine) { continue }
        if (-not $best -or $roc -gt $best.Roc) { $best = [pscustomobject]@{ Roc = $roc; Path = $f; Key = $k } }
    }
    if (-not $best) { return $null }
    $raw = [IO.File]::ReadAllText($best.Path, [Text.Encoding]::UTF8)
    try { $null = $raw | ConvertFrom-Json } catch { return $null }
    # The key goes in front so the page can say which record it is.
    return '{"key":"' + $best.Key + '",' + $raw.TrimStart().Substring(1)
}

# 91018C visits between two dates (today included) that need a pocket chart from the
# dentist: no finished chart of the patient has a record within the year before the visit. One
# per patient -- the earliest such visit; a chart dated then serves the later visits for a year.
# A 91018C chart that was already begun is listed too, with what is in it.
# The same shape as a course of Get-PerioCourses, with Kind = 'maint'.
function Get-PerioMaintenanceCharts {
    # The dates are the dentist's (2026-12-09, on a list of the last 90 days: 「每個月都會填表
    # 所以只要列出醫師設定的日期清單即可」): the page sends the range chosen on the list. Without
    # one: from the first of last month to today.
    param([datetime]$From, [datetime]$To)
    $today = (Get-Date).Date
    if (-not $To -or $To -gt $today) { $To = $today }
    if (-not $From) { $From = (Get-Date -Year $today.Year -Month $today.Month -Day 1).Date.AddMonths(-1) }
    if ($From -gt $To) { return @() }
    if (($To - $From).TotalDays -gt 400) { $From = $To.AddDays(-400) }
    $rocFrom = ConvertTo-RocDateString $From.Date; $rocTo = ConvertTo-RocDateString $To.Date
    $root = $script:Site.CooperRoot
    $visits = @{}; $keys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), '就診日期', $rocFrom, $rocTo, $null, $null)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        [void]$keys.Add($k)
        $visits[$k] = [pscustomobject]@{ Pid = $r[0].Trim(); VisitNo = [int]$r[1]; RocDate = $r[2].Trim(); Doctor = $r[3].Trim(); Codes = New-Object System.Collections.ArrayList }
    }
    if ($keys.Count -eq 0) { return @() }
    foreach ($o in [FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        if ($o[2].Trim() -eq $PerioMaintenanceCode) { $v = $visits["$($o[0].Trim())|$([int]$o[1])"]; if ($v -and -not $v.Codes.Contains($PerioMaintenanceCode)) { [void]$v.Codes.Add($PerioMaintenanceCode) } }
    }
    $mine = @($visits.Values | Where-Object { $_.Codes.Count -gt 0 })
    if ($mine.Count -eq 0) { return @() }
    # A visit that already carries its two sheets in Cooper (photographed paper ones, attached by
    # the assistant) does not need the dentist to make a chart. Counted as: two attachments or more.
    $mineKeys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($v in $mine) { [void]$mineKeys.Add("$($v.Pid)|$($v.VisitNo)") }
    $attached = @{}
    try { foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $mineKeys)) { $k = "$($r[0].Trim())|$([int]$r[1])"; $attached[$k] = 1 + [int]$attached[$k] } } catch {}

    # Who needs one, before the patient table is read (most patients are covered or have no folder).
    $need = New-Object System.Collections.ArrayList
    foreach ($g in ($mine | Group-Object Pid)) {
        $open = $false
        foreach ($v in @($g.Group | Sort-Object RocDate, VisitNo)) {
            $key = "$($v.Pid)_$($v.RocDate)m"
            $recPath = $null; try { $recPath = Get-PerioRecordPath $key } catch { continue }
            if ([IO.File]::Exists($recPath)) {
                [void]$need.Add([pscustomobject]@{ Key = $key; Visit = $v })
                $fin = $false; try { $fin = [bool]([IO.File]::ReadAllText($recPath, [Text.Encoding]::UTF8) | ConvertFrom-Json).finishedAt } catch {}
                if (-not $fin) { $open = $true }
                continue
            }
            if ($open -or [int]$attached["$($v.Pid)|$($v.VisitNo)"] -ge 2) { continue }
            $have = $null; try { $have = (Get-PerioReusableSheets $v.Pid $v.RocDate)['perio_chart'] } catch {}
            if ($have -and -not $have.TooOld) { continue }
            [void]$need.Add([pscustomobject]@{ Key = $key; Visit = $v }); $open = $true
        }
    }
    if ($need.Count -eq 0) { return @() }

    $pids = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($n in $need) { [void]$pids.Add($n.Visit.Pid) }
    $people = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '性別', '出生日期', '身份證號'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) {
        $people[$r[0].Trim()] = [pscustomobject]@{ Name = ($r[1] -replace '\s', ''); Sex = $r[2].Trim(); Birth = $r[3].Trim(); IdNo = $r[4].Trim().ToUpper() }
    }
    $doctors = Get-PerioDoctorNames
    return @(foreach ($n in $need) {
        $v = $n.Visit; $p = $people[$v.Pid]; $d = ConvertFrom-PerioRocDate $v.RocDate
        $age = $null; $bd = $(if ($p) { ConvertFrom-PerioRocDate $p.Birth } else { $null })
        if ($bd) { $age = $d.Year - $bd.Year; if ($d.DayOfYear -lt $bd.DayOfYear) { $age-- } }
        $list = New-Object System.Collections.ArrayList; [void]$list.Add($v)
        [pscustomobject]@{
            Key = $n.Key; Pid = $v.Pid; StartRoc = $v.RocDate; Kind = 'maint'
            Name = $(if ($p) { $p.Name } else { '' }); Sex = $(if ($p) { $p.Sex } else { '' }); Age = $age; IdNo = $(if ($p) { $p.IdNo } else { '' })
            DoctorCode = $v.Doctor; Doctor = [string]$doctors[$v.Doctor]; Visits = $list
        }
    })
}

# Chart numbers whose sheets were finished in the last $Days days, so the
# attachment run can look at their visits even when those fall outside the
# dates it was asked to process (stage-3 charts are often finished a week or
# two after the 91023C visit).
function Get-PerioRecentlyFinished([int]$Days = 60) {
    $root = $script:Site.PerioFormsPath
    if (-not [IO.Directory]::Exists($root)) { return @() }
    $since = (Get-Date).AddDays(-$Days).ToString('yyyy-MM-ddTHH:mm:ss')
    $out = New-Object System.Collections.ArrayList
    foreach ($dir in [IO.Directory]::GetDirectories($root)) {
        foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
            if ([IO.File]::GetLastWriteTime($f) -lt (Get-Date).AddDays(-$Days)) { continue }
            try { $rec = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
            if ($rec.finishedAt -and [string]$rec.finishedAt -ge $since) { [void]$out.Add([IO.Path]::GetFileName($dir)); break }
        }
    }
    return $out.ToArray()
}
