# run_attachment_review.ps1
# The whole flow in one run, for one date range:
#   1. find films (xray_export.ps1) and 90012C photo candidates
#      (xray_photo_match.ps1) for visits that still lack attachments
#   2. show them on one review page served from localhost
#   3. when "上傳已確認的項目到 Cooper" is pressed on that page, write the
#      confirmed ones into Cooper (cooper_db_attach.ps1, backup first)
#   4. list the visits that are still short of a film or photo afterwards
# Keep this window open while reviewing; close it (or Ctrl+C) when done.
#
# Must run in 32-bit PowerShell (Dimaxis ODBC DSN and the VFP provider):
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File .\run_attachment_review.ps1
#
# With no dates it covers the last -Days days up to yesterday, so a backlog of
# several days is handled in one run. Today is never included: the clinic may
# still be seeing patients and Cooper's list for today must not be generated yet.

param(
    [Nullable[datetime]]$StartDate,
    [Nullable[datetime]]$EndDate,
    [int]$Days = 7,
    # Upload without waiting for a person: every film found (identity comes
    # from the imaging system's own record) and every 90012C photo that passed
    # the second identity check. Everything else still waits for confirmation.
    # OFF unless this switch is given or attachment_settings.json says
    # { "autoUpload": true } -- to stay off until a row written by this tool
    # has been seen to go through the clinic's real NHI upload.
    [switch]$AutoUpload,
    # Go through every check but write nothing to Cooper (for testing the flow).
    [switch]$SimulateUpload,
    [int]$Port = 8788,
    [switch]$NoAutoOpen,
    # How far back from a visit to look for its photographed record sheets
    # (doc_photo_match.ps1). Every camera photo in that span is read by the AI
    # once, ever; the first run over a long span takes a while.
    [int]$DocLookbackDays = 180,
    # Testing aid: files to use for "自己選檔案" instead of showing the
    # file-picker window (so the flow can be exercised without a person).
    [string[]]$TestPickFiles,
    # Reopen the last run's review (review_session.json) without searching again.
    [switch]$Resume,
    # Testing aid: do not replace review_session.json (a test run next to a real one).
    [switch]$NoSession
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
trap { Write-Host "執行中斷：$($_.Exception.Message)`n$($_.InvocationInfo.PositionMessage)" -ForegroundColor Red; break }
if ([IntPtr]::Size -ne 4) { throw "請用 32-bit PowerShell 執行：C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" }

. "$PSScriptRoot\nhi_rules.ps1"
. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"
. "$PSScriptRoot\build_review_tool.ps1"
. "$PSScriptRoot\review_server.ps1"
. "$PSScriptRoot\cooper_db_attach.ps1"
. "$PSScriptRoot\attachment_gaps.ps1"
. "$PSScriptRoot\vision_providers.ps1"

# Clears this PC's old exported films, lists and logs (cleanup_old_files.ps1; 90 days unless set otherwise).
try { & "$PSScriptRoot\cleanup_old_files.ps1" -Auto } catch { Write-Host "自動清理沒有完成（不影響使用）：$($_.Exception.Message)" }

$yesterday = (Get-Date).Date.AddDays(-1)
if ($null -eq $EndDate) { $EndDate = $yesterday }
if ($null -eq $StartDate) { $StartDate = ([datetime]$EndDate).Date.AddDays(1 - [Math]::Max(1, $Days)) }
$StartDate = ([datetime]$StartDate).Date; $EndDate = ([datetime]$EndDate).Date
if ($EndDate -gt $yesterday) { Write-Host "結束日期改成昨天（$($yesterday.ToString('yyyy/MM/dd'))）：當天不處理。" -ForegroundColor Yellow; $EndDate = $yesterday }
if ($StartDate -gt $EndDate) { throw "沒有可處理的日期：起始日 $($StartDate.ToString('yyyy/MM/dd')) 晚於昨天。當天的就診要等隔天再處理。" }
Write-Host ("處理日期：{0} ~ {1}" -f $StartDate.ToString('yyyy/MM/dd'), $EndDate.ToString('yyyy/MM/dd')) -ForegroundColor Cyan
# No API key is fine: films are still found from the imaging databases; what
# the AI would have read (photos, film stages) is left for a person to check.
$script:NoAiText = "沒有使用 AI 辨識（$(if ((Get-VisionSettings).Enabled) { '這台電腦沒有 API key' } else { '在「AI 設定」關閉了' })）：X 光片照常從影像資料庫找，但口內照片上的健保卡姓名、根尖片是術前還是術後、記錄表照片都沒有自動辨識，當天的照片和片子會全部列為候選，請人工比對確認。之前已經辨識過的照片會沿用紀錄。要用 AI，在健保附件工具視窗按「AI 設定」，下次執行生效。"
if (-not (Test-VisionReady)) { Write-Host "[提醒] $script:NoAiText" -ForegroundColor Yellow }

# Which treatment line an image is attached under, from Cooper's own lines for the visit.
# ---- 翻轉／旋轉 (2026-11-28): a film can come out mirrored or on its side ----
# The viewer's four buttons turn the image that will be uploaded. The original
# (a film this tool exported, or a camera photo on the NAS) is never changed:
# the turned copy lives in xray_staging\_edited\<visit>\<same file name>, and
# is what gets uploaded and shown from then on -- also on a later run or after
# 「繼續上次的審核」, until 還原 removes it. The file keeps its name and its
# modified time, because Cooper records both.
$script:EditedRoot = "$PSScriptRoot\xray_staging\_edited"
function Get-EditedPath([string]$Id, [string]$Leaf) { Join-Path (Join-Path $script:EditedRoot $Id.Substring(0, [Math]::Min(21, $Id.Length))) $Leaf }
function Edit-ReviewImage([string]$Source, [string]$Destination, [ValidateSet('hflip', 'vflip', 'cw', 'ccw')][string]$Op) {
    Add-Type -AssemblyName System.Drawing
    $stamp = (Get-Item -LiteralPath $Source).LastWriteTime
    $ms = New-Object IO.MemoryStream(, [IO.File]::ReadAllBytes($Source))    # from memory: the source may be the destination
    $img = [Drawing.Image]::FromStream($ms)
    try {
        # A camera's "which way up" tag would be applied again by every viewer: bake it in and drop it first.
        if ($img.PropertyIdList -contains 0x0112) {
            $o = [int]$img.GetPropertyItem(0x0112).Value[0]
            $fix = @{ 2 = 'RotateNoneFlipX'; 3 = 'Rotate180FlipNone'; 4 = 'RotateNoneFlipY'; 5 = 'Rotate90FlipX'; 6 = 'Rotate90FlipNone'; 7 = 'Rotate270FlipX'; 8 = 'Rotate270FlipNone' }[$o]
            if ($fix) { $img.RotateFlip([Drawing.RotateFlipType]$fix) }
            $img.RemovePropertyItem(0x0112)
        }
        $img.RotateFlip([Drawing.RotateFlipType](@{ hflip = 'RotateNoneFlipX'; vflip = 'RotateNoneFlipY'; cw = 'Rotate90FlipNone'; ccw = 'Rotate270FlipNone' }[$Op]))
        $dir = Split-Path $Destination -Parent
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $enc = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' } | Select-Object -First 1
        $p = New-Object Drawing.Imaging.EncoderParameters(1); $p.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]95)
        $img.Save($Destination, $enc, $p)
    } finally { $img.Dispose(); $ms.Dispose() }
    (Get-Item -LiteralPath $Destination).LastWriteTime = $stamp
}

# The tooth (Cooper's 牙位) declared on the visit's line(s) for that code, as
# the assistant would check it against the film; several lines with the same
# code (e.g. two root canals) are joined.
function Get-ForCodeTooth([string]$Code, $Lines) {
    if (-not $Code) { return '' }
    # Cooper keeps several teeth run together ("1312212223" = 13 12 21 22 23).
    $split = { param($t) if ($t -match '^\d{4,}$' -and $t.Length % 2 -eq 0) { ([regex]::Matches($t, '\d\d') | ForEach-Object { $_.Value }) -join ' ' } else { $t } }
    return (@($Lines | Where-Object { $_ -and $_.Code -eq $Code -and $_.Tooth } | ForEach-Object { & $split $_.Tooth } | Select-Object -Unique) -join '、')
}
function Select-ForCode([string]$Kind, $Lines, [string]$FileName = '', [string]$WantCode = '') {
    $Lines = @($Lines | Where-Object { $_ })
    # A record sheet goes under the code that asks for it (doc_photo_match.ps1 says which).
    if ($Kind -eq 'doc') { return [string](@($Lines | Where-Object { $_.Code -eq $WantCode } | Select-Object -First 1).Code) }
    # A photo goes under the code it was found for (90012C or P7102C), else the first photo code.
    if ($Kind -eq 'photo') { return [string](@(@($Lines | Where-Object { $WantCode -and $_.Code -eq $WantCode }) + @($Lines | Where-Object { $_.Code -in $photoEvidenceCodes }) | Select-Object -First 1).Code) }
    # A panoramic film goes under the code that asks for one, if the visit has it.
    $priority = if ($FileName -match '_PAN_') { $sameDayPanoCodes + $perioXrayCodes + $panoRequiredCodes + $panoOkCodes + $filmCodePriority } else { $filmCodePriority }
    $code = @($priority | Where-Object { $Lines.Code -contains $_ } | Select-Object -First 1)
    if (-not $code) { $code = @($Lines | Where-Object { $_.XRay -eq 'T' -and $_.Code -notin $photoEvidenceCodes } | Select-Object -First 1).Code }
    return [string]$code
}

# Tells the step scripts they run inside this flow (xray_photo_match.ps1 then
# does not open its own progress tab, and points at the review page instead).
$env:DRCOOPER_REVIEW_URL = "http://localhost:$Port/"

# ---- 1. find films and photo candidates (or pick up the last run's) ----
# Every run keeps what it found in review_session.json (patient names and file
# paths -- local only, never in git). -Resume (the launcher's 「繼續上次的審核」)
# reopens the review page from it without searching again (no imaging-database
# queries, no AI): step 2 still looks each visit up in Cooper, so what has been
# uploaded since drops out, and the page's own decisions (kept in the browser)
# come back as they were.
$sessionPath = "$PSScriptRoot\review_session.json"
if ($Resume) {
    if (-not (Test-Path -LiteralPath $sessionPath)) { throw '沒有上次的審核可以繼續，請按「開始找片，開啟審核頁面」。' }
    $sess = [IO.File]::ReadAllText($sessionPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $StartDate = [datetime]$sess.StartDate; $EndDate = [datetime]$sess.EndDate
    Write-Host ("繼續上次的審核：就診日期 {0} ~ {1}（{2} 找的），不重新找片" -f $StartDate.ToString('yyyy/MM/dd'), $EndDate.ToString('yyyy/MM/dd'), ([datetime]$sess.SavedAt).ToString('MM/dd HH:mm')) -ForegroundColor Cyan
    $candidates = New-Object System.Collections.Generic.List[object]
    foreach ($c in @($sess.Candidates)) { if ($c) { $c.VisitNo = [int]$c.VisitNo; $candidates.Add($c) } }
    $photoMissing = @($sess.PhotoMissing | Where-Object { $_ }); $docMissing = @($sess.DocMissing | Where-Object { $_ }); $evalMissing = @($sess.EvalMissing | Where-Object { $_ })
} else {
Write-Host "=== 找 X 光片 ===" -ForegroundColor Cyan
$filmRows = @(& "$PSScriptRoot\xray_export.ps1" -StartDate $StartDate -EndDate $EndDate | Where-Object { $_ -and $_.PSObject.Properties['檔案'] })
Write-Host "`n=== 找 90012C 口內照片 ===" -ForegroundColor Cyan
$photo = & "$PSScriptRoot\xray_photo_match.ps1" -StartDate $StartDate -EndDate $EndDate -PassThru | Where-Object { $_ -and $_.PSObject.Properties['Matches'] } | Select-Object -Last 1
$photoMatches = @(); $photoMissing = @()
if ($photo) { $photoMatches = @($photo.Matches); $photoMissing = @($photo.Missing) }
Write-Host "`n=== 找記錄表照片（牙周確認單、囊袋記錄表、牙菌斑記錄表）===" -ForegroundColor Cyan
$doc = & "$PSScriptRoot\doc_photo_match.ps1" -StartDate $StartDate -EndDate $EndDate -LookbackDays $DocLookbackDays -PassThru | Where-Object { $_ -and $_.PSObject.Properties['Matches'] } | Select-Object -Last 1
$docMatches = @(); $docMissing = @()
if ($doc) { $docMatches = @($doc.Matches); $docMissing = @($doc.Missing) }
# P3601C: the claiming doctor's 自我考評表 (self_eval.ps1), handled like the record sheets.
Write-Host "`n=== 找 P3601C 醫師自我考評表 ===" -ForegroundColor Cyan
. "$PSScriptRoot\self_eval.ps1"
$evalMissing = @()
# 30 days back as well: a visit whose pages could not go in because Cooper's upload list for it was not there yet.
try { $ev = Find-SelfEvalAttachments -StartDate $StartDate -EndDate $EndDate -LookbackDays 30; $docMatches += @($ev.Matches); $evalMissing = @($ev.Missing) }
catch { Write-Host "[提醒] 找 P3601C 自我考評表時出錯，這次不附考評表：$($_.Exception.Message)" }

# ---- 2. look every visit up in Cooper once ----
$candidates = New-Object System.Collections.Generic.List[object]
foreach ($f in $filmRows) {
    foreach ($path in @(([string]$f.檔案) -split ';' | Where-Object { $_ })) {
        $candidates.Add([pscustomobject]@{ Kind = 'film'; PatientId = ([string]$f.病歷編號).Trim(); VisitNo = [int]$f.就診次數; RocDate = ([string]$f.就診日期).Trim(); Name = $f.病患姓名; Path = $path; Row = $f })
    }
}
foreach ($m in $photoMatches) {
    if ($m.Id -match '^(\d{9})_(\d{7})_(\d{3})') {
        $candidates.Add([pscustomobject]@{ Kind = 'photo'; PatientId = $Matches[1]; VisitNo = [int]$Matches[3]; RocDate = $Matches[2]; Name = $m.Name; Path = $m.PhotoPath; Row = $m })
    }
}
foreach ($m in $docMatches) {
    if ($m.Id -match '^(\d{9})_(\d{7})_(\d{3})') {
        $candidates.Add([pscustomobject]@{ Kind = 'doc'; PatientId = $Matches[1]; VisitNo = [int]$Matches[3]; RocDate = $Matches[2]; Name = $m.Name; Path = $m.PhotoPath; Row = $m })
    }
}
if (-not $NoSession) { try {
    $sess = [ordered]@{ SavedAt = (Get-Date).ToString('s'); StartDate = $StartDate.ToString('yyyy-MM-dd'); EndDate = $EndDate.ToString('yyyy-MM-dd'); Candidates = $candidates.ToArray(); PhotoMissing = @($photoMissing); DocMissing = @($docMissing); EvalMissing = @($evalMissing) }
    [IO.File]::WriteAllText($sessionPath, ($sess | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding($false)))
} catch { Write-Warning "沒辦法記下這次找到的結果（之後不能「繼續上次的審核」）：$($_.Exception.Message)" } }
}

$keys = [System.Collections.Generic.HashSet[string]]::new()
foreach ($c in $candidates) { [void]$keys.Add("$($c.PatientId)|$($c.VisitNo)") }
$oikeyByKey = @{}; $linesByOIKey = @{}; $attachedByKey = @{}
if ($keys.Count -gt 0) {
    foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', 'O_IKEY'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) { $oikeyByKey["$($r[0].Trim())|$([int]$r[1])"] = $r[2].Trim() }
    $oikeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($oikeyByKey.Values))
    if ($oikeys.Count -gt 0) {
        foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc12.DBF'), [string[]]@('O_IKEY', '代號', 'X_RAY', '牙位', '總量', '附件'), $null, $null, $null, [string[]]@('O_IKEY'), $oikeys)) {
            # ArrayList, not List[object]: Windows PowerShell 5.1 throws "引數類型不相容" on @() around a List[object].
            if (-not $linesByOIKey.ContainsKey($r[0])) { $linesByOIKey[$r[0]] = New-Object System.Collections.ArrayList }
            [void]$linesByOIKey[$r[0]].Add([pscustomobject]@{ Code = $r[1].Trim(); XRay = $r[2].Trim(); Tooth = $r[3].Trim(); Qty = [int]("$($r[4])".Trim() -as [double]); Attach = $r[5].Trim() })
        }
    }
    foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $attachedByKey.ContainsKey($k)) { $attachedByKey[$k] = New-Object System.Collections.Generic.List[string] }
        $attachedByKey[$k].Add($r[2].Trim().ToUpper())
    }
}
# Visits not on Cooper's upload list yet: their codes come from the chart, worked
# out the way the list itself would be (cooper_list_make.ps1; 823 of 824 visits of
# 115/11 at the third clinic came out the same as Cooper's own list, 2026-12-25).
# Before this the page showed 「—」 for them. For showing only: such an image stays
# blocked, and is checked against the real list when it is uploaded.
$fromChart = [System.Collections.Generic.HashSet[string]]::new()
$unlisted = @($candidates | Where-Object { -not $oikeyByKey.ContainsKey("$($_.PatientId)|$($_.VisitNo)") })
if ($unlisted.Count) {
    try {
        . "$PSScriptRoot\cooper_list_make.ps1"
        $chartDays = @($unlisted | ForEach-Object { [string]$_.RocDate } | Where-Object { $_ -match '^\d{7}$' } | Sort-Object -Unique)
        if ($chartDays.Count) {
            $want = [System.Collections.Generic.HashSet[string]]::new([string[]]@($unlisted | ForEach-Object { "$($_.PatientId)|$($_.VisitNo)" }))
            $chartSource = Read-ListSource -From $chartDays[0] -To $chartDays[-1]
            foreach ($v in $chartSource.Visits) {
                $k = "$($v['病歷編號'])|$([int]$v['就診次數'])"
                if (-not $want.Contains($k)) { continue }
                $lines = New-Object System.Collections.ArrayList
                foreach ($l in (New-ListRecord $chartSource $v).Lines) { [void]$lines.Add([pscustomobject]@{ Code = [string]$l.代號; XRay = $(if ($l.X_RAY) { 'T' } else { 'F' }); Tooth = [string]$l.牙位; Qty = [int]$l.總量; Attach = $(if ($l.附件) { 'T' } else { 'F' }) }) }
                if (-not $lines.Count) { continue }
                $oikeyByKey[$k] = "chart:$k"; $linesByOIKey["chart:$k"] = $lines; [void]$fromChart.Add($k)
            }
            $chartSource = $null
        }
    } catch { Write-Host "[提醒] 還沒有上傳清單的就診，沒辦法先帶出申報代碼：$($_.Exception.Message)" -ForegroundColor Yellow }
}

# ---- 3. build the review items ----
# Every treatment line Cooper ticks for an X-ray (X_RAY) is a code a film can
# go under (2026-12-02, the clinic: 「X ray 或 附件 有打勾的 就要把健保代碼
# 列出來並且找出附件或X光片」). The image goes in with that line's 牙位 (FDI),
# which is how Cooper ties it to the line -- one visit's 34001C（UA）and
# 34002C（3646, 總量 2）used to get all three films as UA. The page lets a person
# change a film's code from these options.
function Get-FilmLineOptions($Lines) {
    $out = New-Object System.Collections.ArrayList; $seen = @{}
    # One option per line: a visit can bill 34001C twice with different teeth (UALA x2 and LL x1).
    foreach ($l in @($Lines | Where-Object { $_ -and $_.XRay -eq 'T' -and $_.Code -notin $photoEvidenceCodes })) {
        if ($seen.ContainsKey("$($l.Code)@$($l.Tooth)")) { continue }; $seen["$($l.Code)@$($l.Tooth)"] = 1
        # 總量 is the number of films only for 34001C/34002C; for the others it is
        # the number of teeth (90015C on 85 and 84 is 總量 2, one film shows both).
        [void]$out.Add([pscustomobject]@{ Code = $l.Code; Tooth = $l.Tooth; Qty = $(if ($l.Code -in $periapicalCodes) { [Math]::Max(1, [int]$l.Qty) } else { 1 }) })
    }
    return $out.ToArray()
}
# Every code of the visit that asks for something attached -- X_RAY or 附件
# ticked in Cooper's list, or one of this tool's own rules -- for the line at
# the top of the visit's card (2026-12-02, the clinic: one visit billed 90015C,
# 90012C and 90018C and the page showed 90015C only). "code|牙位|張數|kind;..."
# with kind film, photo or doc; 張數 0 = as many as there are (P3601C's pages).
function Get-VisitCodeList($Lines) {
    $out = New-Object System.Collections.ArrayList; $seen = @{}
    foreach ($o in @(Get-FilmLineOptions $Lines)) { $seen["$($o.Code)@$($o.Tooth)"] = 1; [void]$out.Add(('{0}|{1}|{2}|film' -f $o.Code, $o.Tooth, $o.Qty)) }
    foreach ($l in @($Lines | Where-Object { $_ -and ($_.XRay -eq 'T' -or $_.Attach -eq 'T' -or $_.Code -in $evidenceRuleCodes) })) {
        if ($seen.ContainsKey("$($l.Code)@$($l.Tooth)") -or $seen.ContainsKey($l.Code)) { continue }
        $kind = $(if ($l.Code -in $photoEvidenceCodes) { 'photo' } elseif ($docTypesByCode.ContainsKey($l.Code) -or $l.Code -eq 'P3601C') { 'doc' } elseif ($l.Code -in $filmRuleCodes -or $l.XRay -eq 'T') { 'film' } else { 'doc' })
        $qty = $(if ($kind -eq 'photo') { 1 } elseif ($docTypesByCode.ContainsKey($l.Code)) { @($docTypesByCode[$l.Code]).Count } elseif ($kind -eq 'doc') { 0 } else { 1 })
        $seen["$($l.Code)@$($l.Tooth)"] = 1; if ($kind -ne 'film') { $seen[$l.Code] = 1 }
        [void]$out.Add(('{0}|{1}|{2}|{3}' -f $l.Code, $l.Tooth, $qty, $kind))
    }
    return ($out -join ';')
}
# Dimaxis keeps no tooth or film type for these films (all XI80, tooth mask 0),
# and their shape does not tell either: of the 38 visits 115/09-11 with both
# 34001C and 34002C, the landscape films matched 34002C's 總量 in only 11
# (checked 2026-12-02). So when a visit bills 34002C next to another X-ray
# line, or 34001C on two lines with different teeth, the AI says which film is
# a bitewing and which a periapical (periapical_read.ps1 Get-FilmCodeAssignment,
# switch 「AI 判斷咬翼片／根尖片」 in AI 設定); without it the films stay on the
# first code. Either way a person checks (C in the big viewer, or the code
# menu) and nothing of it uploads by itself.
. "$PSScriptRoot\periapical_read.ps1"
$filmSplitNote = @{}; $filmAssign = @{}; $filmAiNote = @{}
$useFilmTypeAi = (Test-VisionReady) -and (Get-VisionSettings).FilmType
foreach ($k in @($candidates | Where-Object { $_.Kind -eq 'film' } | ForEach-Object { "$($_.PatientId)|$($_.VisitNo)" } | Select-Object -Unique)) {
    if (-not $oikeyByKey.ContainsKey($k)) { continue }
    $opts = @(Get-FilmLineOptions $linesByOIKey[$oikeyByKey[$k]])
    $films = @($candidates | Where-Object { $_.Kind -eq 'film' -and "$($_.PatientId)|$($_.VisitNo)" -eq $k -and $_.Path -and $_.Path -notmatch '_PAN_' -and (Test-Path -LiteralPath $_.Path) } | ForEach-Object { $_.Path })
    # 90015C with a completion code (90018C, 90001C ...) on one visit: the pre-op
    # film goes under 90015C, the post-op film under the completion code
    # (nhi_rules.ps1, the clinic 2026-11-27). xray_export.ps1 has had the AI say
    # which film is which (判讀); without that the films stay on 90015C.
    $endoPre = @($opts | Where-Object { $_.Code -eq $rootCanalPreOpCode })[0]
    $endoPost = @($opts | Where-Object { $_.Code -in $rootCanalPostOpCodes })[0]
    if ($endoPre -and $endoPost) {
        $moved = 0
        foreach ($c in @($candidates | Where-Object { $_.Kind -eq 'film' -and "$($_.PatientId)|$($_.VisitNo)" -eq $k -and $_.Path })) {
            $leaf = Split-Path $c.Path -Leaf
            $stg = [string](@(([string]$c.Row.判讀) -split '\|' | Where-Object { $_ -like "$leaf=*" }) | Select-Object -First 1)
            # A panoramic listed for another code of the visit (91018C, perio) stays with that code.
            if ($leaf -match '_PAN_' -and @($linesByOIKey[$oikeyByKey[$k]] | Where-Object { $_.Code -in ($sameDayPanoCodes + $perioXrayCodes + $panoRequiredCodes) }).Count) { continue }
            $to = $(if ($leaf -match '_PAN_' -or $stg -match 'AI 判讀：術前|較早拍的根尖片') { $endoPre } elseif ($stg -match 'AI 判讀：術後') { $endoPost } else { $null })
            if ($to) { $filmAssign[$c.Path] = @{ Code = $to.Code; Tooth = $to.Tooth }; $moved++ }
        }
        $filmSplitNote[$k] = "這次就診同時申報 $($endoPre.Code)（附術前片）和 $($endoPost.Code)（附術後片）：$(if ($moved) { '已依 AI 判讀的術前／術後先分好，' })術前那張掛 $($endoPre.Code)、術後那張掛 $($endoPost.Code)，不對就在大圖按 C（或用代碼選單）改。"
        continue
    }
    $needsSplit = (@($opts | Where-Object { $_.Code -eq '34002C' }).Count -ge 1 -and $opts.Count -ge 2) -or @($opts | Where-Object { $_.Code -eq '34001C' }).Count -ge 2
    if (-not $needsSplit) { continue }
    $what = ($opts | ForEach-Object { "$($_.Code)（$($_.Tooth)，$($_.Qty) 張）" }) -join '、'

    $done = $false
    if ($useFilmTypeAi -and $films.Count) {
        $default = Select-ForCode 'film' $linesByOIKey[$oikeyByKey[$k]] 'x.jpg'
        $a = Get-FilmCodeAssignment -Options $opts -Films $films -DefaultCode $default
        foreach ($p in $a.Assigned.Keys) { $filmAssign[$p] = $a.Assigned[$p] }
        $typeName = @{ bitewing = '咬翼片'; periapical = '根尖片'; other = '不是根尖片或咬翼片'; unclear = '看不出來' }
        foreach ($p in $films) { $r = $a.Readings[$p]; if ($r -and -not $r.NoAi) { $filmAiNote[$p] = "AI 判斷：$($typeName[[string]$r.Type])（信心 $($r.Confidence)）" } }
        # No film read with low confidence and every line getting exactly its 總量: the AI's split is likely right.
        # ("medium" counts as sure: in the 2026-12-02 test half the films came back medium and the counts were still right.)
        $counts = @{}; foreach ($v in $a.Assigned.Values) { $counts["$($v.Code)@$($v.Tooth)"] = 1 + [int]$counts["$($v.Code)@$($v.Tooth)"] }
        $exact = $a.Assigned.Count -eq $films.Count -and @($opts | Where-Object { [int]$counts["$($_.Code)@$($_.Tooth)"] -ne $_.Qty }).Count -eq 0
        $sure = @($a.Readings.Values | Where-Object { $_.Confidence -notin 'high', 'medium' }).Count -eq 0
        if ($a.Assigned.Count) {
            $done = $true
            $filmSplitNote[$k] = "這次就診有 $what 都打勾 X 光：AI 已依咬翼片／根尖片先分好$(if ($exact -and $sure) { '' } else { '，但張數對不上或有片子 AI 不確定' })，請確認每張掛的代碼，不對就在大圖按 C（或用代碼選單）改。"
        }
    }
    if (-not $done) { $filmSplitNote[$k] = "這次就診有 $what 都打勾 X 光：請在大圖按 C（或用代碼選單）把每張片子分到對的代碼，卡片上會顯示每個代碼分到幾張。" }
}
if ($useFilmTypeAi -and ($script:FilmAiCalls -or $script:FilmCacheHits)) { Write-Host ("AI 判斷咬翼片／根尖片：新判讀 {0} 張、沿用之前的 {1} 張" -f $script:FilmAiCalls, $script:FilmCacheHits) }

$script:Manifest = @{}
$items = New-Object System.Collections.Generic.List[object]
$filmSeq = @{}
foreach ($c in $candidates) {
    $k = "$($c.PatientId)|$($c.VisitNo)"
    if (-not $c.Path -or -not (Test-Path -LiteralPath $c.Path)) { continue }
    $leaf = Split-Path $c.Path -Leaf
    if (@($attachedByKey[$k]) -contains $leaf.ToUpper()) { continue }    # already in Cooper

    $warn = ''
    $forCode = ''; $tooth = ''
    if (-not $oikeyByKey.ContainsKey($k)) {
        $warn = '⚠ 這次就診不在 Cooper 上傳清單，要先對該日期執行「1.資料轉入選取」才能寫入。'
    } else {
        $forCode = Select-ForCode $c.Kind $linesByOIKey[$oikeyByKey[$k]] $leaf $(if ($c.Kind -ne 'film') { $c.Row.Code } else { '' })
        if (-not $forCode) { $warn = '⚠ Cooper 這次就診的治療明細裡找不到這張圖對應的代碼，無法寫入。' }
        if ($fromChart.Contains($k)) { $warn = '⚠ 這次就診還沒進 Cooper 上傳清單（代碼是先從治療紀錄帶出來的）。要先按「逐日寫入上傳清單」，或在 Cooper 對該日期執行「1.資料轉入選取」，才能寫入。' }
        $tooth = Get-ForCodeTooth $forCode $linesByOIKey[$oikeyByKey[$k]]
    }
    # The codes a person may move this film to (the visit's X_RAY-ticked lines), "code|牙位|總量;...".
    $codeOpts = @()
    if ($c.Kind -eq 'film' -and $oikeyByKey.ContainsKey($k)) { $codeOpts = @(Get-FilmLineOptions $linesByOIKey[$oikeyByKey[$k]]) }
    $codesText = ($codeOpts | ForEach-Object { '{0}|{1}|{2}' -f $_.Code, $_.Tooth, $_.Qty }) -join ';'
    $vcodes = $(if ($oikeyByKey.ContainsKey($k)) { Get-VisitCodeList $linesByOIKey[$oikeyByKey[$k]] } else { '' })
    # Several lines to choose from: the film carries one line's own 牙位 (the page's menu and the upload go by it).
    $forTooth = ''
    if ($c.Kind -eq 'film' -and $filmAssign.ContainsKey($c.Path)) { $forCode = $filmAssign[$c.Path].Code; $forTooth = $filmAssign[$c.Path].Tooth; $tooth = $forTooth }
    elseif ($codeOpts.Count -ge 2 -and $forCode) { $o = @($codeOpts | Where-Object { $_.Code -eq $forCode })[0]; if ($o) { $forTooth = $o.Tooth; $tooth = $o.Tooth } }

    if ($c.Kind -eq 'film') {
        $filmSeq[$k] = 1 + [int]$filmSeq[$k]
        $id = '{0}_{1}_{2:D3}_x{3}' -f $c.PatientId, $c.RocDate, $c.VisitNo, $filmSeq[$k]
        $isPano = $leaf -match '_PAN_'
        # Taken before the visit (a full-mouth set, or a root canal's pre-op film)?
        $older = $leaf -match '_INTRA_(\d{8})_' -and $c.RocDate -match '^\d{7}$' -and $leaf -notmatch "_INTRA_$([int]$c.RocDate.Substring(0, 3) + 1911)$($c.RocDate.Substring(3))_"
        # xray_export.ps1 says when it could not tell which of the day's films
        # the code asks for (需挑選); all of them are listed and the assistant
        # picks. 判讀 holds the AI's per-film reading ("file=label|...").
        $pick = [string]$c.Row.需挑選
        $stage = @(([string]$c.Row.判讀) -split '\|' | Where-Object { $_ -like "$leaf=*" } | ForEach-Object { $_.Substring($leaf.Length + 1) }) | Select-Object -First 1
        $item = [pscustomobject]@{
            Id = $id; Name = ([string]$c.Name).Trim(); VisitDate = (ConvertTo-DisplayDate $c.RocDate); Code = $(if ($forCode) { $forCode } else { '—' })
            Via = $(if ($isPano) { '環口片：病歷編號相符' } else { "$(switch ($script:Site.XraySystem) { 'willmaster' { 'Will-Master' } 'idixel' { 'i-Dixel' } default { 'Dimaxis' } }) 根尖片：$(if ($older) { '病歷編號相符，就診日之前拍的' } else { '病歷編號與就診當天日期相符' })" })
            Confidence = $(if ($pick -or $filmSplitNote.ContainsKey($k)) { 'mid' } else { 'high' }); Source = $c.Path
            Status = (@($filmAiNote[$c.Path], $stage, $c.Row.備註, $filmSplitNote[$k], $warn) | Where-Object { $_ }) -join '　'
            PhotoPath = $c.Path
            Pick = $pick; Tooth = $tooth; Codes = $codesText; VCodes = $vcodes
        }
    } else {
        $id = $c.Row.Id
        $item = [pscustomobject]@{
            Id = $id; Name = $c.Row.Name; VisitDate = $c.Row.VisitDate; Code = $c.Row.Code; Via = $c.Row.Via; Confidence = $c.Row.Confidence
            Source = $c.Row.Source; Status = (@($c.Row.Status, $warn) | Where-Object { $_ }) -join '　'; PhotoPath = $c.Row.PhotoPath; Tooth = $tooth; VCodes = $vcodes
        }
    }
    # A copy turned or flipped on an earlier run is what gets shown and uploaded (Source stays the original).
    $useFile = $c.Path; $edited = Get-EditedPath $id $leaf
    if (Test-Path -LiteralPath $edited) { $useFile = $edited; $item.PhotoPath = $edited; $item.Status = (@('↻ 已調整過方向，上傳的是調整後的圖', $item.Status) | Where-Object { $_ }) -join '　' }
    $items.Add($item)
    $script:Manifest[$id] = [pscustomobject]@{ PatientId = $c.PatientId; VisitNo = $c.VisitNo; SourceFile = $useFile; OrigFile = $c.Path; ForCode = $forCode; Name = $item.Name; Kind = $c.Kind; WantCode = $(if ($c.Kind -ne 'film') { [string]$c.Row.Code } else { '' }); Block = ($warn -replace '^⚠\s*', ''); AutoOk = [bool](($c.Kind -eq 'film' -and -not $c.Row.需挑選 -and -not $filmSplitNote.ContainsKey($k)) -or ($c.Kind -ne 'film' -and $c.Row.IdentityVerified)); CodeOptions = $codeOpts; ForTooth = $forTooth }
}

Write-Host ("`n待確認項目：{0}（X 光片 {1}、口內照片候選 {2}、記錄表照片 {3}、P3601C 考評表 {4}）" -f $items.Count, @($items | Where-Object { $_.Id -match '_x\d+$' }).Count, @($items | Where-Object { $_.Id -notmatch '_x\d+$' -and $_.Id -notmatch '_d(consent|chart|plaque)' -and $_.Id -notmatch '_e\d+$' }).Count, @($items | Where-Object { $_.Id -match '_d(consent|chart|plaque)' }).Count, @($items | Where-Object { $_.Id -match '_e\d+$' }).Count)

$htmlPath = New-ReviewToolHtml -Matches $items.ToArray() -Missing @($photoMissing + $docMissing + $evalMissing) -Check @() -NoAutoOpen | Select-Object -Last 1
$script:Server = Start-ReviewServer -HtmlPath $htmlPath -ValidIds ([string[]]@($script:Manifest.Keys)) -Port $Port -NoAutoOpen    # the page is opened at the end, after any automatic upload
$script:RangeStart = $StartDate; $script:RangeEnd = $EndDate; $script:Simulate = [bool]$SimulateUpload
$script:Server.State.Simulate = $script:Simulate    # the page shows 練習模式／正式模式 above its toolbar
# The page's big viewer shows the file itself, not the embedded thumbnail.
foreach ($id in $script:Manifest.Keys) {
    $script:Server.State.ImagePaths[$id] = $script:Manifest[$id].SourceFile
    # Turned on an earlier run: the page should offer 還原 for it.
    if ($script:Manifest[$id].SourceFile -ne $script:Manifest[$id].OrigFile) { $script:Server.State.Edits[$id] = [ordered]@{ photo = $null; v = 0; edited = $true } }
}

# Images this tool wrote into Cooper in the last $HistoryDays days and that are
# still there, so one can be taken back after the run that uploaded it has
# ended. Comes from the tool's own write log (cooper_backup\attach_log.csv);
# images staff attached in Cooper themselves are never listed. An image that
# has been through the NHI upload (PIC_TYPE filled in) is shown but locked.
$script:HistoryDays = 30
$script:HistoryNameByKey = @{}
function Update-ReviewHistory {
    $st = $script:Server.State
    foreach ($k in @($script:Manifest.Keys | Where-Object { $script:Manifest[$_].Kind -eq 'history' })) { $script:Manifest.Remove($k); $st.ImagePaths.Remove($k) }
    $list = New-Object System.Collections.ArrayList
    try {
        $latest = @{}
        if (Test-Path -LiteralPath $script:CooperAttachLogPath) {
            $cut = (Get-Date).AddDays(-$script:HistoryDays)
            foreach ($l in [IO.File]::ReadAllLines($script:CooperAttachLogPath, [Text.Encoding]::UTF8)) {
                $p = $l -split ','
                if ($p.Count -lt 4) { continue }
                $t = [datetime]::MinValue
                if (-not [datetime]::TryParse($p[0], [ref]$t) -or $t -lt $cut) { continue }
                $latest[('{0}|{1}|{2}' -f $p[1].Trim(), [int]$p[2], $p[3].Trim().ToUpper())] = $t
            }
        }
        if ($latest.Count -gt 0) {
            $vkeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($latest.Keys | ForEach-Object { $a = $_ -split '\|'; "$($a[0])|$($a[1])" }))
            # Names do not change: E_rc11 (146 MB) is read only for visits not looked up
            # before in this run, not again after every upload and 撤回.
            $nameByKey = $script:HistoryNameByKey
            $newKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($vkeys | Where-Object { -not $nameByKey.ContainsKey($_) }))
            if ($newKeys.Count -gt 0) {
                foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', '姓名'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $newKeys)) { $nameByKey["$($r[0].Trim())|$([int]$r[1])"] = $r[2].Trim() }
            }
            # Shown in the "uploaded" section already when it was uploaded by this run.
            $thisRun = [System.Collections.Generic.HashSet[string]]::new()
            foreach ($it in @($st.Items)) { if ($it.state -eq 'ok' -and $script:Manifest.ContainsKey($it.id)) { $m = $script:Manifest[$it.id]; [void]$thisRun.Add(('{0}|{1}|{2}' -f $m.PatientId, [int]$m.VisitNo, (Split-Path $m.SourceFile -Leaf).ToUpper())) } }
            $f = [string[]]@('病歷編號', '就診次數', '就醫日期', '檔名', 'FILE_PATH', 'PIC_TYPE', 'FDI')
            $rows = foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc13.DBF'), $f, $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $vkeys)) {
                $key = '{0}|{1}|{2}' -f $r[0].Trim(), [int]$r[1], $r[3].Trim().ToUpper()
                if (-not $latest.ContainsKey($key) -or $thisRun.Contains($key)) { continue }
                [pscustomobject]@{ Key = $key; PatientId = $r[0].Trim(); VisitNo = [int]$r[1]; RocDate = $r[2].Trim(); FileName = $r[3].Trim(); Folder = (ConvertTo-CooperLocalPath $r[4].Trim()); PicType = $r[5].Trim(); FDI = $r[6].Trim(); Time = $latest[$key] }
            }
            $stamped = (Get-CooperRowStyle).Style -eq 'stamped'
            $sent = $(if ($stamped) { Get-CooperSentVisits @($vkeys) })
            foreach ($a in @($rows | Sort-Object Time -Descending)) {
                $hid = 'h_{0}_{1:D3}_{2}' -f $a.PatientId, $a.VisitNo, ($a.FileName -replace '[^A-Za-z0-9_.-]', '_')
                $full = Join-Path $a.Folder $a.FileName
                $preview = Join-Path $a.Folder ("PREVIEW\" + $a.FileName)
                $photo = $null
                try { if (Test-Path -LiteralPath $preview) { $photo = 'data:image/jpeg;base64,' + [Convert]::ToBase64String([IO.File]::ReadAllBytes($preview)) } } catch {}
                $name = $(if ($nameByKey["$($a.PatientId)|$($a.VisitNo)"]) { $nameByKey["$($a.PatientId)|$($a.VisitNo)"] } else { $a.PatientId })
                $script:Manifest[$hid] = [pscustomobject]@{ PatientId = $a.PatientId; VisitNo = $a.VisitNo; SourceFile = $full; ForCode = ''; Name = $name; Kind = 'history'; WantCode = ''; Block = ''; AutoOk = $false }
                $st.ImagePaths[$hid] = $full
                [void]$list.Add([ordered]@{ id = $hid; name = $name; pid = $a.PatientId; visitNo = $a.VisitNo; visitDate = (ConvertTo-DisplayDate $a.RocDate); file = $a.FileName; fdi = $a.FDI; time = $a.Time.ToString('yyyy/MM/dd HH:mm'); locked = [bool]$(if ($stamped) { $sent.Contains("$($a.PatientId)|$($a.VisitNo)") } else { $a.PicType }); photo = $photo })
            }
        }
    } catch { Write-Host "讀取之前的上傳紀錄失敗：$($_.Exception.Message)" -ForegroundColor Yellow }
    $st.History.Clear()
    foreach ($h in $list) { [void]$st.History.Add($h) }
    $st.ValidIds = [string[]]@($script:Manifest.Keys)
    $st.DynVersion = 1 + [int]$st.DynVersion
}

# P3601C 自我考評表 pages go in by themselves even with automatic upload off
# (self_eval.ps1 Get-SelfEvalAutoUpload; the clinic, 2026-12-02): ids ending _e<n>.
. "$PSScriptRoot\self_eval.ps1"    # also on 「繼續上次的審核」, where the search part (which loads it) is skipped
$script:EvalAuto = $false; try { $script:EvalAuto = Get-SelfEvalAutoUpload } catch {}
# Pages held back because their visit was not in Cooper's upload list yet, and not uploaded since.
function Get-BlockedEvalIds {
    $ok = [System.Collections.Generic.HashSet[string]]::new([string[]]@($script:Server.State.Items | Where-Object { $_.state -eq 'ok' } | ForEach-Object { [string]$_.id }))
    return @($script:Manifest.Keys | Where-Object { $_ -match '_e\d+$' -and $script:Manifest[$_].Kind -eq 'doc' -and $script:Manifest[$_].Block -and -not $ok.Contains($_) } | Sort-Object)
}

# Notices at the top of the page: is the upload function still verified against
# this Cooper version, and is Cooper's upload list there (and complete) for
# each day. Refreshed after every upload, so running 「1.資料轉入選取」 in
# Cooper and pressing upload again is enough -- no restart.
function Update-ReviewNotices {
    $list = New-Object System.Collections.ArrayList
    try {
        $compat = Test-CooperCompatibility
        if (-not $compat.Ok) { [void]$list.Add([ordered]@{ level = 'bad'; text = "上傳功能已停用：$($compat.Message)" }) }
        elseif ($compat.Changed) { [void]$list.Add([ordered]@{ level = 'warn'; text = $compat.Message }) }
    } catch { [void]$list.Add([ordered]@{ level = 'bad'; text = "無法檢查 Cooper 版本與資料表結構：$($_.Exception.Message)" }) }
    try { foreach ($n in (Get-CooperListNotices -StartDate $script:RangeStart -EndDate $script:RangeEnd)) { [void]$list.Add($n) } }
    catch { [void]$list.Add([ordered]@{ level = 'bad'; text = "無法檢查 Cooper 上傳清單：$($_.Exception.Message)" }) }
    if (-not (Test-VisionReady)) { [void]$list.Add([ordered]@{ level = 'warn'; text = $script:NoAiText }) }
    if ($script:EvalAuto) {
        $held = @(Get-BlockedEvalIds)
        if ($held.Count) {
            $visitsHeld = @($held | ForEach-Object { $_.Substring(0, 21) } | Select-Object -Unique).Count
            [void]$list.Add([ordered]@{ level = 'warn'; text = "P3601C 考評表 $($held.Count) 張（$visitsHeld 次就診）還沒附上：那次就診還不在 Cooper 的上傳清單。請在 Cooper 對那一天執行「1.資料轉入選取」；這個視窗開著的話，清單一出現就會自動補附，關掉的話下次找片（30 天內）也會補附。" })
        }
    }
    $script:Server.State.Notices.Clear()
    foreach ($n in $list) { [void]$script:Server.State.Notices.Add($n) }
    foreach ($n in $list) { if ($n.level -ne 'ok') { Write-Host ("[提醒] " + $n.text) -ForegroundColor Yellow } }
}
Update-ReviewNotices

$script:AutoRun = $false
function Set-UploadItem([string]$Id, [string]$Name, [string]$State, [string]$Message) {
    $list = $script:Server.State.Items
    $auto = $script:AutoRun
    for ($i = 0; $i -lt $list.Count; $i++) { if ($list[$i].id -eq $Id) { if (-not $script:AutoRun) { $auto = [bool]$list[$i].auto }; $list.RemoveAt($i); break } }
    [void]$list.Add([ordered]@{ id = $Id; name = $Name; state = $State; message = $Message; auto = $auto })
}

function Update-ReviewGaps {
    $gaps = @(Get-AttachmentGaps -StartDate $script:RangeStart -EndDate $script:RangeEnd)
    $script:Server.State.Missing.Clear()
    foreach ($g in $gaps) { [void]$script:Server.State.Missing.Add($g) }
    Write-Host ("仍缺 X 光片或照片的就診：{0} 筆（明細在審核頁面最下面）" -f $gaps.Count)
}

$onUpload = {
    param($ids)
    # One read of Cooper's tables for the whole click instead of four per image
    # (cooper_db_attach.ps1 Start-CooperLookupBatch). If that read fails, each
    # image reads for itself as before and reports its own error.
    $batchKeys = [string[]]@($ids | ForEach-Object { $bm = $script:Manifest[$_]; if ($bm) { "$($bm.PatientId)|$([int]$bm.VisitNo)" } } | Select-Object -Unique)
    try { Start-CooperLookupBatch -VisitKeys $batchKeys } catch { Stop-CooperLookupBatch; Write-Host "整批查詢 Cooper 失敗，改成每張各查一次：$($_.Exception.Message)" -ForegroundColor Yellow }
    try {
    foreach ($id in $ids) {
        $m = $script:Manifest[$id]
        if (@($script:Server.State.Items | Where-Object { $_.id -eq $id -and $_.state -eq 'ok' }).Count -gt 0) { continue }
        Set-UploadItem $id $m.Name 'running' ''
        Write-Host ("上傳 {0}（{1} 第{2}次）{3} ... " -f $m.Name, $m.PatientId, $m.VisitNo, (Split-Path $m.SourceFile -Leaf)) -NoNewline
        try {
            if ($m.Block) {
                # Blocked when the page was built -- look again, the list may have been generated since.
                $visit = Get-CooperVisitInfo -PatientId $m.PatientId -VisitNo $m.VisitNo
                $now = @(Get-CooperTreatmentLines -OIKey $visit.OIKey)
                # The page already showed a code (from the chart): it, and the teeth, must be what the list has.
                if ($m.ForCode) {
                    $sameCode = @($now | Where-Object { $_.Code -eq $m.ForCode })
                    if (-not $sameCode.Count -or ($m.ForTooth -and -not @($sameCode | Where-Object { $_.Tooth -eq $m.ForTooth }).Count)) { throw "上傳清單裡的代碼或牙位，跟審核時顯示的 $($m.ForCode) 不一樣（病歷可能改過），沒有寫入。請關掉審核視窗，按「繼續上次的審核」重新核對。" }
                } else { $m.ForCode = Select-ForCode $m.Kind $now (Split-Path $m.SourceFile -Leaf) $m.WantCode }
                if (-not $m.ForCode) { throw "Cooper 這次就診的治療明細裡找不到這張圖對應的代碼，無法寫入。" }
                $m.Block = ''
            }
            $forTooth = $(if ($m.PSObject.Properties['ForTooth']) { [string]$m.ForTooth } else { '' })
            $r = Add-CooperAttachment -PatientId $m.PatientId -VisitNo $m.VisitNo -SourceFile $m.SourceFile -ForCode $m.ForCode -ForTooth $forTooth -WhatIf:$script:Simulate
            $msg = "$($r.Record['檔名'])，掛在 $($m.ForCode)（牙位 $($r.Record['FDI'])）"
            if ($script:Simulate) { $msg = "【模擬，沒有真的寫入】$msg" }
            Set-UploadItem $id $m.Name 'ok' $msg
            Write-Host "OK" -ForegroundColor Green
        } catch {
            Set-UploadItem $id $m.Name 'fail' $_.Exception.Message
            Write-Host "沒有寫入：$($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
    } finally { Stop-CooperLookupBatch }
    Update-ReviewGaps
    Update-ReviewNotices
    Update-ReviewHistory
}

# Takes back items this run uploaded (the page's 撤回 button), or an image an
# earlier run uploaded (the history list at the bottom of the page).
$onUndo = {
    param($ids)
    foreach ($id in $ids) {
        $m = $script:Manifest[$id]
        if ($m.Kind -eq 'history') {
            $leaf = Split-Path $m.SourceFile -Leaf
            Write-Host ("撤回之前上傳的 {0}（{1} 第{2}次）{3} ... " -f $m.Name, $m.PatientId, $m.VisitNo, $leaf) -NoNewline
            try {
                $row = @(Get-CooperAttachmentRows -PatientId $m.PatientId -VisitNo $m.VisitNo | Where-Object { $_.FileName -ieq $leaf })
                if ($row.Count -ne 1) { throw "Cooper 裡已經沒有這張圖（可能已被刪除）。" }
                if ($(if ((Get-CooperRowStyle).Style -eq 'stamped') { (Get-CooperSentVisits "$($m.PatientId)|$($m.VisitNo)").Count } else { $row[0].PicType })) { throw "這張圖已經送過健保上傳，不能從這裡撤回。" }
                if (-not $script:Simulate) { [void](Remove-CooperAttachment -PatientId $m.PatientId -VisitNo $m.VisitNo -FileName $leaf) }
                $script:Server.State.Message = "$(if ($script:Simulate) { '【模擬，沒有真的撤回】' })已撤回 $($m.Name) 的 $leaf。"
                Write-Host "OK" -ForegroundColor Green
            } catch {
                $script:Server.State.Message = "撤回 $($m.Name) 的 $leaf 失敗：$($_.Exception.Message)"
                Write-Host "撤回失敗：$($_.Exception.Message)" -ForegroundColor Yellow
            }
            continue
        }
        if (@($script:Server.State.Items | Where-Object { $_.id -eq $id -and $_.state -eq 'ok' }).Count -eq 0) { continue }
        $leaf = Split-Path $m.SourceFile -Leaf
        Write-Host ("撤回 {0}（{1} 第{2}次）{3} ... " -f $m.Name, $m.PatientId, $m.VisitNo, $leaf) -NoNewline
        try {
            if (-not $script:Simulate) { [void](Remove-CooperAttachment -PatientId $m.PatientId -VisitNo $m.VisitNo -FileName $leaf) }
            Set-UploadItem $id $m.Name 'undone' $(if ($script:Simulate) { '【模擬】已撤回' } else { '已從 Cooper 撤回' })
            Write-Host "OK" -ForegroundColor Green
        } catch {
            Set-UploadItem $id $m.Name 'ok' "撤回失敗：$($_.Exception.Message)"
            Write-Host "撤回失敗：$($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
    Update-ReviewGaps
    Update-ReviewHistory
}

# ---- "自己選檔案": a person names the file for a visit when no candidate is right ----
# The page sends only the visit and the kind of evidence. The file is chosen in
# a window on this computer (the page cannot see file paths), then shows up on
# the page like any other candidate, already marked confirmed -- a person chose
# it -- and is written to Cooper only when the upload button is pressed.
Add-Type -AssemblyName System.Windows.Forms
$script:ManualSeq = 0
$script:LastPickDir = ''
$script:TestPickFiles = $TestPickFiles
function Show-PickFileDialog([string]$Title, [string]$StartDir) {
    if ($script:TestPickFiles) { return @($script:TestPickFiles) }
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = $Title
    $dlg.Filter = 'JPG 圖檔 (*.jpg;*.jpeg)|*.jpg;*.jpeg'
    $dlg.Multiselect = $true
    if ($StartDir -and (Test-Path -LiteralPath $StartDir)) { $dlg.InitialDirectory = $StartDir }
    # An invisible always-on-top owner, so the window opens in front of the browser.
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true; $owner.ShowInTaskbar = $false; $owner.Opacity = 0; $owner.StartPosition = 'CenterScreen'; $owner.Size = New-Object System.Drawing.Size(1, 1)
    try {
        $owner.Show(); $owner.Activate()
        if ($dlg.ShowDialog($owner) -ne [System.Windows.Forms.DialogResult]::OK) { return @() }
        return @($dlg.FileNames)
    } finally { $owner.Close(); $owner.Dispose(); $dlg.Dispose() }
}
# Which kind a chosen file is -- it decides the treatment line it goes under
# (films under the X-ray codes, camera photos under 90012C, record sheets under
# the perio code that asks for them). Worked out instead of asked (2026-11-28,
# the person picking the file already knows what it is):
#   1. the kinds this visit can take at all, from its treatment lines;
#   2. one kind possible -> that one;
#   3. otherwise by where the file is: a camera photo (camera folder, or a
#      yyyyMMdd_HHmmss name) is a photo or a record sheet, anything else (e.g.
#      xray_staging) a film. Photo and record sheet both possible for one
#      camera file is rare (90012C and a perio code on one visit): photo, and
#      the card says so -- the code shows on the card before anything is uploaded.
function Get-PickKind([string]$File, [string[]]$Possible) {
    if ($Possible.Count -eq 1) { return $Possible[0] }
    $leaf = Split-Path $File -Leaf
    $isCamera = ($leaf -match '^(?:[^_]{1,20}_)?\d{8}_\d{6}') -or @(@($script:Site.CameraFolders) | Where-Object { $_ -and $File.StartsWith($_.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0
    if ($isCamera) {
        foreach ($k in 'photo', 'doc') { if ($Possible -contains $k) { return $k } }
    }
    if ($Possible -contains 'film') { return 'film' }
    return $Possible[0]
}
$onPick = {
    param($req)
    $st = $script:Server.State
    $kindLabel = @{ film = 'X 光片'; photo = '口內照片'; doc = '記錄表' }
    $pid_ = ([string]$req.pid).Trim().PadLeft(9, '0')
    $visitNo = 0
    if ($pid_ -notmatch '^\d{9}$' -or -not [int]::TryParse(([string]$req.visitNo), [ref]$visitNo)) { $st.PickMessage = '就診資料不正確，沒有加入。'; return }
    try { $visit = Get-CooperVisitInfo -PatientId $pid_ -VisitNo $visitNo } catch { $st.PickMessage = $_.Exception.Message; return }
    if ($visit.RocDate -gt (ConvertTo-RocDateString $yesterday)) { $st.PickMessage = '當天的就診要等隔天再處理。'; return }
    $lines = @(Get-CooperTreatmentLines -OIKey $visit.OIKey)
    $want = [string](@($lines | Where-Object { $docTypesByCode.ContainsKey($_.Code) } | Select-Object -First 1).Code)
    $possible = @(foreach ($k in 'film', 'photo', 'doc') { if (Select-ForCode $k $lines 'x.jpg' $(if ($k -eq 'doc') { $want } else { '' })) { $k } })
    if ($possible.Count -eq 0) { $st.PickMessage = "$($visit.Name) 這次就診的治療明細裡沒有需要附 X 光片、照片或記錄表的代碼，沒有加入。"; return }

    $display = ConvertTo-DisplayDate $visit.RocDate
    $st.PickMessage = "請在這台電腦跳出的視窗選檔案：$($visit.Name) $display 的附件（JPG，可以多選）…"
    $startDir = $(if ($script:LastPickDir) { $script:LastPickDir } elseif ($possible -contains 'photo' -or $possible -contains 'doc') { @($script:Site.CameraFolders)[0] } else { "$PSScriptRoot\xray_staging" })
    $files = @(Show-PickFileDialog "選 $($visit.Name) $display 的附件（X 光片、照片或記錄表）" $startDir)
    if ($files.Count -eq 0) { $st.PickMessage = '沒有選檔案。'; return }
    $script:LastPickDir = Split-Path $files[0] -Parent

    $added = 0; $skipped = @()
    foreach ($file in $files) {
        $leaf = Split-Path $file -Leaf
        if ($leaf -notmatch '\.jpe?g$') { $skipped += "$leaf（只能用 JPG 檔）"; continue }
        if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { $skipped += "$leaf（找不到檔案）"; continue }
        if (@($script:Manifest.Values | Where-Object { $_.Kind -ne 'history' -and $_.PatientId -eq $pid_ -and [int]$_.VisitNo -eq $visitNo -and $_.SourceFile -eq $file }).Count -gt 0) { $skipped += "$leaf（已經在清單裡）"; continue }
        $kind = Get-PickKind $file $possible
        $label = $kindLabel[$kind]
        $forCode = Select-ForCode $kind $lines $leaf $(if ($kind -eq 'doc') { $want } else { '' })
        $script:ManualSeq++
        $id = '{0}_{1}_{2:D3}_m{3}' -f $pid_, $visit.RocDate, $visitNo, $script:ManualSeq
        $script:Manifest[$id] = [pscustomobject]@{ PatientId = $pid_; VisitNo = $visitNo; SourceFile = $file; OrigFile = $file; ForCode = $forCode; Name = $visit.Name; Kind = $kind; WantCode = $(if ($kind -eq 'doc') { $want } else { '' }); Block = ''; AutoOk = $false }
        $st.ImagePaths[$id] = $file
        $both = ($possible -contains 'photo') -and ($possible -contains 'doc') -and $kind -eq 'photo'
        [void]$st.Extra.Add([ordered]@{
            id = $id; name = $visit.Name; visitDate = $display; code = $forCode; tooth = (Get-ForCodeTooth $forCode $lines); via = "人工選的檔案（當作$label，掛在 $forCode）"; confidence = 'high'
            source = $file; status = "這張是人工指定的，沒有經過程式比對。$(if ($both) { '這次就診同時需要口內照片和記錄表，相機的照片先當口內照片；如果是記錄表，請按「有誤」。' })"; manual = $true
            photo = ('data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath $file))
        })
        $added++
    }
    $st.ValidIds = [string[]]@($script:Manifest.Keys)
    $st.DynVersion = 1 + [int]$st.DynVersion
    $st.PickMessage = "已加入 $added 個檔案並標成「確認」，按右上角的上傳才會寫入 Cooper。$(if ($skipped.Count) { '沒有加入：' + ($skipped -join '、') })"
    Write-Host ("人工選檔：{0} 第{1}次，加入 {2} 個" -f $visit.Name, $visitNo, $added)
}

# ---- 翻轉／旋轉 from the viewer ----
$onEdit = {
    param($req)
    $st = $script:Server.State; $id = [string]$req.id; $m = $script:Manifest[$id]
    if (-not $m -or $m.Kind -eq 'history') { return }
    if (@($st.Items | Where-Object { $_.id -eq $id -and $_.state -eq 'ok' }).Count) { $st.PickMessage = '這張已經上傳了，要調整請先按「撤回」。'; return }
    $prev = $st.Edits[$id]
    if ([string]$req.op -like 'code:*') {
        # Move the film to another X-ray line ticked on this visit ("code:34002C@3646"); it is written with that line's 牙位.
        $code, $tooth = ([string]$req.op).Substring(5) -split '@', 2
        $opt = @($m.CodeOptions | Where-Object { $_.Code -eq $code -and ($null -eq $tooth -or $_.Tooth -eq $tooth) })[0]
        if (-not $opt) { $st.PickMessage = "這次就診沒有打勾 X 光的 $code，不能改掛。"; return }
        $m.ForCode = $code
        if ($m.PSObject.Properties['ForTooth']) { $m.ForTooth = $opt.Tooth } else { $m | Add-Member -NotePropertyName ForTooth -NotePropertyValue $opt.Tooth }
        $e = [ordered]@{ v = 1 + [int]$(if ($prev) { $prev.v }); edited = [bool]$(if ($prev) { $prev.edited }); code = $code; tooth = $opt.Tooth }
        if ($prev -and $prev.photo) { $e.photo = $prev.photo }
        $st.Edits[$id] = $e
        $st.DynVersion = 1 + [int]$st.DynVersion
        Write-Host ("改掛代碼：{0} → {1}（牙位 {2}）" -f (Split-Path $m.OrigFile -Leaf), $code, $opt.Tooth)
        return
    }
    if (-not $m.PSObject.Properties['OrigFile']) { $m | Add-Member -NotePropertyName OrigFile -NotePropertyValue $m.SourceFile }
    $dst = Get-EditedPath $id (Split-Path $m.OrigFile -Leaf)
    $isEdited = $true
    if ($req.op -eq 'reset') {
        if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force }
        $m.SourceFile = $m.OrigFile; $isEdited = $false
    } else {
        Edit-ReviewImage -Source $m.SourceFile -Destination $dst -Op $req.op
        $m.SourceFile = $dst
    }
    $st.ImagePaths[$id] = $m.SourceFile
    $st.Edits[$id] = [ordered]@{ photo = ('data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath $m.SourceFile)); v = 1 + [int]$(if ($prev) { $prev.v }); edited = $isEdited }
    if ($prev -and $prev.code) { $st.Edits[$id].code = $prev.code; $st.Edits[$id].tooth = $prev.tooth }
    $st.DynVersion = 1 + [int]$st.DynVersion
    Write-Host ("調整圖片方向：{0}（{1}）" -f (Split-Path $m.OrigFile -Leaf), @{ hflip = '左右翻轉'; vflip = '上下翻轉'; cw = '向右轉 90 度'; ccw = '向左轉 90 度'; reset = '還原' }[[string]$req.op])
}

# ---- settings panel: which AI service/model reads the photos and films ----
# The page never sees an API key: "輸入 API key" pops the entry window on this
# computer and the key goes straight into Windows Credential Manager.
$script:SettingsInfo = [ordered]@{ current = $null; providers = @(); models = [ordered]@{}; defaultModel = ''; message = ''; messageOk = $true; busy = $false }
# Fill the Claude model list and say what "預設模型" is before anyone asks
# (one quick call to the model list; skipped when there is no key yet).
try {
    if (Test-VisionApiKey 'claude') {
        $script:SettingsInfo.models['claude'] = @(Get-VisionModelList -Provider 'claude')
        $script:SettingsInfo.defaultModel = Get-VisionDefaultModel -Provider 'claude' -ModelList $script:SettingsInfo.models['claude']
    } else { $script:SettingsInfo.defaultModel = $script:AnthropicPreferredModel }
} catch { $script:SettingsInfo.defaultModel = $script:AnthropicPreferredModel }
function Publish-SettingsInfo {
    $cur = Get-VisionSettings
    $script:SettingsInfo.current = [ordered]@{ provider = $cur.Provider; model = $cur.Model }
    $script:SettingsInfo.providers = @($script:VisionProviders.Keys | ForEach-Object { [ordered]@{ id = $_; label = $script:VisionProviders[$_].Label; hasKey = (Test-VisionApiKey $_) } })
    $script:Server.State.SettingsJson = ($script:SettingsInfo | ConvertTo-Json -Depth 6 -Compress)
}
function Set-SettingsMessage([string]$Text, [bool]$Ok = $true, [bool]$Busy = $false) {
    $script:SettingsInfo.message = $Text; $script:SettingsInfo.messageOk = $Ok; $script:SettingsInfo.busy = $Busy
    Publish-SettingsInfo
}
function Update-SettingsModels([string]$Provider) {
    if (-not (Test-VisionApiKey $Provider)) { Set-SettingsMessage "還沒有輸入 $($script:VisionProviders[$Provider].Label) 的 API key。" $false; return }
    try {
        $list = @(Get-VisionModelList -Provider $Provider)
        $script:SettingsInfo.models[$Provider] = $list
        if ($Provider -eq 'claude') { $script:SettingsInfo.defaultModel = Get-VisionDefaultModel -Provider 'claude' -ModelList $list }
        Set-SettingsMessage "已載入 $($script:VisionProviders[$Provider].Label) 的模型清單（$($list.Count) 個）。清單不會標示哪些能看圖，選好後請按「測試這個模型」。"
    } catch { Set-SettingsMessage "載入模型清單失敗：$($_.Exception.Message)" $false }
}
$onSettings = {
    param($req)
    if (-not $script:VisionProviders.Contains($req.provider)) { Set-SettingsMessage "不認得的辨識服務：$($req.provider)" $false; return }
    $label = $script:VisionProviders[$req.provider].Label
    switch ($req.action) {
        'setkey' {
            Set-SettingsMessage "請在這台電腦上跳出的視窗輸入 $label 的 API key…" $true $true
            if (Request-VisionApiKey -Provider $req.provider) { Update-SettingsModels $req.provider } else { Set-SettingsMessage "沒有儲存 API key（已取消）。" $false }
        }
        'models' { Set-SettingsMessage "載入 $label 的模型清單中…" $true $true; Update-SettingsModels $req.provider }
        'test' {
            Set-SettingsMessage "測試 $label $($req.model) 能不能看圖…" $true $true
            if (-not (Test-VisionApiKey $req.provider)) { Set-SettingsMessage "還沒有輸入 $label 的 API key。" $false }
            else { $t = Test-VisionModel -Provider $req.provider -Model $req.model; Set-SettingsMessage "$label $($req.model)：$($t.Message)" $t.Ok }
        }
        'save' {
            if ($script:VisionProviders[$req.provider].Kind -ne 'anthropic' -and -not $req.model) { Set-SettingsMessage "請先選一個模型再儲存。" $false }
            else { Set-VisionSettings -Provider $req.provider -Model $req.model; Set-SettingsMessage "已儲存：之後用 $label $(if ($req.model) { $req.model } else { "預設模型（目前是 $($script:SettingsInfo.defaultModel)）" }) 辨識。這次已經辨識完的結果不會重跑，下次執行開始生效。" }
        }
        default { Set-SettingsMessage "不認得的設定動作。" $false }
    }
}
Publish-SettingsInfo

# ---- automatic upload (off by default) ----
$auto = [bool]$AutoUpload
$settingsPath = "$PSScriptRoot\attachment_settings.json"
if (-not $auto -and (Test-Path -LiteralPath $settingsPath)) {
    try { $auto = [bool]([IO.File]::ReadAllText($settingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json).autoUpload } catch { Write-Host "attachment_settings.json 讀不懂，當作沒有開啟自動上傳。" -ForegroundColor Yellow }
}
# P3601C 考評表 (self_eval.ps1, $script:EvalAuto above): the ones whose visit is in Cooper's list go in now.
$evalAuto = $script:EvalAuto
$evalIds = @(if ($evalAuto) { $script:Manifest.Keys | Where-Object { $_ -match '_e\d+$' -and $script:Manifest[$_].Kind -eq 'doc' -and -not $script:Manifest[$_].Block } | Sort-Object })
# The rest wait for the list: checked every 30 seconds while this window is open
# (only when E_rc11 has been written since the last look), and uploaded once their
# visit is in it -- before 2026-12-02 they were only mentioned in this window and
# never tried again (the 115/12/01 visit found at 11:45, its list made at 15:48).
$script:EvalListStamp = $null
$onIdle = {
    if (-not $script:EvalAuto -or $script:Server.State.Phase -in 'queued', 'running') { return }
    $held = @(Get-BlockedEvalIds)
    if ($held.Count -eq 0) { return }
    $stamp = (Get-Item -LiteralPath (Join-Path $script:CooperDataRoot 'E_rc11.DBF')).LastWriteTimeUtc
    if ($stamp -eq $script:EvalListStamp) { return }
    $script:EvalListStamp = $stamp
    $want = [System.Collections.Generic.HashSet[string]]::new([string[]]@($held | ForEach-Object { $m = $script:Manifest[$_]; "$($m.PatientId)|$([int]$m.VisitNo)" }))
    $listed = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $want)) { [void]$listed.Add("$($r[0].Trim())|$([int]$r[1])") }
    $ready = @($held | Where-Object { $m = $script:Manifest[$_]; $listed.Contains("$($m.PatientId)|$([int]$m.VisitNo)") })
    if ($ready.Count -eq 0) { return }
    Write-Host ("`nCooper 上傳清單出現了：自動補附 P3601C 考評表 {0} 張" -f $ready.Count) -ForegroundColor Cyan
    $script:Server.State.Phase = 'running'; $script:AutoRun = $true
    try { & $onUpload $ready } catch { $script:Server.State.Message = "自動補附考評表時發生錯誤：$($_.Exception.Message)" } finally { $script:AutoRun = $false; $script:Server.State.Phase = 'done' }
}
if ($evalAuto) {
    $evalBlocked = @(Get-BlockedEvalIds).Count
    if ($evalBlocked) { Write-Host "[提醒] 有 $evalBlocked 張 P3601C 考評表還不能附上（那次就診不在 Cooper 的上傳清單裡）：在 Cooper 對那一天執行「1.資料轉入選取」，這個視窗開著就會自動補附。" }
}
if ($auto -or $evalIds.Count -gt 0) {
    $autoIds = @(@(if ($auto) { $script:Manifest.Keys | Where-Object { $script:Manifest[$_].AutoOk -and -not $script:Manifest[$_].Block } }) + $evalIds | Sort-Object -Unique)
    if ($auto) { Write-Host ("`n自動上傳：{0} 項（X 光片，以及通過第二道身分核對的照片）" -f ($autoIds.Count - $evalIds.Count)) -ForegroundColor Cyan }
    if ($evalIds.Count) { Write-Host ("`nP3601C 考評表自動附上：{0} 張（{1} 次就診），不用逐張確認" -f $evalIds.Count, @($evalIds | ForEach-Object { $_.Substring(0, 21) } | Select-Object -Unique).Count) -ForegroundColor Cyan }
    if ($autoIds.Count -gt 0) {
        $script:Server.State.Phase = 'running'
        $script:AutoRun = $true
        try { & $onUpload $autoIds } catch { $script:Server.State.Message = "自動上傳發生錯誤：$($_.Exception.Message)" } finally { $script:AutoRun = $false }
        $script:Server.State.Phase = 'done'
    } else { Update-ReviewGaps; Update-ReviewHistory }
} else {
    Update-ReviewGaps
    Update-ReviewHistory
}

Write-Host "`n審核頁面已就緒。$(if ($auto) { '已自動上傳的請掃過一遍，有錯按「撤回」；其餘' } elseif ($evalIds.Count) { 'P3601C 考評表已經自動附上（在頁面最上面，有錯可以按「撤回」）；其餘' } else { '' })逐筆確認後按「上傳已確認的項目到 Cooper」。期間請不要關這個視窗；全部做完後關閉視窗就結束。" -ForegroundColor Cyan
if ($SimulateUpload) { Write-Host "目前是模擬模式（-SimulateUpload）：不會寫入 Cooper。" -ForegroundColor Yellow }
if (-not $NoAutoOpen) { Start-Process $script:Server.Url }
Wait-ReviewUploads -Server $script:Server -OnUpload $onUpload -OnUndo $onUndo -OnSettings $onSettings -OnPick $onPick -OnEdit $onEdit -OnIdle $onIdle
