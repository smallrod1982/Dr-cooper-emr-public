# xray_photo_match.ps1
# For visits in the given date range that need an attachment (Cooper's
# OPERASMC.DBF 內含X光/檢附X光 flags) and were triggered by a code whose
# real evidence is a same-day clinic photo rather than an X-ray --
# 90012C (rubber dam) and, since 2026-12-02, P7102C (teeth with plaque
# disclosing stain; nhi_rules.ps1 $photoEvidenceCodes), see memory
# project-xray-evidence-rules -- this finds the matching shot group from
# the camera NAS, identifies who's in it via photo_identify.ps1, and
# feeds the results into the existing review tool (build_review_tool.ps1)
# for a human to confirm before anything gets attached in Cooper.
#
# Visits already covered by xray_export.ps1 (periapical/panoramic) are
# a different evidence type entirely and are not touched here -- this
# script only looks at the photo-code subset. A visit with both codes is
# searched once for each: each code gets a photo of its own.

param(
    [Parameter(Mandatory)][datetime]$StartDate,
    [Parameter(Mandatory)][datetime]$EndDate,
    # Return @{ Matches; Missing } to the caller instead of building and
    # opening the review page (run_attachment_review.ps1 builds one page for
    # films and photos together).
    [switch]$PassThru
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
. "$PSScriptRoot\progress_web_ui.ps1"

# Billing codes whose required evidence is a same-day clinic photo, not
# an X-ray -- per the user's own NHI documentation practice (memory
# project-xray-evidence-rules). Only these trigger this script's path;
# any other "needs attachment" code is out of scope here by design (see
# that memory's "How to apply" note -- unrecognized codes should be
# flagged for manual review, never guessed).
# (nhi_rules.ps1). P7102C takes only a photo the AI saw the stain on.
$script:PhotoEvidenceCodes = $photoEvidenceCodes
$script:StainCodes = @('P7102C')

function Roc7-ToYmd([string]$roc) {
    $roc = $roc.Trim()
    if ($roc.Length -ne 7) { return $null }
    $y = [int]$roc.Substring(0,3) + 1911
    return ("{0:D4}{1}" -f $y, $roc.Substring(3,4))
}
function Key($pid_, $visitNo) { "$($pid_.Trim())|$([int]$visitNo)" }

function Map-Confidence([string]$c) {
    switch ($c) {
        'high'   { return 'high' }
        'medium' { return 'mid' }
        'low'    { return 'low' }
        default  { return 'low' }
    }
}

$rocStart = ConvertTo-RocDateString $StartDate
$rocEnd   = ConvertTo-RocDateString $EndDate
Write-Host "range: $rocStart ~ $rocEnd"

$visitRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), @('病歷編號','就診次數','就診日期','醫師代號'), '就診日期', $rocStart, $rocEnd, $null, $null)
Write-Host "operate rows: $($visitRows.Count)"
$visitKeys = [System.Collections.Generic.HashSet[string]]::new()
$visitByKey = @{}
foreach ($row in $visitRows) { $k = Key $row[0] $row[1]; [void]$visitKeys.Add($k); $visitByKey[$k] = [pscustomobject]@{ 病歷編號=$row[0]; 就診次數=$row[1]; 就診日期=$row[2]; 醫師代號=$row[3] } }

$opRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'op_opasm.DBF'), @('病歷編號','就診次數','處置代號'), $null, $null, $null, @('病歷編號','就診次數'), $visitKeys)
Write-Host "op_opasm rows: $($opRows.Count)"
$codesByVisit = @{}
foreach ($o in $opRows) {
    $k = Key $o[0] $o[1]
    if (-not $codesByVisit.ContainsKey($k)) { $codesByVisit[$k] = New-Object System.Collections.Generic.List[string] }
    [void]$codesByVisit[$k].Add($o[2].Trim())
}

$rules = Read-Dbf -Path (Join-Path $script:Site.CooperRoot 'OPERASMC.DBF')
$needsXrayCode = @{}
foreach ($r in $rules) { $needsXrayCode[$r.醫令編號.Trim()] = ($r.'內含Ｘ光' -eq 'Y') -or ($r.'檢附Ｘ光' -eq 'Y') }

# Visits that need an attachment AND were triggered (at least in part)
# by a photo-evidence code. P7102C counts by itself: Cooper's OPERASMC does
# not flag it for an X-ray, its upload-list line ticks 附件.
$photoVisitKeys = [System.Collections.Generic.HashSet[string]]::new()
$photoCodesByVisit = @{}
foreach ($k in $codesByVisit.Keys) {
    $codes = $codesByVisit[$k]
    $needsXray = $false
    foreach ($c in $codes) { if ($needsXrayCode.ContainsKey($c) -and $needsXrayCode[$c]) { $needsXray = $true } }
    $want = @($script:PhotoEvidenceCodes | Where-Object { $codes -contains $_ -and ($needsXray -or $_ -in $script:StainCodes) })
    if ($want.Count) { [void]$photoVisitKeys.Add($k); $photoCodesByVisit[$k] = $want }
}
Write-Host "photo-evidence visit keys: $($photoVisitKeys.Count)"

$rcRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'e2_data\E_rc13.DBF'), @('病歷編號','就診次數','檔名'), $null, $null, $null, @('病歷編號','就診次數'), $photoVisitKeys)
# Still needs a photo while it has fewer attachments than its codes call for
# (nhi_rules.ps1) -- a visit that also needs films must not drop out of the
# photo search just because a film has been attached.
$attachCount = @{}
# File names already attached to one of these visits in Cooper (upper-cased, the
# way E_rc13 keeps them): such a photo is somebody's already and is not offered
# to the other visits of the day as a candidate (see "claimed" below).
$attachedFiles = [System.Collections.Generic.HashSet[string]]::new()
foreach ($r in $rcRows) { $k = Key $r[0] $r[1]; $attachCount[$k] = 1 + [int]$attachCount[$k]; [void]$attachedFiles.Add($r[2].Trim().ToUpper()) }

$missingKeys = $photoVisitKeys | Where-Object { [int]$attachCount[$_] -lt (Get-RequiredEvidence -Codes @($codesByVisit[$_])).Total }
$missingVisits = foreach ($k in $missingKeys) { $visitByKey[$k] | Add-Member -NotePropertyName PhotoCodes -NotePropertyValue $photoCodesByVisit[$k] -Force -PassThru }
Write-Host "visits still needing a photo: $(($missingVisits | Measure-Object).Count)"

if (-not $missingVisits -or ($missingVisits | Measure-Object).Count -eq 0) {
    Write-Host "沒有需要處理的項目。"
    if ($PassThru) { return [pscustomobject]@{ Matches = @(); Missing = @() } }
    return
}

# Inside the full run (run_attachment_review.ps1 sets DRCOOPER_REVIEW_URL) the
# launcher window shows the progress and the review page opens by itself at
# the end, so this step's own page is not opened: it looked like a dead end.
$reviewUrl = [string]$env:DRCOOPER_REVIEW_URL
Start-ProgressWebUI -Title "$($script:PhotoEvidenceCodes -join '／') 照片比對 $($StartDate.ToString('yyyy/MM/dd'))~$($EndDate.ToString('yyyy/MM/dd'))" -NoBrowser:([bool]$reviewUrl)
Set-ProgressStatus -Total (($missingVisits | Measure-Object).Count)

$patientIds = $missingVisits | Select-Object -ExpandProperty 病歷編號 -Unique
$idsL = [System.Collections.Generic.HashSet[string]]::new([string[]]($patientIds | ForEach-Object { $_.Trim() }))
$patientRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), @('病歷編號','病患姓名','出生日期','身份證號'), $null, $null, $null, @('病歷編號'), $idsL)
$patientById = @{}
foreach ($row in $patientRows) { $patientById[$row[0].Trim()] = [pscustomobject]@{ 病歷編號=$row[0]; 病患姓名=$row[1]; 出生日期=$row[2]; 身份證號=$row[3] } }

# Group by visit date so each date's shot groups are scanned and OCR'd
# only once, however many missing visits share that date.
$visitsByDate = $missingVisits | Group-Object 就診日期

$matches = New-Object System.Collections.Generic.List[object]
$missing = New-Object System.Collections.Generic.List[object]
$i = 0
$total = ($missingVisits | Measure-Object).Count
foreach ($dateGroup in $visitsByDate) {
    $rocDate = $dateGroup.Name
    $ymd = Roc7-ToYmd $rocDate
    $date = [datetime]::ParseExact($ymd, 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
    $dateDisplay = $date.ToString('yyyy/MM/dd')

    $shots = Get-CameraShotsByDate -Date $date
    $si = 0; $shotCount = @($shots).Count; $groupCount = @($dateGroup.Group).Count
    $candidates = foreach ($s in $shots) {
        # For the launcher's progress bar: reading a day's photos is the slow
        # part, so it moves within the day's share of the visits. Fields: step,
        # done, total (both x100), then the text to show.
        if ($env:DRCOOPER_PROGRESS) { Write-Host ("##progress 2 {0} {1} {2} 的照片 {3}／{4} 組" -f [int]($i * 100 + $groupCount * 100 * $si / [Math]::Max(1, $shotCount)), ($total * 100), $date.ToString('MM/dd'), ($si + 1), $shotCount) }
        $si++
        # Remembered per file (photo_cache.json): a photo already read on an
        # earlier run costs no AI call this time.
        $identity = Get-PhotoPatientIdentityCached -ImagePath $s.Files[0]
        [pscustomobject]@{ Shot = $s; Identity = $identity }
    }

    # ---- photos that are already somebody else's (2026-11-29) ----
    # A visit with no exact name match used to get the day's first shot groups
    # as candidates whoever they showed; in the week of 11/21-11/27 that listed
    # 7 photos as 17 items, 3 of them photos whose card name was exactly
    # another patient's of the same day. One photo is one patient's, so a shot
    # group is "claimed" and not offered to the other visits when
    #   - the name read off its card is exactly the name of another of the
    #     day's visits handled here (that visit gets it as its exact match), or
    #   - one of its files is already attached to a visit in Cooper.
    # The assistant can still attach any photo by hand (自己選檔案).
    $dayNames = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($v in $dateGroup.Group) { $p = $patientById[$v.病歷編號.Trim()]; if ($p -and $p.病患姓名.Trim()) { [void]$dayNames.Add($p.病患姓名.Trim()) } }
    $isClaimed = {
        param($c)
        $read = ([string]$c.Identity.Name).Trim()
        if ($read -and $dayNames.Contains($read)) { return $true }
        foreach ($f in @($c.Shot.Files)) { if ($attachedFiles.Contains((Split-Path $f -Leaf).ToUpper())) { return $true } }
        return $false
    }

    # P7102C wants the stained teeth: readings made before the AI was asked
    # about the stain (prompt version 3) are read once more -- only the day's
    # intraoral photos, and only on a day with a P7102C visit.
    $stainDay = @($dateGroup.Group | Where-Object { @($_.PhotoCodes | Where-Object { $_ -in $script:StainCodes }).Count }).Count -gt 0
    if ($stainDay) {
        foreach ($c in @($candidates)) {
            if ($c.Identity.IsIntraoral -ne $false -and -not $c.Identity.NoAi -and $c.Identity.FromCache -and [int]$c.Identity.PromptVersion -lt 3) {
                $c.Identity = Get-PhotoPatientIdentityCached -ImagePath $c.Shot.Files[0] -Fresh
            }
        }
    }

    foreach ($v in $dateGroup.Group) {
        $i++
        $pid_ = $v.病歷編號.Trim()
        $pt = $patientById[$pid_]
        $name = if ($pt) { $pt.病患姓名.Trim() } else { $pid_ }
        $visitNo = [int]$v.就診次數
        Write-Host ("[{0}/{1}] {2} ({3}) {4} 第{5}次 ..." -f $i, $total, $name, $pid_, $dateDisplay, $visitNo)
        Set-ProgressStatus -Current $i -Message "$name ($pid_) $dateDisplay 第$visitNo次 ..."
        foreach ($code in @($v.PhotoCodes)) {
        # 90012C keeps the ids it always had; another code's items carry its code ("..._P7102C").
        $baseId = "{0}_{1}_{2:D3}" -f $pid_, $rocDate, $visitNo
        if ($code -ne '90012C') { $baseId += "_$code" }
        $isStain = $code -in $script:StainCodes
        $what = $(if ($isStain) { '塗牙菌斑顯示劑的口內照片' } else { '口內照片' })
        # A photo fits the code: intraoral, and for P7102C stained (not known = still offered to a person).
        $fits = { param($c) ($c.Identity.IsIntraoral -ne $false) -and (-not $isStain -or $c.Identity.PlaqueStained -ne $false) }

        if (-not $candidates -or $candidates.Count -eq 0) {
            $missing.Add([pscustomobject]@{ Id=$baseId; Name=$name; VisitDate=$dateDisplay; Code=$code; Note="$dateDisplay 相機資料夾沒有任何照片，請確認是否忘記拍照或照片存在別處。" })
            Add-ProgressMissingRow -Columns ([ordered]@{ 姓名=$name; 病歷號=$pid_; 就診日期=$dateDisplay; 原因='當天相機資料夾沒有照片' })
            Add-ProgressResultRow -Columns ([ordered]@{ 就診日期=$dateDisplay; 姓名=$name; 申報處置=$code; 是否已上傳X光片或照片='❌ 未上傳（找不到照片）' })
            continue
        }

        # 90012C next to P7102C on one visit: the unstained photo first, the stained one is P7102C's.
        $exact = @($candidates | Where-Object { $_.Identity.Name -and ($_.Identity.Name.Trim() -eq $name.Trim()) -and (& $fits $_) } | Sort-Object { if (-not $isStain -and $_.Identity.PlaqueStained -eq $true) { 1 } else { 0 } })
        if ($exact.Count -ge 1) {
            $c = $exact[0]
            # Second check before a photo may be uploaded without a person
            # looking at it: the ID number or birth date read off the NHI card
            # must also equal the patient record's. A name alone can be a
            # namesake or a misread character. Neither value is shown on the
            # page. Readings remembered before the cache kept these two values
            # are read once more, which also brings the cache up to date.
            if ($c.Identity.FromCache -and -not $c.Identity.HasIdentityFields) {
                $live = Get-PhotoPatientIdentityCached -ImagePath $c.Shot.Files[0] -Fresh
                if ($live.Name -and $live.Name.Trim() -eq $name.Trim()) { $c.Identity = $live }
            }
            $recId = if ($pt) { $pt.身份證號.Trim().ToUpper() } else { '' }
            $recBirth = if ($pt) { $pt.出生日期.Trim() } else { '' }
            $cardId = ([string]$c.Identity.IdNumber).Trim().ToUpper()
            $cardBirth = ([string]$c.Identity.BirthDate) -replace '\D', ''
            if ($cardBirth) { $cardBirth = $cardBirth.PadLeft(7, '0') }
            $idOk = [bool]($recId -and $cardId -and $cardId -eq $recId)
            $birthOk = [bool]($recBirth -and $cardBirth -and $cardBirth -eq $recBirth)
            $conflict = [bool](($recId -and $cardId -and -not $idOk) -or ($recBirth -and $cardBirth -and -not $birthOk))
            $verified = ($exact.Count -eq 1) -and ($c.Identity.IsIntraoral -eq $true) -and (-not $isStain -or $c.Identity.PlaqueStained -eq $true) -and ($idOk -or $birthOk) -and -not $conflict
            $second = if ($conflict) { '⚠ 第二道核對不符：健保卡上的身分證字號或生日跟病歷資料不一樣，請仔細確認是不是同名的別人。' }
                      elseif ($exact.Count -gt 1) { '第二道核對未通過：當天有不只一組照片讀到這個姓名。' }
                      elseif ($idOk -and $birthOk) { '第二道核對通過：身分證字號、生日都跟病歷相符。' }
                      elseif ($idOk) { '第二道核對通過：身分證字號跟病歷相符。' }
                      elseif ($birthOk) { '第二道核對通過：生日跟病歷相符。' }
                      else { '第二道核對未通過：健保卡上讀不到身分證字號或生日。' }
            if ($verified -eq $false -and ($idOk -or $birthOk) -and $c.Identity.IsIntraoral -ne $true) { $second = '第二道核對未通過：無法確定這張是口內照片。' }
            elseif ($verified -eq $false -and ($idOk -or $birthOk) -and $isStain -and $c.Identity.PlaqueStained -ne $true) { $second = '第二道核對未通過：無法確定牙齒上有塗牙菌斑顯示劑。' }
            $matches.Add([pscustomobject]@{
                Id = $baseId; Name = $name; VisitDate = $dateDisplay; Code = $code
                Via = "NAS照片 OCR 姓名與病患姓名完全相符$(if ($isStain) { '（AI 看到牙菌斑顯示劑染色）' })"
                Confidence = $(if ($conflict) { 'low' } else { Map-Confidence $c.Identity.Confidence })
                Source = $c.Shot.Files[0]
                Status = "辨識備註：$($c.Identity.Note)　$second"
                PhotoPath = $c.Shot.Files[0]
                IdentityVerified = [bool]$verified
            })
            Add-ProgressResultRow -Columns ([ordered]@{ 就診日期=$dateDisplay; 姓名=$name; 申報處置=$code; 是否已上傳X光片或照片="✅ 已配對（信心：$($c.Identity.Confidence)），待審核頁面確認後上傳" })
        } else {
            # No exact name match -- surface every shot group taken that
            # day as a candidate (capped) so a human can still visually
            # pick the right one by comparing the thumbnail and OCR'd
            # name, rather than silently dropping the visit. Shots the
            # model flagged as not actually intraoral (lab/technician
            # work orders, a bare NHI card, etc.) are never valid 90012C
            # evidence per the clinic's own rule, so they're dropped
            # here rather than shown as low-confidence options.
            # Without an API key nothing was read, so every shot group of the
            # day is equally likely: list more of them (in shooting order).
            $intraoralAll = @($candidates | Where-Object { & $fits $_ })
            # This visit had no exact match, so a photo carrying one of the day's
            # names is another patient's: leave it (and photos already in Cooper) out.
            $intraoralCandidates = @($intraoralAll | Where-Object { -not (& $isClaimed $_) })
            $noAiDay = @($candidates | Where-Object { $_.Identity.NoAi }).Count -gt 0
            $capped = @($intraoralCandidates | Select-Object -First $(if ($noAiDay) { 15 } else { 5 }))
            if ($capped.Count -eq 0 -and $intraoralAll.Count -gt 0) {
                $missing.Add([pscustomobject]@{ Id=$baseId; Name=$name; VisitDate=$dateDisplay; Code=$code; Note="$dateDisplay 相機資料夾裡的$what（$($intraoralAll.Count) 組）都是別的病患的：健保卡姓名是當天另一位病患，或已經附在別的就診。沒有可用的候選，請確認是否忘記拍照；如果其實有，請在最下面的缺件表按「自己選檔案」。" })
                Add-ProgressMissingRow -Columns ([ordered]@{ 姓名=$name; 病歷號=$pid_; 就診日期=$dateDisplay; 原因='當天的口內照片都是別的病患的' })
                Add-ProgressResultRow -Columns ([ordered]@{ 就診日期=$dateDisplay; 姓名=$name; 申報處置=$code; 是否已上傳X光片或照片="❌ 未上傳（當天的$what都是別的病患的）" })
                continue
            }
            if ($capped.Count -eq 0) {
                $missing.Add([pscustomobject]@{ Id=$baseId; Name=$name; VisitDate=$dateDisplay; Code=$code; Note="$dateDisplay 相機資料夾裡的照片都不是$what$(if ($isStain) { '（AI 沒有看到牙菌斑顯示劑的染色）' } else { '（例如技工單、純健保卡）' })，沒有可用的候選，請確認是否忘記拍照或照片存在別處。" })
                Add-ProgressMissingRow -Columns ([ordered]@{ 姓名=$name; 病歷號=$pid_; 就診日期=$dateDisplay; 原因="當天相機資料夾沒有$what" })
                Add-ProgressResultRow -Columns ([ordered]@{ 就診日期=$dateDisplay; 姓名=$name; 申報處置=$code; 是否已上傳X光片或照片="❌ 未上傳（找不到$what）" })
                continue
            }
            $gi = 0
            foreach ($c in $capped) {
                $gi++
                $ocrName = if ($c.Identity.Name) { $c.Identity.Name } else { '(無法辨識)' }
                $matches.Add([pscustomobject]@{
                    Id = "${baseId}_g$gi"; Name = $name; VisitDate = $dateDisplay; Code = $code
                    Via = $(if ($c.Identity.NoAi) { "沒有 AI 辨識：當天第 $gi 組照片，請看健保卡姓名人工比對" } else { "姓名不符，請人工比對（OCR讀到：$ocrName）$(if ($isStain) { $(if ($c.Identity.PlaqueStained -eq $true) { '，AI 看到牙菌斑顯示劑染色' } else { '，AI 不確定有沒有染色' }) })" })
                    Confidence = 'low'
                    Source = $c.Shot.Files[0]
                    Status = "辨識備註：$($c.Identity.Note)"
                    PhotoPath = $c.Shot.Files[0]
                })
            }
            Add-ProgressResultRow -Columns ([ordered]@{ 就診日期=$dateDisplay; 姓名=$name; 申報處置=$code; 是否已上傳X光片或照片="⚠️ 待確認（$(if ($noAiDay) { '沒有 AI 辨識' } else { '姓名不符' })，$($capped.Count)個候選，未上傳）" })
        }
        }
    }
}

Write-Host "`n=== 完成 ==="
Write-Host ("配對/候選項目: {0}" -f $matches.Count)
Write-Host ("完全找不到照片: {0}" -f $missing.Count)
Write-Host ("AI 辨識：這次實際送出 {0} 張，沿用之前的辨識紀錄 {1} 張" -f $script:PhotoAiCalls, $script:PhotoCacheHits)
if ($script:PhotoNoAi) { Write-Host ("沒有 AI 辨識（沒有 API key）：{0} 組照片列為候選，請在審核頁面人工比對" -f $script:PhotoNoAi) -ForegroundColor Yellow }

$summary = "完成：共 $total 筆看診，$($matches.Count) 個配對/候選項目，$($missing.Count) 筆完全找不到照片"
if ($reviewUrl) { Complete-ProgressWebUI -Summary $summary -Next '這頁只是「口內照片」這一步的結果。程式接著找記錄表照片，全部做完會自動開啟審核頁面，在那裡逐張確認、按上傳（進度看「健保附件工具」視窗）。' -NextUrl $reviewUrl }
else { Complete-ProgressWebUI -Summary $summary -Next '這是單獨執行的照片比對。要確認、上傳，請用「健保附件工具」按「開始找片，開啟審核頁面」。' }

if ($PassThru) { return [pscustomobject]@{ Matches = $matches.ToArray(); Missing = $missing.ToArray() } }
New-ReviewToolHtml -Matches $matches -Missing $missing -Check @()
