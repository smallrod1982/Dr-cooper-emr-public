# nhi_rules.ps1
# The clinic's evidence rules per billing code (see README "NHI 證明規則"),
# in one place so the exporter and the "what is still missing" list agree.
# Dot-source it; the variables land in the caller's scope.

# A periapical film, or failing that any panoramic film. 92092C and 91016C
# added 2026-11-28 on the clinic's word ("pa film, pano film ok"); 91016C
# needs two record sheets as well, see $docTypesByCode.
$panoOkCodes = @('92014C', '92015C', '92016C', '92092C', '91016C')
$periapicalCodes = @('34001C', '34002C')          # must be a periapical film

# 去除鑄造牙冠 / 去除釘柱 / 前齒根尖切除術 (clinic, 2026-11-28): a film from
# before and a film from after the procedure; each may be periapical or
# panoramic. 「術前術後照」 means X-ray films, not camera photos (confirmed
# by the clinic 2026-11-28; the 14 such visits in Aug-Nov 2026 all have two
# films attached).
$prePostFilmCodes = @('90007C', '90008C', '92030C')

# 齒齦下刮除術－局部 (clinic, 2026-11-28): a panoramic film (an earlier one
# will do) plus the pocket-depth record.
$panoRequiredCodes = @('91008C')
# 牙周病支持性治療 91018C: only where the clinic turned on site.olderFilms (the third
# clinic, 2026-12-25; 26 of its 31 visits in Nov 2026 carry an earlier panoramic).
if (-not $script:Site) { . "$PSScriptRoot\site_config.ps1" }
if ($script:Site.OlderFilms) { $panoRequiredCodes += '91018C' }

# Root-canal family (README "90015C 跟 90001C 家族的術前/術後規則", confirmed
# with the clinic 2026-11-27): 90015C billed alone needs the pre-op film; a
# completion code billed alone needs the post-op film; both billed on the same
# visit need both films attached at that one visit.
$rootCanalPreOpCode = '90015C'
$rootCanalPostOpCodes = @('90001C', '90002C', '90003C', '90019C', '90020C', '90016C', '90018C')

# 難症特別處理（README「難症特別處理」，2026-11-27 使用者確認診所有在用，
# 通常跟完成代碼同一天一起申報）：90091C~94C 需術前+術後各一張；
# 90095C~97C 需術前+術中（插針）+術後各一張。
$difficultCase2FilmCodes = @('90091C', '90092C', '90093C', '90094C')
$difficultCase3FilmCodes = @('90095C', '90096C', '90097C')

$periapicalOnlyCodes = $periapicalCodes + @($rootCanalPreOpCode) + $rootCanalPostOpCodes + $difficultCase2FilmCodes + $difficultCase3FilmCodes

# Evidence is a same-day intraoral photo, not a film. 90012C: the rubber dam.
# P7102C (the clinic, 2026-12-02: 「P7102C 要附上口內塗牙菌斑的照片」): the
# teeth with plaque disclosing agent on them. Cooper ticks 附件 on its line, not
# X 光 (all 86 P7102C lines 115/06-12/01). Each code is one photo of its own.
$photoEvidenceCodes = @('90012C', 'P7102C')
$photoLabelByCode = @{ '90012C' = '口內照片'; 'P7102C' = '塗牙菌斑顯示劑的口內照片' }

# The claim itself includes a panoramic film taken at that visit (Cooper's own
# text: 「感染管制環口全景X光片診察費含齒顎全景X光*1」), so the evidence is
# that day's panoramic film. Found 2026-11-28 while checking Sep-Oct records:
# 152 visits in two months, more than any code except 90012C.
$sameDayPanoCodes = @('00315C')

# 牙周病統合治療 (README「牙周病統合治療的檢附文件與填表工具」). Every
# stage is claimed with the pre-treatment full-mouth X-ray: from age 31 a panoramic
# film is enough (user, 2026-11-28); under 31 it has to be full-mouth
# periapicals. The clinic's habit (2026-11-28): stage 1 (91021C) gets the
# X-ray only. Stage 2 (91022C) gets the panoramic film plus the three
# stage-1 sheets -- consent sheet, periodontal chart, plaque record. Stage 3
# (91023C) gets the X-ray, consent sheet, periodontal chart and plaque
# record, four images together.
$perioXrayCodes = @('91021C', '91022C', '91023C')
$perioPanoMinAge = 31
# The X-ray for these (clinic, 2026-11-28): the full-mouth periapical set
# ("14 張根尖片的片套", Dimaxis template "14 Image FMX") when the patient has
# one, otherwise the panoramic film. Only a set taken on or before the visit
# and within this many days counts as the pre-treatment X-ray (some patients'
# only set is from 2013).
$perioFmxMaxAgeDays = 365

# Paper record sheets a code needs, by the type photo_identify.ps1 gives a
# photographed sheet. Staff photograph them with the clinic camera and leave
# them in the camera folder un-renamed; doc_photo_match.ps1 finds them.
$docTypesByCode = @{
    '91022C' = @('perio_consent', 'perio_chart', 'plaque_record')
    '91023C' = @('perio_consent', 'perio_chart', 'plaque_record')
    '91008C' = @('perio_chart')
    '91016C' = @('plaque_record', 'perio_chart')
    # The clinic, 2026-12-02: 「91018C 要附上牙周囊袋檢查表」, then 「91018C 牙菌斑
    # 表格也要」. Cooper does not flag it at all; of its 163 visits 115/06-12/01,
    # 93 carry two images (renamed photos -- these two sheets), 62 none.
    # 2026-12-09: 「牙周填表頁面做出來的表單也要給91018C使用 ... 一年內申報91018C可以自動附件
    # 上去」 -- the sheets of the patient's 91021C-23C course serve for a year
    # (perio_data.ps1 Get-PerioReusableSheets, doc_photo_match.ps1).
    '91018C' = @('perio_chart', 'plaque_record')
}
$docTypeLabel = @{ perio_consent = '基本資料／確認單'; perio_chart = '牙周病檢查（囊袋深度）記錄表'; plaque_record = '牙菌斑控制記錄表' }

function Get-RequiredDocTypes {
    param([string[]]$Codes)
    $types = New-Object System.Collections.ArrayList
    foreach ($c in $Codes) { if ($docTypesByCode.ContainsKey($c)) { foreach ($t in $docTypesByCode[$c]) { if (-not $types.Contains($t)) { [void]$types.Add($t) } } } }
    return $types.ToArray()
}

# Every code these rules ask a film for. Cooper's own table (OPERASMC.DBF)
# does not flag all of them -- 92092C, 91016C and the three perio codes are
# not in it at all (checked 2026-11-28) -- so "does this visit need
# evidence" is Cooper's flag OR one of these.
$filmRuleCodes = $panoOkCodes + $periapicalCodes + @($rootCanalPreOpCode) + $rootCanalPostOpCodes + $difficultCase2FilmCodes + $difficultCase3FilmCodes + $prePostFilmCodes + $panoRequiredCodes + $sameDayPanoCodes + $perioXrayCodes
$evidenceRuleCodes = $filmRuleCodes + $photoEvidenceCodes + @($docTypesByCode.Keys)

# Which treatment line a film is attached under, most specific first.
$filmCodePriority = @($rootCanalPreOpCode) + $rootCanalPostOpCodes + $difficultCase3FilmCodes + $difficultCase2FilmCodes + $prePostFilmCodes + $periapicalCodes + $panoRequiredCodes + $panoOkCodes + $perioXrayCodes

# How many films / photos a visit with these codes needs. A visit that is
# flagged as needing an attachment but matches no rule here counts as 1 film.
# -PeriapicalQty: the 總量 Cooper's upload list (E_rc12) bills for 34001C/34002C
# on this visit -- that many films (2026-12-02: one visit billed 34001C x1 and
# 34002C x2, and one attached film used to count as enough).
function Get-RequiredEvidence {
    param([string[]]$Codes, [int]$PeriapicalQty = 0)
    $hasPre = $Codes -contains $rootCanalPreOpCode
    $hasPost = @($Codes | Where-Object { $_ -in $rootCanalPostOpCodes }).Count -gt 0
    $films = 0
    if (@($Codes | Where-Object { $_ -in $difficultCase3FilmCodes }).Count -gt 0) { $films = 3 }
    elseif (($hasPre -and $hasPost) -or @($Codes | Where-Object { $_ -in $difficultCase2FilmCodes -or $_ -in $prePostFilmCodes }).Count -gt 0) { $films = 2 }
    elseif (@($Codes | Where-Object { $_ -in $periapicalOnlyCodes -or $_ -in $panoOkCodes }).Count -gt 0) { $films = 1 }
    if ($PeriapicalQty -gt $films) { $films = $PeriapicalQty }
    # A panoramic film that is needed anyway (00315C, perio X-ray, 91008C) also
    # serves as one of the films of a code that accepts a panoramic (92014C
    # family, the pre/post pair), so it is not counted twice. Next to a code
    # that insists on periapicals it is one more film.
    $needsPano = @($Codes | Where-Object { $_ -in $sameDayPanoCodes -or $_ -in $perioXrayCodes -or $_ -in $panoRequiredCodes }).Count -gt 0
    if ($needsPano) {
        $panoCounts = $films -ge 1 -and @($Codes | Where-Object { $_ -in $periapicalOnlyCodes }).Count -eq 0
        if (-not $panoCounts) { $films = $films + 1 }
    }
    $photos = @($Codes | Where-Object { $_ -in $photoEvidenceCodes } | Select-Object -Unique).Count
    $docTypes = @(Get-RequiredDocTypes -Codes $Codes)
    $docs = $docTypes.Count
    if ($films + $photos + $docs -eq 0) { $films = 1 }
    $parts = @()
    if ($films -gt 0) { $parts += "X光片 $films 張" }
    if ($photos -gt 0) { $parts += "口內照片 $photos 張" }
    if ($docs -gt 0) { $parts += "記錄表 $docs 張（$(($docTypes | ForEach-Object { $docTypeLabel[$_] }) -join '、')）" }
    return [pscustomobject]@{ Films = $films; Photos = $photos; Docs = $docs; DocTypes = $docTypes; Total = $films + $photos + $docs; Text = ($parts -join '、') }
}
