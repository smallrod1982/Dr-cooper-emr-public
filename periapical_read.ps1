# periapical_read.ps1
# Classifies a periapical (根尖片) film's root-canal treatment stage --
# 術前(pre) / 術中插針(intra, working-length check) / 術後(post) -- and
# reads its approximate same-quadrant tooth position, via Claude Vision.
# Built to resolve the "which of these same-day exported films is which"
# gap xray_export.ps1's pure file-count check can't answer on its own
# -- see README "給『AI 視覺判讀』功能的備註".
#
# The visual criteria baked into the prompt below come from 2026-11-27
# web research (README "根管治療健保規定與根尖片判讀參考" has the
# sources). IMPORTANT: there is no public "trained AI" or dataset that
# classifies pre/intra/post-op periapical stage directly -- confirmed
# by search (2026-11-27), nothing addresses the intra-operative stage
# at all. This project also has no model-training pipeline of its own.
# So this is NOT a trained classifier and does NOT use reference X-ray
# images -- real patient films found online would be both copyrighted
# (journal case reports) and irrelevant to calibrating against this
# clinic's own equipment/exposure settings anyway. Instead this calls
# Claude's vision model zero-shot with a descriptive prompt, the same
# approach as photo_identify.ps1's patient-name reading for 90012C.

. "$PSScriptRoot\photo_identify.ps1"   # reuses Get-AnthropicApiKey / Resolve-AnthropicModel

# Reads one periapical film.
# Returns [pscustomobject]@{ Stage; ToothNumber; Confidence; Note }
#   Stage: 'pre' | 'intra' | 'post' | 'unclear'
#   ToothNumber: same-quadrant tooth position, "1".."8" (FDI second
#     digit) or a letter "A".."E" for a primary/baby tooth -- matches
#     the granularity of Cooper's own op_opasm.DBF 位置代號 field, not
#     a full two-digit FDI code (the quadrant/side isn't reliably
#     readable from a single periapical crop) -- or $null if unclear.
function Get-PeriapicalFilmReading {
    param([Parameter(Mandatory)][string]$ImagePath)

    $prompt = @'
這是一張牙科根尖片（periapical X光片），用來判斷根管治療的階段。請依照以下
視覺特徵判斷（stage 欄位）：
- pre（術前）：根管內是黑色中空、沒有填充物，看不到任何金屬器械；可能
  看得到根尖周圍透射區（病灶）。
- intra（術中插針）：根管內可以看到一根細長、邊界清楚的金屬器械（銼
  針/file），沒有填滿整個根管寬度，器械尖端靠近或對齊根尖附近——這是用
  來確認工作長度的片子，重點是「細線狀器械」而不是「填滿的填充物」。
- post（術後）：根管內是連續、填滿到接近根尖（理想上距X光片上根尖影像
  0-2mm內）的白色放射阻隔物（牙膠尖充填），形狀是填滿根管寬度的實心填
  充，不是一根細線狀的器械。
- 如果影像不清楚、看不出根管內容物、或完全不是根尖片，回傳 unclear。

同時請盡量判斷這顆牙在同一象限內的位置編號（tooth_number 欄位，1=中門齒
...8=智齒/第三大臼齒，乳牙用 A-E），依照片子裡牙齒的形態（門齒/犬齒/小
臼齒/大臼齒的形狀差異）和在影像中的相對位置判斷；看不出來就填 null，不
要用猜的硬填一個答案。

只回傳一個JSON物件，不要其他文字也不要markdown code fence，格式：
{"stage": "pre|intra|post|unclear", "tooth_number": "1到8或A到E的其中一個，或null", "confidence": "high|medium|low", "note": "一句話說明你是怎麼判斷的，包含根管內容物的具體描述"}
'@

    # Provider and model come from attachment_settings.json (vision_providers.ps1).
    try {
        $json = Invoke-VisionJson -ImagePath $ImagePath -Prompt $prompt
    } catch {
        $m = $_.Exception.Message
        if ($m.StartsWith($script:NoAiTag)) { return [pscustomobject]@{ Stage='unclear'; ToothNumber=$null; Confidence='low'; NoAi=$true; Note='沒有使用 AI 判讀（這台電腦沒有 API key）' } }
        return [pscustomobject]@{ Stage='unclear'; ToothNumber=$null; Confidence='low'; Note="辨識失敗: $m" }
    }
    return [pscustomobject]@{
        Stage       = $json.stage
        ToothNumber = $json.tooth_number
        Confidence  = $json.confidence
        Note        = $json.note
    }
}

# Same reading, remembered per film so a film is sent to the AI once however
# many runs look at it (a visit comes round on every run until its images are
# uploaded). Kept in film_cache.json beside the photo cache (shared NAS folder
# by default, site_config.ps1), keyed by the visit folder, file name and size
# of the exported film. A failed call is not remembered.
$script:FilmCachePath = Join-Path (Split-Path $script:Site.PhotoCachePath -Parent) 'film_cache.json'
$script:FilmCache = $null
$script:FilmCacheHits = 0
$script:FilmAiCalls = 0
$script:FilmNoAi = 0
function Read-FilmCacheFile {
    $h = @{}
    if (Test-Path -LiteralPath $script:FilmCachePath) {
        try { foreach ($p in ([IO.File]::ReadAllText($script:FilmCachePath, [Text.Encoding]::UTF8) | ConvertFrom-Json).PSObject.Properties) { $h[$p.Name] = $p.Value } } catch {}
    }
    return $h
}
function Get-PeriapicalFilmReadingCached {
    param([Parameter(Mandatory)][string]$ImagePath)
    if ($null -eq $script:FilmCache) { $script:FilmCache = Read-FilmCacheFile }
    $f = Get-Item -LiteralPath $ImagePath
    $key = ('{0}\{1}|{2}' -f $f.Directory.Name, $f.Name, $f.Length).ToLower()
    if ($script:FilmCache.ContainsKey($key)) {
        $script:FilmCacheHits++
        $c = $script:FilmCache[$key]
        return [pscustomobject]@{ Stage = $c.Stage; ToothNumber = $c.ToothNumber; Confidence = $c.Confidence; Note = $c.Note }
    }
    $r = Get-PeriapicalFilmReading -ImagePath $ImagePath
    if ($r.NoAi) { $script:FilmNoAi++; return $r }    # not remembered: read it once a key is entered
    $script:FilmAiCalls++
    if (([string]$r.Note) -notmatch '^辨識失敗') {
        $script:FilmCache[$key] = $r
        # Another PC may have saved since this run loaded the file: keep its readings.
        $onDisk = Read-FilmCacheFile
        foreach ($k in $onDisk.Keys) { if (-not $script:FilmCache.ContainsKey($k)) { $script:FilmCache[$k] = $onDisk[$k] } }
        try { [IO.File]::WriteAllText($script:FilmCachePath, ($script:FilmCache | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($true))) } catch {}
    }
    return $r
}

# Classifies every file in $FilePaths via Get-PeriapicalFilmReading, then
# checks whether $RequiredStages (e.g. @('pre','post') or
# @('pre','intra','post')) are each covered by at least one classified
# film, and whether each film's guessed tooth position matches
# $ExpectedToothNumber (Cooper's own 位置代號 for that visit, if known).
# Returns [pscustomobject]@{ Satisfied; Note; Readings }.
function Test-PeriapicalStageCoverage {
    param(
        [string[]]$FilePaths,
        [string[]]$RequiredStages,
        [string]$ExpectedToothNumber
    )
    $stageLabel = @{ pre = '術前'; intra = '術中插針'; post = '術後'; unclear = '無法判斷' }

    $readings = @()
    foreach ($f in $FilePaths) {
        try {
            $r = Get-PeriapicalFilmReadingCached -ImagePath $f
        } catch {
            $r = [pscustomobject]@{ Stage = 'unclear'; ToothNumber = $null; Confidence = 'low'; Note = "AI判讀失敗：$($_.Exception.Message)" }
        }
        $readings += [pscustomobject]@{ File = (Split-Path $f -Leaf); Stage = $r.Stage; ToothNumber = $r.ToothNumber; Confidence = $r.Confidence; Note = $r.Note; NoAi = [bool]$r.NoAi }
    }
    if ($readings.Count -and @($readings | Where-Object { -not $_.NoAi }).Count -eq 0) {
        return [pscustomobject]@{ Satisfied = $false; NoAi = $true; Note = '沒有使用 AI 判讀（這台電腦沒有 API key）：哪張是術前、哪張是術後請人工確認'; Readings = $readings }
    }

    $parts = @()
    $allFound = $true
    foreach ($stage in $RequiredStages) {
        $hit = @($readings | Where-Object { $_.Stage -eq $stage })
        if ($hit.Count -gt 0) {
            $parts += "$($stageLabel[$stage])✓(牙位$($hit[0].ToothNumber)，信心$($hit[0].Confidence))"
        } else {
            $parts += "$($stageLabel[$stage])✗未找到"
            $allFound = $false
        }
    }

    $toothOk = $true
    $toothNote = ''
    if ($ExpectedToothNumber) {
        $mismatches = @($readings | Where-Object { $_.ToothNumber -and ($_.ToothNumber.ToString().Trim() -ne $ExpectedToothNumber) })
        if ($mismatches.Count -gt 0) {
            $toothOk = $false
            $toothNote = "；病歷記載牙位是 $ExpectedToothNumber，但 AI 判讀有 $($mismatches.Count) 張讀到不同牙位，需人工確認"
        }
    }

    $note = "AI視覺判讀：" + ($parts -join '、') + $toothNote
    return [pscustomobject]@{ Satisfied = ($allFound -and $toothOk); Note = $note; Readings = $readings }
}
