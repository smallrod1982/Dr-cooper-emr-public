# photo_identify.ps1
# Calls Claude's Vision API (Haiku 5.5 -- cheap, plenty accurate for reading
# a card/handwritten name) to read the patient's name off a clinic photo, so
# it can be matched against the patient needing that visit's attachment.
# Raw HTTP (PowerShell has no official Anthropic SDK). The API key comes
# from Windows Credential Manager (target "AnthropicApiKey") -- GUI prompt
# on first use, saved for next time, same pattern as this project's other
# credentials (Dimaxis/EzDent-i DB). The key is never written to a script
# file or printed.

. "$PSScriptRoot\vision_providers.ps1"   # also loads credmgr.ps1 / credprompt.ps1

function Get-AnthropicApiKey { return (Get-VisionApiKey -Provider 'claude') }   # no entry window mid-run (vision_providers.ps1)

# Same Invoke-WebRequest -UseBasicParsing + manual UTF-8 decode pattern
# as Get-PhotoPatientIdentity below -- see its comment for why.
function Get-AnthropicModelList {
    param([Parameter(Mandatory)][string]$ApiKey)
    $webResp = Invoke-WebRequest -Uri "https://api.anthropic.com/v1/models?limit=1000" -Method Get -UseBasicParsing `
        -Headers @{ "x-api-key" = $ApiKey; "anthropic-version" = "2023-06-01" }
    $obj = [Text.Encoding]::UTF8.GetString($webResp.RawContentStream.ToArray()) | ConvertFrom-Json
    return $obj.data
}

$script:AnthropicModelCache = $null

# Resolves which model id to actually call: the preferred one if it's
# still listed, otherwise the newest model still available in the same
# family (haiku/sonnet/opus/fable, by name match), escalating up a
# tier if that whole family is gone, so this script keeps working after
# claude-haiku-5-5 is eventually retired without needing a code change.
# Cached per-process so a batch run (many photos) only hits the models
# endpoint once, not before every single photo.
function Resolve-AnthropicModel {
    param([Parameter(Mandatory)][string]$ApiKey, [string]$PreferredModel = 'claude-haiku-5-5')

    if ($script:AnthropicModelCache) { return $script:AnthropicModelCache }

    try {
        $models = Get-AnthropicModelList -ApiKey $ApiKey
    } catch {
        # Can't reach the models endpoint -- don't block the real call
        # on this check, just try the preferred model directly and let
        # that call surface whatever the real problem is.
        $script:AnthropicModelCache = $PreferredModel
        return $PreferredModel
    }

    if ($models.id -contains $PreferredModel) {
        $script:AnthropicModelCache = $PreferredModel
        return $PreferredModel
    }

    Write-Host "模型 '$PreferredModel' 目前無法使用，自動尋找替代模型..."
    $tierOrder = @('haiku', 'sonnet', 'opus')
    $startTier = 0
    for ($i = 0; $i -lt $tierOrder.Count; $i++) { if ($PreferredModel -match $tierOrder[$i]) { $startTier = $i; break } }

    for ($i = $startTier; $i -lt $tierOrder.Count; $i++) {
        $candidates = @($models | Where-Object { $_.id -match $tierOrder[$i] } | Sort-Object created_at -Descending)
        if ($candidates.Count -gt 0) {
            $chosen = $candidates[0].id
            Write-Host "改用：$chosen（$($candidates[0].display_name)）"
            $script:AnthropicModelCache = $chosen
            return $chosen
        }
    }

    $newest = @($models | Sort-Object created_at -Descending)
    if ($newest.Count -gt 0) {
        $chosen = $newest[0].id
        Write-Host "找不到同類模型，改用目前最新可用模型：$chosen"
        $script:AnthropicModelCache = $chosen
        return $chosen
    }

    throw "Anthropic API 目前沒有回傳任何可用模型。"
}

# Identifies the patient shown in one photo (NHI card / handwritten name).
# Returns [pscustomobject]@{ Name; IdLast4; Confidence; Note }
# Confidence is one of: high | medium | low | none
function Get-PhotoPatientIdentity {
    param([Parameter(Mandatory)][string]$ImagePath)

    $prompt = @'
這是台灣牙科診所拍的照片，可能包含病患的全民健康保險卡（含姓名欄位）或手寫姓名紙條，用來核對口內治療照片的病患身份。
照片本身要不要是「口內照片」（實際拍到嘴巴裡面/牙齒，不是純粹拍健保卡、不是牙體技術所訂單這類單據）請一併判斷，這會用來篩選哪些照片可以當作90012C的證明。
口內照片的牙齒如果塗了牙菌斑顯示劑（牙面、牙齦邊緣被染成紫紅色、粉紅色或藍色的斑塊），plaque_stained 填 true，這會用來找P7102C的證明。
照片也可能是拍紙本表單：牙周病統合治療的「基本資料／牙周病統合治療接受檢查確認單」、「牙周病檢查記錄表」（或其他牙周囊袋深度記錄表）、「牙菌斑控制記錄表」，這些表單上通常有手寫的病患姓名、身分證字號、出生日期，有的有病歷號碼。表單上寫的姓名、身分證字號、出生日期、病歷號碼一樣填進下面對應的欄位；手寫字看不清楚的那一項填null，不要猜。
note 欄位裡不要寫出身分證字號、健保卡號這類號碼，只描述你看到什麼。
只回傳一個JSON物件，不要其他文字也不要markdown code fence，格式：
{"doc_type": "intraoral（口內照片，可同時拍到健保卡）| perio_consent（基本資料或接受檢查確認單）| perio_chart（牙周病檢查記錄表）| plaque_record（牙菌斑控制記錄表）| lab_order（技工單）| other（其他）其中一個", "chart_no": "表單上寫的病歷號碼（只留數字），沒有就填null", "doc_date": "表單上最晚的一個填寫日期，轉成民國年7碼YYYMMDD，沒有就填null", "name": "照片上看到的病患姓名，看不到就填null", "id_number": "健保卡或表單上的身分證字號或居留證號（共10碼：1個英文字母加9個數字，或2個英文字母加8個數字），整組看得清楚才填，有任何一碼不確定就填null，不要猜", "birth_date": "健保卡或表單上的出生年月日，轉成民國年7碼數字YYYMMDD（例如民國100年1月1日填1000101），看不清楚就填null，不要猜", "id_last4": "健保卡號後4碼，看不到就填null", "confidence": "high|medium|low|none", "is_intraoral": true或false（是否實際拍到口內/牙齒，技工單、純健保卡、其他單據一律算false）, "plaque_stained": true或false（牙齒上有沒有塗牙菌斑顯示劑的染色；不是口內照片填false）, "note": "一句話說明你是怎麼判斷的"}
'@

    # Provider and model come from attachment_settings.json (vision_providers.ps1);
    # with nothing chosen this is Claude with Resolve-AnthropicModel's default.
    try {
        $json = Invoke-VisionJson -ImagePath $ImagePath -Prompt $prompt
    } catch {
        $m = $_.Exception.Message
        if ($m.StartsWith($script:NoAiTag)) { return [pscustomobject]@{ Name=$null; IdLast4=$null; Confidence='none'; IsIntraoral=$null; PlaqueStained=$null; NoAi=$true; Note='沒有使用 AI 辨識（這台電腦沒有 API key），請人工比對照片。' } }
        return [pscustomobject]@{ Name=$null; IdLast4=$null; Confidence='none'; IsIntraoral=$null; PlaqueStained=$null; Note="辨識失敗: $m" }
    }
    return [pscustomobject]@{
        Name        = $json.name
        IdNumber    = $json.id_number
        BirthDate   = $json.birth_date
        IdLast4     = $json.id_last4
        Confidence  = $json.confidence
        IsIntraoral = $json.is_intraoral
        PlaqueStained = $(if ($null -ne $json.plaque_stained) { [bool]$json.plaque_stained } else { $null })
        DocType     = ([string]$json.doc_type).Trim() -replace '^([a-z_]+).*$', '$1'   # the model sometimes echoes the description after the keyword
        ChartNo     = ([string]$json.chart_no) -replace '\D', ''
        DocDate     = ([string]$json.doc_date) -replace '\D', ''
        Note        = $json.note
    }
}

# Same reading, remembered per file so a photo is only ever sent to the AI
# once however many runs look at it -- the perio paperwork search has to look
# back over months of camera photos. The cache (photo_cache.json by default,
# location in site_config.ps1; never in the repo) keeps the whole reading,
# including the ID number and birth date read off the NHI card -- the clinic
# asked for that (2026-11-28) so the second identity check needs no second
# call. It is created on first use, so a new PC simply builds its own; point
# several PCs at one shared file and none of them pays twice for a photo.
# Treat the file like the photos themselves: it identifies patients.
. "$PSScriptRoot\site_config.ps1"
$script:PhotoCachePath = $script:Site.PhotoCachePath
$script:PhotoCache = $null
$script:PhotoCacheHits = 0     # readings reused this run
$script:PhotoAiCalls = 0       # photos actually sent to the AI this run
$script:PhotoNoAi = 0          # photos left for a person to compare (no API key)
# Raised when the prompt starts asking for something it did not before, so a
# caller that needs the new part can tell an older reading and read it again.
# 2 (2026-11-28): the ID number / birth date written on a paper form are read
# too, not only those on an NHI card.
# 3 (2026-12-02): whether the teeth carry plaque disclosing stain (P7102C).
$script:PhotoPromptVersion = 3
# Loads the remembered readings (once per run) and says how many there are.
function Get-PhotoCacheCount {
    if ($null -eq $script:PhotoCache) {
        $script:PhotoCache = @{}
        if (Test-Path -LiteralPath $script:PhotoCachePath) {
            try { foreach ($p in ([IO.File]::ReadAllText($script:PhotoCachePath, [Text.Encoding]::UTF8) | ConvertFrom-Json).PSObject.Properties) { $script:PhotoCache[$p.Name] = $p.Value } } catch {}
        }
    }
    return $script:PhotoCache.Count
}
# The record a photo is remembered under. The same photo reached another way
# (Z:\... on one PC, \\server\share\... on another, 2026-12-25) has the same
# folder, name, size and time: its record is used, so it is not paid for twice.
function Get-PhotoCacheKey($File) {
    $key = '{0}|{1}|{2}' -f $File.FullName.ToLower(), $File.Length, $File.LastWriteTimeUtc.Ticks
    if ($script:PhotoCache.ContainsKey($key)) { return $key }
    $tail = ('\{0}\{1}|{2}|{3}' -f $File.Directory.Name, $File.Name, $File.Length, $File.LastWriteTimeUtc.Ticks).ToLower()
    foreach ($k in $script:PhotoCache.Keys) { if ($k.EndsWith($tail, [StringComparison]::Ordinal)) { return $k } }
    return $key
}
function Get-PhotoPatientIdentityCached {
    param([Parameter(Mandatory)][string]$ImagePath, [switch]$Fresh)
    $null = Get-PhotoCacheCount
    $f = Get-Item -LiteralPath $ImagePath
    $key = Get-PhotoCacheKey $f
    if (-not $Fresh -and $script:PhotoCache.ContainsKey($key)) {
        $script:PhotoCacheHits++
        $c = $script:PhotoCache[$key]
        # HasIdentityFields is false for readings saved before 2026-11-28, which lack the ID number / birth date.
        return [pscustomobject]@{ Name = $c.Name; IdNumber = $c.IdNumber; BirthDate = $c.BirthDate; IdLast4 = $c.IdLast4; HasIdentityFields = [bool]$c.PSObject.Properties['IdNumber']; PromptVersion = $(if ($c.PSObject.Properties['V']) { [int]$c.V } else { 1 }); Confidence = $c.Confidence; IsIntraoral = $c.IsIntraoral; PlaqueStained = $(if ($c.PSObject.Properties['PlaqueStained']) { $c.PlaqueStained } else { $null }); DocType = (([string]$c.DocType).Trim() -replace '^([a-z_]+).*$', '$1'); ChartNo = $c.ChartNo; DocDate = $c.DocDate; Note = $c.Note; FromCache = $true }
    }
    $r = Get-PhotoPatientIdentity -ImagePath $ImagePath
    if ($r.NoAi) { $script:PhotoNoAi++; $r | Add-Member -NotePropertyName FromCache -NotePropertyValue $false -Force; return $r }
    $script:PhotoAiCalls++
    if ($r.Confidence -ne 'none' -or $r.DocType) {    # a failed call is not remembered
        $script:PhotoCache[$key] = [pscustomobject]@{ Name = $r.Name; IdNumber = $r.IdNumber; BirthDate = $r.BirthDate; IdLast4 = $r.IdLast4; Confidence = $r.Confidence; IsIntraoral = $r.IsIntraoral; PlaqueStained = $r.PlaqueStained; DocType = $r.DocType; ChartNo = $r.ChartNo; DocDate = $r.DocDate; Note = $r.Note; V = $script:PhotoPromptVersion }
        # The file may be shared between PCs: pick up what another PC saved since this
        # run loaded it, so saving here does not throw those readings away.
        if (Test-Path -LiteralPath $script:PhotoCachePath) {
            try { foreach ($p in ([IO.File]::ReadAllText($script:PhotoCachePath, [Text.Encoding]::UTF8) | ConvertFrom-Json).PSObject.Properties) { if (-not $script:PhotoCache.ContainsKey($p.Name)) { $script:PhotoCache[$p.Name] = $p.Value } } } catch {}
        }
        [IO.File]::WriteAllText($script:PhotoCachePath, ($script:PhotoCache | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding($true)))
    }
    $r | Add-Member -NotePropertyName FromCache -NotePropertyValue $false -Force
    $r | Add-Member -NotePropertyName HasIdentityFields -NotePropertyValue $true -Force
    $r | Add-Member -NotePropertyName PromptVersion -NotePropertyValue $script:PhotoPromptVersion -Force
    return $r
}
