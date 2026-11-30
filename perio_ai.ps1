# perio_ai.ps1
# AI help for the 牙周病統合治療 form (perio_server.ps1 -> perio_form.html):
#
#   Get-PerioPanoReading    reads the course's panoramic film and reports only
#                           what the film shows, per FDI position 18-48:
#                             status            natural | missing | implant | residual_root
#                             bone_loss_mesial  none | mild | moderate | severe
#                             bone_loss_distal  none | mild | moderate | severe
#   Get-PerioPlaqueReading  reads one photo taken after a plaque-disclosing
#                           agent: which visible sites are stained.
#
# Two layers (user, 2026-11-28): this AI layer never outputs a probing depth
# or a plaque number from a film. Turning bone-loss grades into starting
# values is done by fixed rules in the page (perio_form.html, "draft
# pre-fill"), and every pre-filled cell stays a draft until the dentist
# confirms and locks that part of the chart; the server refuses to produce
# the NHI sheets while any draft or unlocked part remains.
#
# Images go to the AI service chosen in the review page's settings
# (vision_providers.ps1), the same one that reads the 90012C photos.

. "$PSScriptRoot\vision_providers.ps1"

$script:PerioTeeth = @(18, 17, 16, 15, 14, 13, 12, 11, 21, 22, 23, 24, 25, 26, 27, 28, 48, 47, 46, 45, 44, 43, 42, 41, 31, 32, 33, 34, 35, 36, 37, 38)

# A smaller JPEG: a full-size pano is several MB, and the model does not read
# finer detail than this anyway.
function ConvertTo-PerioAiJpeg([byte[]]$Bytes, [int]$MaxSide = 2000) {
    $ms = New-Object IO.MemoryStream(, $Bytes)
    $img = [Drawing.Image]::FromStream($ms)
    try {
        $scale = [Math]::Min(1.0, $MaxSide / [Math]::Max($img.Width, $img.Height))
        $w = [int]($img.Width * $scale); $h = [int]($img.Height * $scale)
        $bmp = New-Object Drawing.Bitmap($w, $h)
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.DrawImage($img, 0, 0, $w, $h); $g.Dispose()
        $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
        $ep = New-Object Drawing.Imaging.EncoderParameters(1)
        $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]88)
        $out = New-Object IO.MemoryStream
        $bmp.Save($out, $codec, $ep); $bmp.Dispose()
        return $out.ToArray()
    } finally { $img.Dispose(); $ms.Dispose() }
}

# Reading bone levels on a pano is harder than finding a name card in a photo,
# and there are only a few perio patients a month. Since 2026-11-30 the model
# is chosen on its own in 「AI 設定」 (「牙周環口片」); left empty, Claude uses
# Haiku 5.5 (the clinic's choice the same day: 「預設還是使用 haiku 5.5」 --
# Sonnet stays one pick away in that box), another service its photo model.
$script:PerioClaudeModel = 'claude-haiku-5-5'
function Get-PerioAiModelInfo {
    $s = Get-VisionSettings
    $model = $s.PerioModel
    if (-not $model) { $model = $(if ($s.Provider -eq 'claude') { $script:PerioClaudeModel } else { $s.Model }) }
    # A model found retired earlier in this run: say which one really reads (vision_providers.ps1).
    if ($model -and $script:VisionModelSubstitute -and $script:VisionModelSubstitute.ContainsKey($model)) { $model = $script:VisionModelSubstitute[$model] }
    return [ordered]@{ provider = $s.Provider; label = $script:VisionProviders[$s.Provider].Label; model = $model; hasKey = (Test-VisionReady) }    # false also when switched off in 「AI 設定」
}

$script:PerioPanoPrompt = @'
You are assisting a dentist in Taiwan who is about to chart a periodontal patient. Read this panoramic radiograph.

Orientation: a panoramic film is displayed with the patient's RIGHT side on the viewer's LEFT. Use FDI numbering: 18-11 upper right, 21-28 upper left, 31-38 lower left, 41-48 lower right. Count teeth carefully from the midline outwards; do not assume every position is occupied.

Report only what is visible on the film. Do not estimate probing depths, plaque or anything clinical that a radiograph cannot show.

For each of the 32 positions (18..11, 21..28, 31..38, 41..48) report:
- "status": one of
  "natural"        a natural tooth with a root (crowned or root-filled teeth are natural),
  "missing"        no tooth and no root at that position (a bridge pontic counts as missing),
  "implant"        a threaded metal implant fixture,
  "residual_root"  only a retained root / root remnant,
  "impacted"       an impacted or unerupted tooth still in bone (e.g. a third molar lying under the gum).
- "bone_loss_mesial" and "bone_loss_distal": alveolar bone level on that side of a natural tooth or residual root, one of
  "none"     crest within about 1-2 mm of the CEJ,
  "mild"     loss under 15% of root length,
  "moderate" 15-33% of root length,
  "severe"   over 33% of root length, or a vertical/angular defect.
  Judge the mesial and distal side separately. Use null for missing teeth and implants, and null where the bone level cannot be seen.

In "note", name any region that is blurred, overlapped or cut off (under 40 words).

Return ONLY one JSON object, no other text:
{"film_ok": true, "note": "...", "teeth": {"18": {"status": "natural", "bone_loss_mesial": "mild", "bone_loss_distal": "none"}, ...all 32 positions...}}
'@

$script:PerioPlaquePrompt = @'
This is an intraoral photograph taken after a plaque-disclosing agent was applied (stained plaque shows as red, pink, purple or blue on the tooth surface). A dentist in Taiwan is filling in a plaque control record.

Use FDI numbering (18-11 upper right, 21-28 upper left, 31-38 lower left, 41-48 lower right). In a frontal intraoral photo the patient's RIGHT side is on the viewer's LEFT; a mirror photo of an occlusal or lingual view is reversed, so use the anatomy (midline, canines, molars) to decide which side is which.

For every tooth whose surfaces you can actually see in this photo, report each visible site:
"DB" distobuccal, "B" mid-buccal, "MB" mesiobuccal, "DL" distolingual (or distopalatal), "L" mid-lingual (or mid-palatal), "ML" mesiolingual (or mesiopalatal).
Use 1 if that site has stained plaque, 0 if it is visible and clean. Leave out any site you cannot see clearly; never guess a site that is not in the photo.

Return ONLY one JSON object, no other text:
{"photo_ok": true, "view": "<e.g. frontal, upper occlusal, lower right buccal>", "note": "<under 30 words>", "teeth": {"11": {"DB": 1, "B": 0, "MB": 1}, ...}}
If this is not an intraoral photo with disclosing stain, return {"photo_ok": false, "note": "<why>", "teeth": {}}.
'@

# The answer reduced to what the page can use; anything else is dropped.
# Exactly the agreed fields per tooth (status, bone_loss_mesial,
# bone_loss_distal); anything else the model adds is dropped, and a value
# outside the allowed words becomes null.
function ConvertTo-PerioPanoResult($Answer) {
    $statuses = 'natural', 'missing', 'implant', 'residual_root', 'impacted'    # impacted: added 2026-11-30 (the chart's 阻生齒)
    $levels = 'none', 'mild', 'moderate', 'severe'
    $teeth = [ordered]@{}
    foreach ($t in $script:PerioTeeth) {
        $e = $Answer.teeth."$t"
        if (-not $e) { continue }
        $st = [string]$e.status
        if ($st -notin $statuses) { continue }
        $o = [ordered]@{ status = $st; bone_loss_mesial = $null; bone_loss_distal = $null }
        if ($st -in 'natural', 'residual_root') {
            foreach ($f in 'bone_loss_mesial', 'bone_loss_distal') { $v = [string]$e.$f; if ($v -in $levels) { $o[$f] = $v } }
        }
        $teeth["$t"] = $o
    }
    $note = [string]$Answer.note
    return [ordered]@{ schema = 'perio-pano-v2'; film_ok = ($Answer.film_ok -ne $false); note = $note.Substring(0, [Math]::Min(300, $note.Length)); teeth = $teeth }
}

# Read once per film: the answer is kept next to the converted film, so opening
# the patient again (or pressing the button twice) does not pay for another read.
function Get-PerioPanoReading {
    param([Parameter(Mandatory)][string]$ImagePath, [switch]$Fresh)
    $cache = "$ImagePath.ai2.json"    # v2 fields; an older .ai.json is ignored
    if (-not $Fresh -and (Test-Path -LiteralPath $cache)) {
        try { return ([IO.File]::ReadAllText($cache, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch {}
    }
    $bytes = ConvertTo-PerioAiJpeg ([IO.File]::ReadAllBytes($ImagePath)) 2000
    $m = Get-PerioAiModelInfo
    $answer = Invoke-VisionJson -ImageBytes $bytes -MediaType 'image/jpeg' -Prompt $script:PerioPanoPrompt -Provider $m.provider -Model $m.model -MaxTokens 6000
    $sub = $script:VisionLastSubstitute
    $r = ConvertTo-PerioPanoResult $answer
    $r.at = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
    $r.ai = Get-PerioAiModelInfo
    if ($sub) { $r.ai.model = $sub.To; $r.substitute = "原本設定的 AI 模型 $($sub.From) 已經不能用（服務商下架了），這次自動改用 $($sub.To)。請到健保附件工具的「AI 設定」換成新的模型。" }
    $json = $r | ConvertTo-Json -Depth 6 -Compress
    [IO.File]::WriteAllText($cache, $json, (New-Object Text.UTF8Encoding($false)))
    return ($json | ConvertFrom-Json)
}

function Get-PerioPlaqueReading {
    param([Parameter(Mandatory)][byte[]]$ImageBytes)
    $bytes = ConvertTo-PerioAiJpeg $ImageBytes 1600
    $m = Get-PerioAiModelInfo
    $answer = Invoke-VisionJson -ImageBytes $bytes -MediaType 'image/jpeg' -Prompt $script:PerioPlaquePrompt -Provider $m.provider -Model $m.model -MaxTokens 4000
    $teeth = [ordered]@{}
    if ($answer.photo_ok -ne $false) {
        foreach ($t in $script:PerioTeeth) {
            $e = $answer.teeth."$t"
            if (-not $e) { continue }
            $o = [ordered]@{}
            foreach ($s in 'DB', 'B', 'MB', 'DL', 'L', 'ML') { $v = $e.$s; if ($v -eq 0 -or $v -eq 1) { $o[$s] = [int]$v } }
            if ($o.Count) { $teeth["$t"] = $o }
        }
    }
    return [ordered]@{ photoOk = ($answer.photo_ok -ne $false); view = [string]$answer.view; note = [string]$answer.note; teeth = $teeth }
}
