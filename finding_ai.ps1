# finding_ai.ps1
# AI drafts for the X-ray finding page (finding_server.ps1 -> finding_form.html).
# 2026-12-08, the clinic: 「填寫finding的頁面也順便加入AI辨識填寫草稿，跟牙週囊袋一樣
# 可以批次填寫草稿，再由醫師確認後，再寫入cooper」, and the same day, after the first
# version read every kind of film and filled every box: 「AI 判讀 只要判讀環口片，草稿
# 填寫finding也只要寫範例的那幾項即可」. So:
#   - only panoramic films are read (the pano codes; periapicals and bitewings are
#     left to the dentist), one film per chart line;
#   - only the items of Cooper's pano template are drafted: missing, crown and
#     bridge, impaction, and the periodontal condition tick -- plus residual root,
#     the clinic's own extra box on the pano form (2026-12-08: 「Residual root也填」).
#   - the periodontal condition: one of the three boxes is always suggested (the
#     clinic, while this was being changed: 「只要填寫 缺牙、crown bridge、impadtion
#     (埋伏齒)、牙周狀況三個選一個」). The AI chooses from what a film can show: bone
#     loss -> periodontitis; no bone loss but calculus -> gingivitis; neither -> healthy.
#     How to tell the three apart on a film is my wording, not the doctor's.
#
#   Get-FindingPanoReading   the pano read by the AI service: what the film shows, as
#                            the short strings the clinic writes after the template's lines
#                              missing, crown_bridge, impaction, residual_root
#                              bone_loss   none | mild | moderate | severe | null
#                              periodontal healthy | gingivitis | periodontitis | null
#   Read-/Save-/Remove-FindingDraft   the draft of a chart line, kept until it is written
#
# The same two layers as the perio form (perio_ai.ps1): the AI only says what it
# sees on the film. Nothing it says goes into Cooper by itself -- the page shows
# it as a draft (dashed boxes), and it is written only after the dentist has
# checked it against the film and confirmed (finding_form.html, write()).
#
# The film goes to the AI service chosen in 「AI 設定」, with the model picked there
# for 「牙周環口片」 (Get-PerioAiModelInfo): the same film, the same kind of work.
# A reading is kept beside the film (<film>.finding4.json), so asking again for
# the same film does not pay twice.
#
# Drafts are kept beside the perio forms (the shared folder when there is one, so
# a draft made on one PC is there on the doctor's PC): <...>\finding_drafts\<line>.json.
# A draft holds the line's key, the code and the strings above -- no name, no
# chart number.

. "$PSScriptRoot\perio_ai.ps1"

$script:FindingAiFields = @('missing', 'crown_bridge', 'impaction', 'residual_root')
$script:FindingBoneLevels = @('none', 'mild', 'moderate', 'severe')

$script:FindingPanoPrompt = @'
You are assisting a dentist in Taiwan who has to write the radiographic findings of this panoramic film into the patient's chart.

Orientation: a panoramic film is displayed with the patient's RIGHT side on the viewer's LEFT. Use FDI tooth numbers (18-11 upper right, 21-28 upper left, 31-38 lower left, 41-48 lower right). Count teeth carefully from the midline outwards; do not assume every position is occupied.

This is a DRAFT for the dentist, who checks every item against the film before anything is written into the chart. Report only what is clearly visible on the film. Leave an item as an empty string when nothing of that kind is visible, or when you are not sure. Never guess, and never report anything clinical that a radiograph cannot show.

Write each item as one short line in the clinic's notation: tooth numbers separated by spaces, a little plain English where needed, no sentences. Report these items and nothing else:
- "missing": positions with no tooth and no root, e.g. "18 28 38 48". A bridge pontic position counts as missing. An implant position is not missing.
- "crown_bridge": crowns, bridges and implants, e.g. "16 26 crown, 44-46 bridge, 36 implant".
- "impaction": impacted or unerupted teeth still in bone, e.g. "38 48".
- "residual_root": retained roots / root remnants (a root with no crown left), e.g. "46".
- "bone_loss": the general alveolar bone level: "none" (crest within 1-2 mm of the CEJ), "mild" (under 15% of root length), "moderate" (15-33%), "severe" (over 33%, or a vertical defect), or null when it cannot be judged.
- "periodontal": the chart has three boxes and the dentist wants exactly one suggested. Choose one from what the film shows:
  "healthy"        normal bone level and no calculus deposits visible,
  "gingivitis"     normal bone level (no bone loss), but calculus deposits are visible on the teeth,
  "periodontitis"  alveolar bone loss is visible (horizontal or vertical).
  Use null only when the bone level cannot be judged at all.
- "note": anything blurred, overlapped, cut off or uncertain, under 40 words.

Return ONLY one JSON object, no other text:
{"film_ok": true, "missing": "", "crown_bridge": "", "impaction": "", "residual_root": "", "bone_loss": null, "periodontal": null, "note": ""}
If this is not a panoramic dental radiograph, return {"film_ok": false, "note": "<why>"}.
'@

# One short line, plain characters only: what the clinic types after a template line.
function ConvertTo-FindingAiText($Value) {
    $s = ([string]$Value) -replace '[\r\n\t]+', ' ' -replace '[^\x20-\x7E]', '' -replace '\s+', ' '
    $s = $s.Trim().Trim(',', ';', '.', ' ')
    if ($s -match '^(none|null|nil|n/?a|no|-)$') { return '' }
    return $s.Substring(0, [Math]::Min(150, $s.Length))
}
# The answer reduced to the agreed items; anything else the model adds is dropped.
function ConvertTo-FindingAiResult($Answer) {
    $fields = [ordered]@{}
    $ok = ($Answer.film_ok -ne $false)
    foreach ($f in $script:FindingAiFields) { $fields[$f] = $(if ($ok) { ConvertTo-FindingAiText $Answer.$f } else { '' }) }
    $bone = [string]$Answer.bone_loss
    $perio = ([string]$Answer.periodontal).Trim().ToLower()
    $note = ([string]$Answer.note) -replace '[\r\n\t]+', ' '
    return [ordered]@{ schema = 'finding-pano-v4'; film_ok = $ok; fields = $fields; bone_loss = $(if ($ok -and $bone -in $script:FindingBoneLevels) { $bone } else { $null }); periodontal = $(if ($ok -and $perio -in 'healthy', 'gingivitis', 'periodontitis') { $perio } else { $null }); note = $note.Substring(0, [Math]::Min(300, $note.Length)) }
}

function Get-FindingPanoReading {
    param([Parameter(Mandatory)][string]$ImagePath, [switch]$Fresh)
    $cache = "$ImagePath.finding4.json"
    if (-not $Fresh -and (Test-Path -LiteralPath $cache)) {
        try { return ([IO.File]::ReadAllText($cache, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch {}
    }
    $bytes = ConvertTo-PerioAiJpeg ([IO.File]::ReadAllBytes($ImagePath)) 2000
    $m = Get-PerioAiModelInfo
    # 6000 like the perio pano: the model thinks before it answers, and with 2000 the
    # first real film (2026-12-08) ended in stop_reason=max_tokens with no answer at all.
    $answer = Invoke-VisionJson -ImageBytes $bytes -MediaType 'image/jpeg' -Prompt $script:FindingPanoPrompt -Provider $m.provider -Model $m.model -MaxTokens 6000
    $sub = $script:VisionLastSubstitute
    $r = ConvertTo-FindingAiResult $answer
    $r.at = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
    $r.model = $(if ($sub) { $sub.To } else { $m.model })
    $json = $r | ConvertTo-Json -Depth 5 -Compress
    [IO.File]::WriteAllText($cache, $json, (New-Object Text.UTF8Encoding($false)))
    return ($json | ConvertFrom-Json)
}

# ---- drafts ----
function Get-FindingDraftDir {
    return (Join-Path (Split-Path $script:Site.PerioFormsPath -Parent) 'finding_drafts')
}
function Get-FindingDraftPath([int]$LineIkey) { return (Join-Path (Get-FindingDraftDir) "$LineIkey.json") }
function Read-FindingDraft([int]$LineIkey) {
    $p = Get-FindingDraftPath $LineIkey
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    try { return ([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch { return $null }
}
# The line keys that have a draft: one look at the folder instead of one per line of the list.
function Get-FindingDraftKeys {
    $set = [System.Collections.Generic.HashSet[string]]::new()
    $dir = Get-FindingDraftDir
    if (Test-Path -LiteralPath $dir) { foreach ($f in (Get-ChildItem -LiteralPath $dir -File -Filter *.json -ErrorAction SilentlyContinue)) { [void]$set.Add($f.BaseName) } }
    return , $set
}
function Save-FindingDraft([int]$LineIkey, $Draft) {
    $dir = Get-FindingDraftDir
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $p = Get-FindingDraftPath $LineIkey
    $tmp = "$p.$PID.tmp"
    [IO.File]::WriteAllText($tmp, ($Draft | ConvertTo-Json -Depth 6 -Compress), (New-Object Text.UTF8Encoding($false)))
    Move-Item -LiteralPath $tmp -Destination $p -Force
}
function Remove-FindingDraft([int]$LineIkey) {
    $p = Get-FindingDraftPath $LineIkey
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue }
}
