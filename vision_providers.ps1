# vision_providers.ps1
# One place for "send an image + a prompt to an AI model, get a JSON object
# back", with the provider and model chosen in attachment_settings.json
# ({ "vision": { "provider": "...", "model": "..." } }) instead of hard-coded.
# Used by photo_identify.ps1 (90012C photos) and periapical_read.ps1 (films).
#
# Providers (API shapes checked against each vendor's docs 2026-11-28; only
# Claude has actually been called from here -- the others need their own key
# and should be tried with Test-VisionModel before being relied on):
#   claude   Anthropic Messages API
#   openai   OpenAI Chat Completions (image as a data: URL in image_url)
#   gemini   Google's OpenAI-compatible endpoint, same request shape
#   deepseek OpenAI-compatible; only its image-capable models accept a picture
#            (others answer 400 "This model does not support image")
# API keys live in Windows Credential Manager, one entry per provider, entered
# through the usual popup -- never in a file, a web page or a log.

. "$PSScriptRoot\credmgr.ps1"
. "$PSScriptRoot\credprompt.ps1"
Add-Type -AssemblyName System.Drawing

$script:VisionSettingsPath = "$PSScriptRoot\attachment_settings.json"
$script:VisionProviders = [ordered]@{
    claude   = @{ Label = 'Claude（Anthropic）'; Kind = 'anthropic'; Base = 'https://api.anthropic.com/v1'; Target = 'AnthropicApiKey' }
    openai   = @{ Label = 'OpenAI'; Kind = 'openai'; Base = 'https://api.openai.com/v1'; Target = 'OpenAIApiKey' }
    gemini   = @{ Label = 'Gemini（Google）'; Kind = 'openai'; Base = 'https://generativelanguage.googleapis.com/v1beta/openai'; Target = 'GeminiApiKey' }
    deepseek = @{ Label = 'DeepSeek'; Kind = 'openai'; Base = 'https://api.deepseek.com'; Target = 'DeepSeekApiKey' }
}

function Read-AttachmentSettings {
    if (Test-Path -LiteralPath $script:VisionSettingsPath) {
        try { return ([IO.File]::ReadAllText($script:VisionSettingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch {}
    }
    return (New-Object psobject)
}

function Save-AttachmentSetting {
    param([Parameter(Mandatory)][string]$Name, $Value)
    $s = Read-AttachmentSettings
    if ($s.PSObject.Properties[$Name]) { $s.$Name = $Value } else { $s | Add-Member -NotePropertyName $Name -NotePropertyValue $Value }
    [IO.File]::WriteAllText($script:VisionSettingsPath, ($s | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($true)))
}

# Provider defaults to claude; an empty model means "let the caller's default
# apply" (for claude: photo_identify.ps1's Resolve-AnthropicModel).
# Enabled = false turns the AI off on this PC even with a key saved (the
# 「AI 設定」 window, ai_settings.ps1): everything then runs the no-key way.
function Get-VisionSettings {
    $s = Read-AttachmentSettings
    $provider = 'claude'; $model = ''; $enabled = $true; $models = @{}; $perioModels = @{}; $filmType = $true
    if ($s.vision) {
        if ($s.vision.provider -and $script:VisionProviders.Contains([string]$s.vision.provider)) { $provider = [string]$s.vision.provider }
        if ($s.vision.model) { $model = [string]$s.vision.model }
        if ($s.vision.PSObject.Properties['enabled'] -and $s.vision.enabled -eq $false) { $enabled = $false }
        # AI 判斷咬翼片／根尖片 (2026-12-02, asked by the clinic with a switch of its own); on unless turned off.
        if ($s.vision.PSObject.Properties['filmType'] -and $s.vision.filmType -eq $false) { $filmType = $false }
        # The model last chosen for each service, so switching between services with keys keeps each one's choice.
        if ($s.vision.models) { foreach ($p in $s.vision.models.PSObject.Properties) { $models[$p.Name] = [string]$p.Value } }
        # The perio form's pano reading can use a model of its own (2026-11-30, the clinic asked to choose it); per service too.
        if ($s.vision.perioModels) { foreach ($p in $s.vision.perioModels.PSObject.Properties) { $perioModels[$p.Name] = [string]$p.Value } }
    }
    $models[$provider] = $model
    return [pscustomobject]@{ Provider = $provider; Model = $model; Enabled = $enabled; Models = $models; PerioModel = [string]$perioModels[$provider]; PerioModels = $perioModels; FilmType = $filmType }
}

# -PerioModel: the model for the perio pano reading ('' = its default); left out = keep what is saved.
# -FilmType: AI 判斷咬翼片／根尖片 on or off; left out = keep what is saved.
function Set-VisionSettings {
    param([Parameter(Mandatory)][string]$Provider, [string]$Model = '', [Nullable[bool]]$Enabled = $null, [AllowNull()][string]$PerioModel = $null, [Nullable[bool]]$FilmType = $null)
    if (-not $script:VisionProviders.Contains($Provider)) { throw "不認得的辨識服務：$Provider" }
    $old = Get-VisionSettings
    if ($null -eq $Enabled) { $Enabled = $old.Enabled }
    if ($null -eq $FilmType) { $FilmType = $old.FilmType }
    $models = [ordered]@{}; foreach ($k in $old.Models.Keys) { if ($old.Models[$k]) { $models[$k] = $old.Models[$k] } }
    $models[$Provider] = $Model
    $perio = [ordered]@{}; foreach ($k in $old.PerioModels.Keys) { if ($old.PerioModels[$k]) { $perio[$k] = $old.PerioModels[$k] } }
    if ($PSBoundParameters.ContainsKey('PerioModel')) { if ($PerioModel) { $perio[$Provider] = $PerioModel } else { $perio.Remove($Provider) } }
    Save-AttachmentSetting -Name 'vision' -Value ([ordered]@{ provider = $Provider; model = $Model; enabled = [bool]$Enabled; models = $models; perioModels = $perio; filmType = [bool]$FilmType })
}

function Test-VisionApiKey {
    param([Parameter(Mandatory)][string]$Provider)
    try { [void](Get-WindowsCredential -Target $script:VisionProviders[$Provider].Target); return $true } catch { return $false }
}

# Pops the key-entry window for a provider (replaces any saved key).
function Request-VisionApiKey {
    param([Parameter(Mandatory)][string]$Provider)
    $p = $script:VisionProviders[$Provider]
    return [bool](Show-CredentialPromptDialog -Target $p.Target -Title "輸入 $($p.Label) 的 API key" -Message "帳號欄維持 api，密碼欄貼上 API key。只會存在這台電腦的 Windows 認證管理員。" -DefaultUsername 'api')
}

# The tool works without any API key: every AI step then falls back to a
# person checking (see README「沒有 API key 也能用嗎」). So a missing key never
# pops the entry window in the middle of a run (it used to, once per photo);
# the key is entered on purpose, in the review page's 設定 or by check_setup.
# The error text starts with $script:NoAiTag so callers can tell "no AI" from
# "the AI call failed".
$script:NoAiTag = '未使用AI'
function Test-VisionReady {
    try { $s = Get-VisionSettings; return ($s.Enabled -and (Test-VisionApiKey $s.Provider)) } catch { return $false }
}
function Get-VisionApiKey {
    param([Parameter(Mandatory)][string]$Provider, [switch]$IgnoreEnabled)
    $p = $script:VisionProviders[$Provider]
    if (-not $IgnoreEnabled -and -not (Get-VisionSettings).Enabled) { throw "$($script:NoAiTag)：這台電腦的「AI 設定」關閉了 AI 辨識，這一項改由人工確認。" }
    try { $cred = Get-WindowsCredential -Target $p.Target } catch { $cred = $null }
    if (-not $cred -or -not $cred.Password) { throw "$($script:NoAiTag)：這台電腦沒有 $($p.Label) 的 API key，這一項改由人工確認。" }
    return $cred.Password
}

# Invoke-WebRequest -UseBasicParsing + manual UTF-8 decode: Invoke-RestMethod
# mis-decodes Chinese on this machine (see README 已知的技術坑).
function Invoke-VisionHttp {
    param([string]$Method = 'Get', [Parameter(Mandatory)][string]$Uri, [hashtable]$Headers, $BodyObject)
    try {
        if ($null -ne $BodyObject) {
            $json = $BodyObject | ConvertTo-Json -Depth 12
            $resp = Invoke-WebRequest -Uri $Uri -Method $Method -UseBasicParsing -TimeoutSec 180 -Headers $Headers -ContentType 'application/json' -Body ([Text.Encoding]::UTF8.GetBytes($json))
        } else {
            $resp = Invoke-WebRequest -Uri $Uri -Method $Method -UseBasicParsing -TimeoutSec 60 -Headers $Headers
        }
        return ([Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json)
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $msg = $_.ErrorDetails.Message }
        elseif ($_.Exception.Response) {
            try { $msg = (New-Object IO.StreamReader($_.Exception.Response.GetResponseStream(), [Text.Encoding]::UTF8)).ReadToEnd() } catch {}
        }
        throw $msg
    }
}

# Model ids the provider offers with this key. Lists do not say which models
# can read images, so obviously unrelated ones are dropped by name and the
# rest is for the user to pick from and try with Test-VisionModel.
function Get-VisionModelList {
    param([Parameter(Mandatory)][string]$Provider)
    $p = $script:VisionProviders[$Provider]
    $key = Get-VisionApiKey -Provider $Provider -IgnoreEnabled    # the settings window lists models even with AI switched off
    if ($p.Kind -eq 'anthropic') {
        $r = Invoke-VisionHttp -Uri "$($p.Base)/models?limit=1000" -Headers @{ 'x-api-key' = $key; 'anthropic-version' = '2023-06-01' }
        return @($r.data | Sort-Object created_at -Descending | ForEach-Object { [string]$_.id })
    }
    if ($Provider -eq 'gemini') {
        # Google's native list says which models generate content; the key goes in a header, not the URL.
        $r = Invoke-VisionHttp -Uri 'https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000' -Headers @{ 'x-goog-api-key' = $key }
        return @($r.models | Where-Object { $_.supportedGenerationMethods -contains 'generateContent' -and $_.name -notmatch 'embedding|aqa|imagen|veo|tts|audio' } | ForEach-Object { ([string]$_.name) -replace '^models/', '' } | Sort-Object -Descending)
    }
    $r = Invoke-VisionHttp -Uri "$($p.Base)/models" -Headers @{ Authorization = "Bearer $key" }
    return @($r.data | ForEach-Object { [string]$_.id } | Where-Object { $_ -notmatch 'embedding|whisper|tts|dall-e|audio|realtime|moderation|transcribe|sora|babbage|davinci|gpt-image' } | Sort-Object -Descending)
}

# Which model "預設模型" means right now, so the settings panel can say it.
# Claude: the same choice as photo_identify.ps1's Resolve-AnthropicModel --
# claude-haiku-5-5 while it is offered, otherwise the newest Haiku, then
# Sonnet, then Opus. Other services have no default (a model must be picked).
$script:AnthropicPreferredModel = 'claude-haiku-5-5'
function Get-VisionDefaultModel {
    param([Parameter(Mandatory)][string]$Provider, [string[]]$ModelList)
    if ($script:VisionProviders[$Provider].Kind -ne 'anthropic') { return '' }
    $list = @($ModelList)
    if ($list.Count -eq 0) {
        if (-not (Test-VisionApiKey $Provider)) { return $script:AnthropicPreferredModel }
        try { $list = @(Get-VisionModelList -Provider $Provider) } catch { return $script:AnthropicPreferredModel }
    }
    if ($list -contains $script:AnthropicPreferredModel) { return $script:AnthropicPreferredModel }
    foreach ($tier in 'haiku', 'sonnet', 'opus') { $m = @($list | Where-Object { $_ -match $tier })[0]; if ($m) { return $m } }
    return [string]@($list)[0]
}

function ConvertFrom-VisionAnswer {
    param([string]$Text)
    $t = ([string]$Text).Trim() -replace '(?s)^.*?```(?:json)?\s*', '' -replace '(?s)```.*$', ''
    try { return ($t | ConvertFrom-Json) } catch { throw "模型回傳的不是 JSON：$Text" }
}

# ---- a model the service has taken away (2026-11-30, asked by the clinic) ----
# A model chosen in 「AI 設定」, or the fixed default of the perio pano reading,
# can be retired by the service; every call then failed and everything fell back
# to manual checks. Now, with Claude, the call is made once more with a
# substitute: the newest model of the same tier (Haiku, Sonnet, Opus), else of a
# higher tier, never a lower one -- said once per run as a [提醒] line (the cost
# can differ). Other services do not say which of their models read images, so
# they get a plain message to pick another model instead.
if ($null -eq $script:VisionModelSubstitute) { $script:VisionModelSubstitute = @{} }    # retired id -> substitute, for the rest of this run (kept when this file is dot-sourced again)
$script:VisionLastSubstitute = $null   # the last call's @{ From; To }, or $null: callers can record which model really read it
function Test-VisionModelGone([string]$Message) { return ($Message -match 'not_found_error' -and $Message -match 'model') -or $Message -match 'model_not_found|does not exist|is not found|not supported for generateContent' }
function Find-VisionSubstituteModel {
    param([Parameter(Mandatory)][string]$Provider, [Parameter(Mandatory)][string]$Model)
    $list = @(Get-VisionModelList -Provider $Provider)    # newest first
    $tiers = 'haiku', 'sonnet', 'opus'
    $start = 0; for ($i = 0; $i -lt $tiers.Count; $i++) { if ($Model -match $tiers[$i]) { $start = $i; break } }
    for ($i = $start; $i -lt $tiers.Count; $i++) {
        $m = @($list | Where-Object { $_ -match $tiers[$i] -and $_ -ne $Model })[0]
        if ($m) { return [string]$m }
    }
    return $null
}

# Sends one image and a prompt, returns the parsed JSON answer. Throws on any
# failure (callers turn that into their own "could not read" result).
# -NoSubstitute: no stand-in model when this one is gone (the settings window's test).
function Invoke-VisionJson {
    param(
        [string]$ImagePath,
        [byte[]]$ImageBytes,
        [string]$MediaType,
        [Parameter(Mandatory)][string]$Prompt,
        [string]$Provider,
        [string]$Model,
        [int]$MaxTokens = 2000,
        [switch]$IgnoreEnabled,   # Test-VisionModel from the settings window
        [switch]$NoSubstitute
    )
    $script:VisionLastSubstitute = $null
    if (-not $Provider) { $s = Get-VisionSettings; $Provider = $s.Provider; if (-not $Model) { $Model = $s.Model } }
    $p = $script:VisionProviders[$Provider]
    if (-not $p) { throw "不認得的辨識服務：$Provider" }
    if ($ImagePath) {
        $ImageBytes = [IO.File]::ReadAllBytes($ImagePath)
        if (-not $MediaType) { $MediaType = if ([IO.Path]::GetExtension($ImagePath) -ieq '.png') { 'image/png' } else { 'image/jpeg' } }
    }
    if (-not $MediaType) { $MediaType = 'image/jpeg' }
    $b64 = [Convert]::ToBase64String($ImageBytes)
    $key = Get-VisionApiKey -Provider $Provider -IgnoreEnabled:$IgnoreEnabled

    if ($p.Kind -eq 'anthropic') {
        if (-not $Model) { $Model = if (Get-Command Resolve-AnthropicModel -ErrorAction SilentlyContinue) { Resolve-AnthropicModel -ApiKey $key } else { 'claude-haiku-5-5' } }
        # Already found gone earlier in this run: straight to its substitute.
        if (-not $NoSubstitute -and $script:VisionModelSubstitute.ContainsKey($Model)) { $script:VisionLastSubstitute = @{ From = $Model; To = $script:VisionModelSubstitute[$Model] }; $Model = $script:VisionModelSubstitute[$Model] }
        $body = [ordered]@{
            model = $Model; max_tokens = $MaxTokens
            messages = @([ordered]@{ role = 'user'; content = @(
                [ordered]@{ type = 'image'; source = [ordered]@{ type = 'base64'; media_type = $MediaType; data = $b64 } },
                [ordered]@{ type = 'text'; text = $Prompt }) })
        }
        $headers = @{ 'x-api-key' = $key; 'anthropic-version' = '2023-06-01' }
        try { $resp = Invoke-VisionHttp -Method Post -Uri "$($p.Base)/messages" -Headers $headers -BodyObject $body }
        catch {
            $err = $_.Exception.Message
            if ($NoSubstitute -or -not (Test-VisionModelGone $err)) { throw }
            $sub = $null; try { $sub = Find-VisionSubstituteModel -Provider $Provider -Model $Model } catch {}
            if (-not $sub) { throw "AI 模型 $Model 已經不能用（服務商下架了），也找不到同級或更高級的替代模型。請到健保附件工具的「AI 設定」換一個模型。" }
            Write-Host "[提醒] AI 模型 $Model 已經不能用（服務商下架了），這次自動改用 $sub（費用可能不同）。請到健保附件工具的「AI 設定」換成新的模型。"
            $script:VisionModelSubstitute[$Model] = $sub; $script:VisionLastSubstitute = @{ From = $Model; To = $sub }
            $body.model = $sub
            $resp = Invoke-VisionHttp -Method Post -Uri "$($p.Base)/messages" -Headers $headers -BodyObject $body
        }
        # content[0] can be a "thinking" block; the answer is the first text block.
        $textBlock = $resp.content | Where-Object { $_.type -eq 'text' } | Select-Object -First 1
        if (-not $textBlock) { throw "模型沒有回傳文字內容（stop_reason=$($resp.stop_reason)）" }
        return (ConvertFrom-VisionAnswer $textBlock.text)
    }

    if (-not $Model) { throw "還沒選 $($p.Label) 要用哪個模型，請先在設定裡選一個。" }
    # No token limit is sent: the vendors disagree on the parameter name for it.
    $body = [ordered]@{
        model = $Model
        messages = @([ordered]@{ role = 'user'; content = @(
            [ordered]@{ type = 'text'; text = $Prompt },
            [ordered]@{ type = 'image_url'; image_url = [ordered]@{ url = "data:$MediaType;base64,$b64" } }) })
    }
    try { $resp = Invoke-VisionHttp -Method Post -Uri "$($p.Base)/chat/completions" -Headers @{ Authorization = "Bearer $key" } -BodyObject $body }
    catch {
        if (Test-VisionModelGone $_.Exception.Message) { throw "AI 模型 $Model 已經不能用（服務商下架了或名稱不對）。請到健保附件工具的「AI 設定」換一個模型，按「測試」確認能用。" }
        throw
    }
    $content = $resp.choices[0].message.content
    if ($content -is [array]) { $content = (@($content | Where-Object { $_.type -eq 'text' } | ForEach-Object { $_.text }) -join '') }
    if (-not $content) { throw "模型沒有回傳文字內容" }
    return (ConvertFrom-VisionAnswer ([string]$content))
}

# Proves a provider/model pair can actually read a picture: sends a generated
# image of a random number and checks the number comes back.
function Test-VisionModel {
    param([Parameter(Mandatory)][string]$Provider, [string]$Model = '')
    $number = (Get-Random -Minimum 100000 -Maximum 999999).ToString()
    $bmp = New-Object System.Drawing.Bitmap(420, 140)
    try {
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        try {
            $g.Clear([System.Drawing.Color]::White)
            $font = New-Object System.Drawing.Font('Arial', 44, [System.Drawing.FontStyle]::Bold)
            $g.DrawString($number, $font, [System.Drawing.Brushes]::Black, 60, 30)
            $font.Dispose()
        } finally { $g.Dispose() }
        $ms = New-Object IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $bytes = $ms.ToArray(); $ms.Dispose()
    } finally { $bmp.Dispose() }
    try {
        $r = Invoke-VisionJson -ImageBytes $bytes -MediaType 'image/png' -Provider $Provider -Model $Model -IgnoreEnabled -NoSubstitute -Prompt '圖片裡有一串數字。只回傳一個JSON物件，不要其他文字：{"number": "你看到的數字"}'
        $seen = ([string]$r.number) -replace '\D', ''
        if ($seen -eq $number) { return [pscustomobject]@{ Ok = $true; Message = "可以用：模型正確讀出測試圖片上的數字。" } }
        return [pscustomobject]@{ Ok = $false; Message = "模型有回應，但讀出的數字不對（應為 $number，讀到 $seen），不建議使用。" }
    } catch {
        return [pscustomobject]@{ Ok = $false; Message = "不能用：$($_.Exception.Message)" }
    }
}
