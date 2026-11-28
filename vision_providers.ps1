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
function Get-VisionSettings {
    $s = Read-AttachmentSettings
    $provider = 'claude'; $model = ''
    if ($s.vision) {
        if ($s.vision.provider -and $script:VisionProviders.Contains([string]$s.vision.provider)) { $provider = [string]$s.vision.provider }
        if ($s.vision.model) { $model = [string]$s.vision.model }
    }
    return [pscustomobject]@{ Provider = $provider; Model = $model }
}

function Set-VisionSettings {
    param([Parameter(Mandatory)][string]$Provider, [string]$Model = '')
    if (-not $script:VisionProviders.Contains($Provider)) { throw "不認得的辨識服務：$Provider" }
    Save-AttachmentSetting -Name 'vision' -Value ([ordered]@{ provider = $Provider; model = $Model })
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

function Get-VisionApiKey {
    param([Parameter(Mandatory)][string]$Provider)
    $p = $script:VisionProviders[$Provider]
    $cred = Get-OrPromptWindowsCredential -Target $p.Target -DefaultUsername 'api'
    if (-not $cred) { throw "沒有 $($p.Label) 的 API key（使用者取消輸入）。" }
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
    $key = Get-VisionApiKey -Provider $Provider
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

# Sends one image and a prompt, returns the parsed JSON answer. Throws on any
# failure (callers turn that into their own "could not read" result).
function Invoke-VisionJson {
    param(
        [string]$ImagePath,
        [byte[]]$ImageBytes,
        [string]$MediaType,
        [Parameter(Mandatory)][string]$Prompt,
        [string]$Provider,
        [string]$Model,
        [int]$MaxTokens = 2000
    )
    if (-not $Provider) { $s = Get-VisionSettings; $Provider = $s.Provider; if (-not $Model) { $Model = $s.Model } }
    $p = $script:VisionProviders[$Provider]
    if (-not $p) { throw "不認得的辨識服務：$Provider" }
    if ($ImagePath) {
        $ImageBytes = [IO.File]::ReadAllBytes($ImagePath)
        if (-not $MediaType) { $MediaType = if ([IO.Path]::GetExtension($ImagePath) -ieq '.png') { 'image/png' } else { 'image/jpeg' } }
    }
    if (-not $MediaType) { $MediaType = 'image/jpeg' }
    $b64 = [Convert]::ToBase64String($ImageBytes)
    $key = Get-VisionApiKey -Provider $Provider

    if ($p.Kind -eq 'anthropic') {
        if (-not $Model) { $Model = if (Get-Command Resolve-AnthropicModel -ErrorAction SilentlyContinue) { Resolve-AnthropicModel -ApiKey $key } else { 'claude-haiku-5-5' } }
        $body = [ordered]@{
            model = $Model; max_tokens = $MaxTokens
            messages = @([ordered]@{ role = 'user'; content = @(
                [ordered]@{ type = 'image'; source = [ordered]@{ type = 'base64'; media_type = $MediaType; data = $b64 } },
                [ordered]@{ type = 'text'; text = $Prompt }) })
        }
        $resp = Invoke-VisionHttp -Method Post -Uri "$($p.Base)/messages" -Headers @{ 'x-api-key' = $key; 'anthropic-version' = '2023-06-01' } -BodyObject $body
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
    $resp = Invoke-VisionHttp -Method Post -Uri "$($p.Base)/chat/completions" -Headers @{ Authorization = "Bearer $key" } -BodyObject $body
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
        $r = Invoke-VisionJson -ImageBytes $bytes -MediaType 'image/png' -Provider $Provider -Model $Model -Prompt '圖片裡有一串數字。只回傳一個JSON物件，不要其他文字：{"number": "你看到的數字"}'
        $seen = ([string]$r.number) -replace '\D', ''
        if ($seen -eq $number) { return [pscustomobject]@{ Ok = $true; Message = "可以用：模型正確讀出測試圖片上的數字。" } }
        return [pscustomobject]@{ Ok = $false; Message = "模型有回應，但讀出的數字不對（應為 $number，讀到 $seen），不建議使用。" }
    } catch {
        return [pscustomobject]@{ Ok = $false; Message = "不能用：$($_.Exception.Message)" }
    }
}
