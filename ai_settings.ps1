# ai_settings.ps1
# The 「AI 設定」 window (the launcher's header button): whether this PC uses AI
# at all, which service and model read the photos and films, the API key, and
# a test that the model can read a picture. Same settings as the review page's
# 「設定」 panel (attachment_settings.json "vision"); the key goes through the
# usual Windows entry popup into Credential Manager and is never shown here.
#
#   powershell -ExecutionPolicy Bypass -File ai_settings.ps1
#
# Without a key, or with 「使用 AI 辨識」 unticked, the tool still works: the AI
# steps become manual checks (README「沒有 API key 也能用嗎？」).

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\vision_providers.ps1"
. "$PSScriptRoot\photo_identify.ps1"    # Resolve-AnthropicModel, for what 「預設模型」 is
Add-Type -AssemblyName System.Windows.Forms
[Windows.Forms.Application]::EnableVisualStyles()

$cur = Get-VisionSettings
$ids = @($script:VisionProviders.Keys)
$font = New-Object Drawing.Font('Microsoft JhengHei UI', 10)
$ink = [Drawing.Color]::FromArgb(30, 41, 59); $muted = [Drawing.Color]::FromArgb(100, 116, 139)
$good = [Drawing.Color]::FromArgb(26, 127, 55); $bad = [Drawing.Color]::FromArgb(190, 40, 46)

$f = New-Object Windows.Forms.Form
$f.Text = 'AI 設定'; $f.Font = $font; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ClientSize = New-Object Drawing.Size(600, 684); $f.BackColor = [Drawing.Color]::White; $f.TopMost = $true
try { $f.Icon = [Drawing.Icon]::ExtractAssociatedIcon("$PSScriptRoot\健保附件工具.exe") } catch {}
function Add-Label([string]$text, [int]$x, [int]$y, [int]$w = 560, [int]$h = 24, $color = $ink, [switch]$Bold) {
    $l = New-Object Windows.Forms.Label; $l.Text = $text; $l.Location = New-Object Drawing.Point($x, $y); $l.Size = New-Object Drawing.Size($w, $h); $l.ForeColor = $color
    if ($Bold) { $l.Font = New-Object Drawing.Font($font, [Drawing.FontStyle]::Bold) }
    $f.Controls.Add($l); return $l
}
function Add-Button([string]$text, [int]$x, [int]$y, [int]$w) {
    $b = New-Object Windows.Forms.Button; $b.Text = $text; $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 34)
    $f.Controls.Add($b); return $b
}

$use = New-Object Windows.Forms.CheckBox; $use.Text = '使用 AI 辨識'; $use.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 11, [Drawing.FontStyle]::Bold)
$use.Location = New-Object Drawing.Point(20, 16); $use.AutoSize = $true; $use.Checked = $cur.Enabled; $f.Controls.Add($use)
$null = Add-Label '用來讀口內照片上的健保卡姓名、判斷根尖片是術前還是術後、分辨咬翼片和根尖片、認出記錄表照片、牙周填表的 AI 初稿。不勾（或沒有 API key）也能用，這些改由人工在審核頁面比對。' 22 46 560 66 $muted

$null = Add-Label '使用哪一家' 20 124 100
$prov = New-Object Windows.Forms.ComboBox; $prov.DropDownStyle = 'DropDownList'; $prov.Location = New-Object Drawing.Point(120, 121); $prov.Size = New-Object Drawing.Size(230, 28)
foreach ($id in $ids) { [void]$prov.Items.Add($script:VisionProviders[$id].Label) }
$prov.Size = New-Object Drawing.Size(460, 28); $prov.DropDownWidth = 460
$prov.SelectedIndex = [Array]::IndexOf($ids, $cur.Provider); $f.Controls.Add($prov)
$keyState = Add-Label '' 460 124 130; $keyState.Visible = $false    # the list itself says which services have a key

$null = Add-Label 'API key' 20 166 100
$keyBtn = Add-Button '輸入／更換 API key' 120 160 230
$null = Add-Label '會跳出 Windows 的輸入視窗，key 只存在這台電腦的認證管理員。' 120 198 460 44 $muted

$null = Add-Label '模型' 20 252 100
$model = New-Object Windows.Forms.ComboBox; $model.DropDownStyle = 'DropDown'; $model.Location = New-Object Drawing.Point(120, 249); $model.Size = New-Object Drawing.Size(300, 28); $model.Text = $cur.Model; $f.Controls.Add($model)
$listBtn = Add-Button '載入模型清單' 430 245 150
$modelHint = Add-Label '' 120 282 460 44 $muted
# The perio form's pano reading can use a model of its own (2026-11-30, asked by the clinic).
$null = Add-Label '牙周環口片' 20 336 100
$perio = New-Object Windows.Forms.ComboBox; $perio.DropDownStyle = 'DropDown'; $perio.Location = New-Object Drawing.Point(120, 333); $perio.Size = New-Object Drawing.Size(300, 28); $perio.Text = $cur.PerioModel; $f.Controls.Add($perio)
$perioHint = Add-Label '' 120 366 460 44 $muted
# 2026-12-02, asked by the clinic: the AI tells bitewings from periapicals so a visit with 34001C and 34002C gets its films split.
$filmType = New-Object Windows.Forms.CheckBox; $filmType.Text = 'AI 判斷咬翼片／根尖片'; $filmType.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 10, [Drawing.FontStyle]::Bold)
$filmType.Location = New-Object Drawing.Point(20, 414); $filmType.AutoSize = $true; $filmType.Checked = $cur.FilmType; $f.Controls.Add($filmType)
$null = Add-Label '同一次就診有 34001C 和 34002C（或 34001C 分好幾個牙位）時，AI 看每張片子是咬翼片還是根尖片，先分到對的代碼；審核頁面仍可以按 C 或用代碼選單改。不勾就全部由人工分。' 40 440 540 66 $muted
$testBtn = Add-Button '測試這個模型能不能看圖' 120 516 230

$msg = Add-Label '' 20 560 560 60
$saveBtn = Add-Button '儲存' 370 632 100; $saveBtn.BackColor = [Drawing.Color]::FromArgb(43, 123, 185); $saveBtn.ForeColor = [Drawing.Color]::White; $saveBtn.FlatStyle = 'Flat'
$closeBtn = Add-Button '關閉' 480 632 100
$f.AcceptButton = $saveBtn; $f.CancelButton = $closeBtn

$script:dirty = $false
function Get-SelProvider { return $ids[$prov.SelectedIndex] }
# Several services can have a key at once; the one saved here is the one used.
# The list says which have a key and which is in use; each keeps its own model.
$script:saved = $cur.Provider; $script:models = $cur.Models; $script:perioModels = $cur.PerioModels; $script:refreshing = $false
function Update-ProviderItems {
    $script:refreshing = $true
    try {
        for ($i = 0; $i -lt $ids.Count; $i++) {
            $id = $ids[$i]
            $prov.Items[$i] = $script:VisionProviders[$id].Label + $(if (Test-VisionApiKey $id) { '　✓ 有 key' } else { '　（還沒有 key）' }) + $(if ($id -eq $script:saved) { '　← 目前使用' } else { '' })
        }
    } finally { $script:refreshing = $false }
}
function Set-Msg([string]$t, [bool]$ok = $true) { $msg.Text = $t; $msg.ForeColor = $(if ($ok) { $good } else { $bad }) }
function Update-View {
    $p = Get-SelProvider; $has = Test-VisionApiKey $p
    $keyState.Text = $(if ($has) { '✓ 已輸入 API key' } else { '還沒有 API key' }); $keyState.ForeColor = $(if ($has) { $good } else { $bad })
    $modelHint.Text = $(if ($script:VisionProviders[$p].Kind -eq 'anthropic') { '照片、根尖片、記錄表用這個。空白＝預設模型（Haiku）。' } else { '這家要選一個能看圖的模型；選好後按「測試」。' })
    $perioHint.Text = $(if ($script:VisionProviders[$p].Kind -eq 'anthropic') { '牙周填表 AI 判讀環口片用這個。空白＝claude-haiku-5-5；要更準可以選 claude-sonnet-5-5（比較貴）。' } else { '牙周填表 AI 判讀環口片用這個。空白＝跟上面照片用同一個。' })
    foreach ($c in $prov, $keyBtn, $model, $listBtn, $testBtn, $perio, $filmType) { $c.Enabled = $use.Checked }
}
function Invoke-Busy([scriptblock]$work) {
    $f.Cursor = [Windows.Forms.Cursors]::WaitCursor; $f.Enabled = $false; [Windows.Forms.Application]::DoEvents()
    try { & $work } catch { Set-Msg "失敗：$($_.Exception.Message)" $false } finally { $f.Enabled = $true; $f.Cursor = [Windows.Forms.Cursors]::Default }
}

$use.Add_CheckedChanged({ $script:dirty = $true; Update-View; Set-Msg $(if ($use.Checked) { '按「儲存」後開始使用 AI 辨識。' } else { '按「儲存」後這台電腦不使用 AI：照片、根尖片、記錄表改由人工比對。API key 不會刪除，之後可以再打開。' }) })
$prov.Add_SelectedIndexChanged({ if ($script:refreshing) { return }; $script:dirty = $true; $model.Items.Clear(); $perio.Items.Clear(); $model.Text = [string]$script:models[(Get-SelProvider)]; $perio.Text = [string]$script:perioModels[(Get-SelProvider)]; Update-View; Set-Msg '' })
$model.Add_TextChanged({ $script:dirty = $true })
$perio.Add_TextChanged({ $script:dirty = $true })
$filmType.Add_CheckedChanged({ $script:dirty = $true; Set-Msg $(if ($filmType.Checked) { '按「儲存」後，下次找片時 AI 會先把咬翼片和根尖片分到 34002C／34001C。' } else { '按「儲存」後，34001C／34002C 的片子改成全部由人工分配。' }) })
$keyBtn.Add_Click({
    $p = Get-SelProvider
    $f.TopMost = $false
    try { $ok = Request-VisionApiKey -Provider $p } finally { $f.TopMost = $true }
    Update-View; Update-ProviderItems
    if ($ok) { Set-Msg "已儲存 $($script:VisionProviders[$p].Label) 的 API key。建議按「測試」確認能用。" } else { Set-Msg '沒有儲存 API key（已取消）。' $false }
})
$listBtn.Add_Click({
    $p = Get-SelProvider
    if (-not (Test-VisionApiKey $p)) { Set-Msg '請先輸入 API key。' $false; return }
    Invoke-Busy {
        $list = @(Get-VisionModelList -Provider $p)
        $model.Items.Clear(); foreach ($m in $list) { [void]$model.Items.Add($m) }
        $perio.Items.Clear(); foreach ($m in $list) { [void]$perio.Items.Add($m) }
        $def = Get-VisionDefaultModel -Provider $p -ModelList $list
        Set-Msg "載入 $($list.Count) 個模型。清單不會標示哪些能看圖，選好後請按「測試」。$(if ($def) { "（預設模型目前是 $def）" })"
        if ($list.Count) { $model.DroppedDown = $true }
    }
})
$testBtn.Add_Click({
    $p = Get-SelProvider
    if (-not (Test-VisionApiKey $p)) { Set-Msg '請先輸入 API key。' $false; return }
    if ($script:VisionProviders[$p].Kind -ne 'anthropic' -and -not $model.Text.Trim()) { Set-Msg '這家要先選一個模型。' $false; return }
    Set-Msg '測試中（送一張自動產生的數字圖片，不含任何病患資料）…'
    Invoke-Busy { $t = Test-VisionModel -Provider $p -Model $model.Text.Trim(); Set-Msg $t.Message $t.Ok }
})
$saveBtn.Add_Click({
    $p = Get-SelProvider; $m = $model.Text.Trim()
    if ($use.Checked -and $script:VisionProviders[$p].Kind -ne 'anthropic' -and -not $m) { Set-Msg '這家要先選一個模型再儲存。' $false; return }
    $pm = $perio.Text.Trim()
    Set-VisionSettings -Provider $p -Model $m -Enabled $use.Checked -PerioModel $pm -FilmType $filmType.Checked
    $script:dirty = $false; $script:saved = $p; $script:models[$p] = $m; $script:perioModels[$p] = $pm; Update-ProviderItems
    $state = if (-not $use.Checked) { '不使用 AI（改人工比對）' } elseif (Test-VisionApiKey $p) { "使用 $($script:VisionProviders[$p].Label) $(if ($m) { $m } else { '預設模型' })" } else { "選了 $($script:VisionProviders[$p].Label)，但還沒有 API key，所以暫時不會用 AI" }
    Set-Msg "已儲存：$state。下次找片或打開牙周填表時生效。" ($use.Checked -eq $false -or (Test-VisionApiKey $p))
})
$f.Add_FormClosing({
    param($s, $e)
    if ($script:dirty -and [Windows.Forms.MessageBox]::Show($f, '有修改還沒儲存，要直接關閉嗎？', 'AI 設定', 'YesNo', 'Question') -ne 'Yes') { $e.Cancel = $true }
})

Update-View; Update-ProviderItems
$script:dirty = $false
Set-Msg $(if (-not $cur.Enabled) { '目前：不使用 AI（改人工比對）。' } elseif (Test-VisionApiKey $cur.Provider) { "目前使用：$($script:VisionProviders[$cur.Provider].Label) $(if ($cur.Model) { $cur.Model } else { '預設模型' })。有好幾家的 key 時，在「使用哪一家」選好按「儲存」就換過去。" } else { "目前選的是 $($script:VisionProviders[$cur.Provider].Label)，但還沒有 API key。" }) ([bool](-not $cur.Enabled -or (Test-VisionApiKey $cur.Provider)))
[void]$f.ShowDialog()
