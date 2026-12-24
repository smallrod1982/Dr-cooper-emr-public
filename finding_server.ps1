# finding_server.ps1
# The X-ray finding page (2026-12-04, the clinic: 「程式可以多一個病例輸入視窗 左邊
# 顯示X光片 右邊輸入病例 然後直接寫入cooper」): the doctor picks their name, sees
# the X-ray lines whose finding is still the bare template (xray_finding_check.ps1),
# the visit's films on the left, the template to fill in on the right, and
# writes it into Cooper's chart (cooper_chart_write.ps1 -- read its header for
# what is written and the checks made before every write).
#
#   powershell -ExecutionPolicy Bypass -File finding_server.ps1     (32-bit PowerShell: VFP, Dimaxis and EzDent drivers)
#
# Started by the launcher's 「填寫 finding」 button. Serves http://localhost:8790/
# and nothing outside this computer can reach it.
#
# Practice mode is the default: writes go to a copy of op_opasm under
# xray_staging\finding_practice, never to Cooper. The page's switch turns real
# writing on (kept in attachment_settings.json as findingWriteLive, per PC).
#
# Films: the visit day's films from Dimaxis (periapicals, bitewings, Dimaxis
# panos; as PNG with Dimaxis's own display steps, see Export-VisitXraysHq) and, for the pano codes, EzDent-i's pano of that day (an older one,
# with its date shown, when that day has none); if neither has anything, the
# images already attached to the visit in Cooper. Kept in xray_staging\finding_films.
#
# AI drafts (2026-12-08, finding_ai.ps1; pano codes only): 「批次 AI 草稿」 sends the pano of each
# line to the AI service of 「AI 設定」 and keeps what it reads as a draft. A draft
# never reaches Cooper by itself: the page shows it in dashed boxes and writes
# only after the dentist confirms. The draft of a line is dropped once the line
# is really written.

param(
    [int]$Port = 8790,
    [switch]$NoAutoOpen,
    [switch]$ForcePractice     # testing: practice mode whatever the setting says
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
try {
    . "$PSScriptRoot\site_config.ps1"
    Assert-CooperReachable
    . "$PSScriptRoot\dbflib.ps1"
    . "$PSScriptRoot\fastdbf.ps1"
    . "$PSScriptRoot\xray_finding_check.ps1"
    . "$PSScriptRoot\cooper_chart_write.ps1"
    . "$PSScriptRoot\dimaxis_sql_export.ps1"
    . "$PSScriptRoot\ezdent_pano_sql.ps1"
    . "$PSScriptRoot\willmaster_export.ps1"
    . "$PSScriptRoot\idixel_export.ps1"
    . "$PSScriptRoot\finding_ai.ps1"
} catch { Write-Host "執行中斷：$($_.Exception.Message)"; exit 1 }

# Clears this PC's old exported films, lists and logs (cleanup_old_files.ps1; 90 days unless set otherwise).
try { & "$PSScriptRoot\cleanup_old_files.ps1" -Auto } catch { Write-Host "自動清理沒有完成（不影響使用）：$($_.Exception.Message)" }
$filmDir = Join-Path $PSScriptRoot 'xray_staging\finding_films'
$token = [guid]::NewGuid().ToString('N')
$settingsPath = "$PSScriptRoot\attachment_settings.json"
$panoCodes = @('34004C', '012711')

function Get-FindingLive {
    if ($ForcePractice) { return $false }
    if (-not (Test-Path -LiteralPath $settingsPath)) { return $false }
    try { $s = [IO.File]::ReadAllText($settingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ($s.PSObject.Properties['findingWriteLive']) { return [bool]$s.findingWriteLive } } catch {}
    return $false
}
function Set-FindingLive([bool]$On) {
    $s = New-Object psobject
    if (Test-Path -LiteralPath $settingsPath) { $s = [IO.File]::ReadAllText($settingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json }
    if ($s.PSObject.Properties['findingWriteLive']) { $s.findingWriteLive = $On } else { $s | Add-Member -NotePropertyName findingWriteLive -NotePropertyValue $On }
    [IO.File]::WriteAllText($settingsPath, ($s | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
}

# The list of the range last asked for; a write is only accepted for a line in it.
$script:Rows = @{}; $script:Done = @{}
function Get-FindingList([datetime]$From, [datetime]$To) {
    $res = Find-UnwrittenFindings -StartDate $From -EndDate $To
    $script:Rows = @{}
    foreach ($r in $res.Rows) { $script:Rows[[string]$r.LineIkey] = $r }
    $today = (Get-Date).ToString('yyyy/MM/dd')
    $drafted = $null; try { $drafted = Get-FindingDraftKeys } catch { Write-Host "讀不到 AI 草稿的資料夾：$($_.Exception.Message)" }
    $out = foreach ($r in $res.Rows) {
        $o = [ordered]@{ id = [string]$r.LineIkey; pid = $r.Pid; visitNo = $r.VisitNo; name = $r.Name; date = $r.Date; today = ($r.Date -eq $today); doctor = $r.Doctor
            code = $r.Code; pano = ($r.Code -in $panoCodes); codeName = $r.CodeName; tooth = $r.Tooth; state = $r.State; elsewhere = [bool]$r.Elsewhere; inList = [bool]$r.InList; sign = [string]$r.Sign
            text = $r.OText; template = $r.Template }
        if ($drafted -and $drafted.Contains([string]$r.LineIkey)) { $d = Read-FindingDraft $r.LineIkey; if ($d -and [string]$d.code -eq [string]$r.Code) { $o.ai = $d } }
        $o
    }
    return [ordered]@{ rows = @($out); total = $res.Total; from = $From.ToString('yyyy-MM-dd'); to = $To.ToString('yyyy-MM-dd') }
}

# ---- films ----
$script:DxConn = $null; $script:DxFailedAt = [datetime]::MinValue; $script:DxError = ''
$script:EzConn = $null; $script:EzFailedAt = [datetime]::MinValue; $script:EzError = ''
$script:WmConn = $null; $script:WmFailedAt = [datetime]::MinValue; $script:WmError = ''
$script:FilmsByVisit = @{}
function Get-VisitFilms($r) {
    $vkey = "$($r.Pid)_$($r.Roc)_$('{0:D3}' -f $r.VisitNo)"
    if ($script:FilmsByVisit.ContainsKey($vkey)) { return $script:FilmsByVisit[$vkey] }
    $ymd = $r.Date -replace '/', ''
    $films = New-Object System.Collections.ArrayList; $notes = New-Object System.Collections.ArrayList
    # Will-Master (a clinic whose films are all in it, 2026-12-10): that day's
    # films, and for the pano codes an older pano when the day has none.
    # i-Dixel (with RAY's panoramics, 2026-12-24) goes the same way; $script:WmConn is whichever.
    $ix = $script:Site.XraySystem -eq 'idixel'
    $wm = $ix -or $script:Site.XraySystem -eq 'willmaster'
    $wmName = $(if ($ix) { 'i-Dixel' } else { 'Will-Master' })
    if ($wm) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:WmConn) {
                    if (((Get-Date) - $script:WmFailedAt).TotalSeconds -lt 60) { throw $script:WmError }
                    try { $script:WmConn = $(if ($ix) { Connect-IDixelFilms } else { Connect-WillMasterDb -NoPrompt }) } catch { $script:WmFailedAt = Get-Date; $script:WmError = "連不到 $wmName 的$(if ($ix) { "影像資料夾" } else { "資料庫" })（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:WmError }
                }
                if ($ix) { $got = @(Export-IDixelVisitFilms -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey) }
                else { $got = @(Export-WillMasterVisitFilms -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey) }
                if (@($got | Where-Object { $_ -match '_PAN_' }).Count -eq 0 -and ($r.Code -in $panoCodes -or $got.Count -eq 0)) {
                    if ($ix) { $got += @(Export-IDixelVisitPano -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes)) }
                    else { $got += @(Export-WillMasterVisitPano -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes)) }
                }
                foreach ($f in $got) {
                    $d = $(if ($f -match '_(?:PAN|INTRA)_(\d{4})(\d{2})(\d{2})_[WMR]') { "$($Matches[1])/$($Matches[2])/$($Matches[3])" } else { $r.Date })
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = $(if ($f -match '_PAN_') { '環口片' } else { '根尖片／咬翼片' }); date = $d; source = $(if ($ix) { Get-IDixelFileSource $f } else { 'Will-Master' }); older = ($d -ne $r.Date) })
                    if ($ix) { $t = Get-IDixelFilmNote $f; if ($t) { [void]$notes.Add($t) } }
                }
                if ($ix) { foreach ($t in @(Receive-IDixelNotes $script:WmConn)) { [void]$notes.Add($t) } }
                break
            } catch {
                if ($script:WmConn) { try { $script:WmConn.Close() } catch {}; $script:WmConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # Dimaxis: that day's films.
    if (-not $wm -and $script:Site.DimaxisDsn) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:DxConn) {
                    if (((Get-Date) - $script:DxFailedAt).TotalSeconds -lt 60) { throw $script:DxError }
                    try { $script:DxConn = Connect-DimaxisSolidDb } catch { $script:DxFailedAt = Get-Date; $script:DxError = "連不到 Dimaxis 的資料庫（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:DxError }
                }
                # PNG, with Dimaxis's own display steps (Export-VisitXraysHq): the JPEGs made for attaching are too rough to read a film from.
                foreach ($f in @(Export-VisitXraysHq -Conn $script:DxConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey)) {
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = $(if ($f -match '_PAN_') { '環口片' } else { '根尖片／咬翼片' }); date = $r.Date; source = 'Dimaxis' })
                }
                break
            } catch {
                if ($script:DxConn) { try { $script:DxConn.Close() } catch {}; $script:DxConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # EzDent-i: the pano, for the pano codes (or when Dimaxis had nothing).
    if (-not $wm -and ($r.Code -in $panoCodes -or $films.Count -eq 0)) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:EzConn) {
                    if (((Get-Date) - $script:EzFailedAt).TotalSeconds -lt 60) { throw $script:EzError }
                    try { $script:EzConn = Connect-EzDentPanoDb -NoPrompt } catch { $script:EzFailedAt = Get-Date; $script:EzError = "連不到 EzDent-i 的資料庫（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:EzError }
                }
                foreach ($f in @(Export-VisitPanoSql -Conn $script:EzConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes))) {
                    $d = $(if ($f -match '_PAN_(\d{4})(\d{2})(\d{2})_') { "$($Matches[1])/$($Matches[2])/$($Matches[3])" } else { $r.Date })
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = '環口片'; date = $d; source = 'EzDent-i'; older = ($d -ne $r.Date) })
                }
                break
            } catch {
                if ($script:EzConn) { try { $script:EzConn.Close() } catch {}; $script:EzConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # Nothing from either: what is already attached to the visit in Cooper.
    if ($films.Count -eq 0) {
        try {
            $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$($r.Pid)|$($r.VisitNo)"))
            foreach ($a in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('檔名', 'FILE_PATH'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
                $src = Join-Path (ConvertTo-CooperLocalPath $a[1].Trim()) $a[0].Trim().ToLower()
                if ($src -notmatch '\.jpe?g$' -or -not (Test-Path -LiteralPath $src)) { continue }
                if (-not (Test-Path -LiteralPath $filmDir)) { New-Item -ItemType Directory -Path $filmDir -Force | Out-Null }
                $name = "{0}_ATT_{1}.jpg" -f $vkey, ([IO.Path]::GetFileNameWithoutExtension($src) -replace '[^A-Za-z0-9]', '')
                Copy-Item -LiteralPath $src -Destination (Join-Path $filmDir $name) -Force
                [void]$films.Add([ordered]@{ file = $name; kind = '已附在 Cooper 的圖'; date = $r.Date; source = 'Cooper' })
            }
        } catch { [void]$notes.Add("讀不到 Cooper 已附的圖：$($_.Exception.Message)") }
    }
    $res = [ordered]@{ films = @($films); notes = @($notes) }
    if ($films.Count -gt 0 -or $notes.Count -eq 0) { $script:FilmsByVisit[$vkey] = $res }    # a failed look-up is tried again next time
    return $res
}

# ---- AI draft of one line ----
# Only the pano codes, and only the pano (2026-12-08, the clinic: 「AI 判讀 只要判讀
# 環口片」): one film, that day's, else the older one EzDent gave (its date goes
# into the draft). Periapicals and bitewings are never sent.
function New-FindingAiDraft($r, [bool]$Fresh) {
    if ($r.Code -notin $panoCodes) { throw 'AI 只判讀環口片，這一筆不是環口片的代碼' }
    $vf = Get-VisitFilms $r
    $f = @(@($vf.films) | Where-Object { $_.kind -eq '環口片' } | Sort-Object { [bool]$_.older })[0]
    if (-not $f) { throw ('找不到這位病人的環口片' + $(if (@($vf.notes).Count) { '：' + (@($vf.notes) -join '；') } else { '' })) }
    try { $rd = Get-FindingPanoReading -ImagePath (Join-Path $filmDir $f.file) -Fresh:$Fresh } catch { throw "AI 判讀失敗：$($_.Exception.Message)" }
    if (-not $rd.film_ok) { throw ('AI 認為這張不是環口片，沒有產生草稿' + $(if ([string]$rd.note) { "（$([string]$rd.note)）" } else { '' })) }
    return [ordered]@{
        version = 2; lineIkey = [int]$r.LineIkey; code = [string]$r.Code
        at = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME
        model = [string]$rd.model; filmDate = [string]$f.date
        olderFilm = $(if ($f.older) { [string]$f.date } else { '' })
        fields = $rd.fields; boneLoss = $rd.bone_loss; periodontal = $rd.periodontal; notes = @(@([string]$rd.note) | Where-Object { $_ })
    }
}

function Send-Bytes($ctx, [int]$code, [string]$type, [byte[]]$bytes) {
    $ctx.Response.StatusCode = $code
    $ctx.Response.ContentType = $type
    $ctx.Response.Headers['Cache-Control'] = 'no-store'
    $ctx.Response.ContentLength64 = $bytes.Length
    $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    $ctx.Response.OutputStream.Close()
}
function Send-Json($ctx, [int]$code, $obj) { Send-Bytes $ctx $code 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes(($obj | ConvertTo-Json -Depth 8 -Compress))) }
function Read-Body($req) { (New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)).ReadToEnd() | ConvertFrom-Json }

$listener = New-Object Net.HttpListener
$url = "http://localhost:$Port/"
$listener.Prefixes.Add($url)
try { $listener.Start() } catch { Write-Host "執行中斷：無法啟動 finding 填寫頁面（$url），可能已經有一個開著：$($_.Exception.Message)"; exit 1 }
# Practice starts from a fresh copy of the table each time (so the same line can be practised on again).
if (-not (Get-FindingLive)) { Write-Host '準備練習用的複本…'; try { [void](New-ChartPracticeCopy) } catch { Write-Host "執行中斷：做不出練習用的複本：$($_.Exception.Message)"; exit 1 } }
Write-Host $(if (Get-FindingLive) { '正式模式：按「寫入」會寫進 Cooper 的病歷。' } else { '練習模式：按「寫入」只會寫到複本，不會動到 Cooper。' })
Write-Host "AI 草稿存在：$(Get-FindingDraftDir)$(if ($script:Site.PerioFormsFallback) { '（連不到共用資料夾，這次存在這台電腦，別台電腦看不到）' } else { '' })"
Write-Host "finding 填寫頁面已就緒：$url"
if (-not $NoAutoOpen) { Start-Process $url }

while ($listener.IsListening) {
    try { $ctx = $listener.GetContext() } catch { break }
    try {
        $req = $ctx.Request; $path = $req.Url.AbsolutePath; $q = $req.QueryString
        $isPost = $req.HttpMethod -eq 'POST'
        if ($isPost -and $req.Headers['X-Finding-Token'] -ne $token) { Send-Json $ctx 403 @{ error = '頁面已過期，請重新整理' }; continue }
        if ($path -eq '/') {
            $html = [IO.File]::ReadAllText("$PSScriptRoot\finding_form.html", [Text.Encoding]::UTF8).Replace('/*__FINDING_API__*/', "const FINDING_API = { token: `"$token`" };")
            Send-Bytes $ctx 200 'text/html; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($html))
        } elseif ($path -eq '/api/list') {
            if ($q['t'] -ne $token) { Send-Json $ctx 403 @{ error = 'token' }; continue }
            $from = (Get-Date -Day 1).Date.AddMonths(-1); $to = (Get-Date).Date
            if ($q['from']) { $from = [datetime]::ParseExact($q['from'], 'yyyy-MM-dd', $null) }
            if ($q['to']) { $to = [datetime]::ParseExact($q['to'], 'yyyy-MM-dd', $null) }
            if ($from -gt $to) { Send-Json $ctx 400 @{ error = '開始日期不能晚於結束日期。' }; continue }
            $list = Get-FindingList $from $to
            $list.live = (Get-FindingLive)
            Send-Json $ctx 200 $list
        } elseif ($path -eq '/api/mode' -and $isPost) {
            $body = Read-Body $req
            if ($ForcePractice -and $body.live) { Send-Json $ctx 400 @{ error = '這次是用測試方式啟動的，只能練習模式。' }; continue }
            Set-FindingLive ([bool]$body.live)
            if (-not $body.live) { [void](New-ChartPracticeCopy) }
            Write-Host $(if ($body.live) { '切換成正式模式：之後按「寫入」會寫進 Cooper 的病歷。' } else { '切換成練習模式：不會寫進 Cooper。' })
            Send-Json $ctx 200 @{ live = (Get-FindingLive) }
        } elseif ($path -eq '/api/films') {
            if ($q['t'] -ne $token) { Send-Json $ctx 403 @{ error = 'token' }; continue }
            $r = $script:Rows[[string]$q['id']]
            if (-not $r) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            Send-Json $ctx 200 (Get-VisitFilms $r)
        } elseif ($path -eq '/api/film') {
            if ($q['t'] -ne $token) { Send-Json $ctx 403 @{ error = 'token' }; continue }
            $name = [string]$q['f']
            if ($name -notmatch '^[A-Za-z0-9_]+\.(jpg|png)$') { Send-Json $ctx 400 @{ error = 'name' }; continue }
            $f = Join-Path $filmDir $name
            if (-not (Test-Path -LiteralPath $f)) { Send-Json $ctx 404 @{ error = 'not found' }; continue }
            Send-Bytes $ctx 200 $(if ($name -like '*.png') { 'image/png' } else { 'image/jpeg' }) ([IO.File]::ReadAllBytes($f))
        } elseif ($path -eq '/api/write' -and $isPost) {
            $body = Read-Body $req
            $r = $script:Rows[[string]$body.id]
            if (-not $r) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            $live = Get-FindingLive
            # The page says which mode it believes it is in; a write meant as practice must never land in Cooper.
            if ([bool]$body.live -ne $live) { Send-Json $ctx 409 @{ error = '模式已經改了（練習／正式），請重新整理頁面。' }; continue }
            # A text that began as an AI draft: the page sends it only after the dentist confirmed it; the log says so.
            $by = [string]$body.by + $(if ($body.ai) { '（AI 草稿，醫師確認後寫入）' } else { '' })
            try {
                $w = Set-CooperFinding -LineIkey $r.LineIkey -ExpectedOld ([string]$body.expectedOld) -NewText ([string]$body.text) -Template ([string]$r.Template) -By $by -Practice:(-not $live)
            } catch { Send-Json $ctx 400 @{ error = $_.Exception.Message }; continue }
            Write-Host ("{0}{5}：{1} {2} {3}（{4}）" -f $(if ($live) { '已寫入 Cooper' } else { '練習寫入（複本）' }), $r.Date, $r.Pid, $r.Code, $by, $(if ($w.Rewrite) { '（改寫剛才寫的）' } else { '' }))
            # Written for real: the draft has done its work. (Practice keeps it, to practise on again.)
            if ($live) { try { Remove-FindingDraft $r.LineIkey } catch {} }
            Send-Json $ctx 200 @{ ok = $true; live = $live }
        } elseif ($path -eq '/api/ai/info') {
            Send-Json $ctx 200 (Get-PerioAiModelInfo)
        } elseif ($path -eq '/api/ai/draft' -and $isPost) {
            # Blocks this single-threaded server while the AI reads (about half a minute); the page waits.
            $body = Read-Body $req
            $r = $script:Rows[[string]$body.id]
            if (-not $r) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            if ([string]$r.Sign) { Send-Json $ctx 400 @{ error = '這次就診的電子病歷已經送到待簽區，不產生草稿' }; continue }
            Write-Host "AI 判讀 X 光片產生草稿：$($r.Date) $($r.Pid) $($r.Code)"
            try { $draft = New-FindingAiDraft $r ([bool]$body.fresh) } catch { Send-Json $ctx 502 @{ error = [string]$_.Exception.Message }; continue }
            try { Save-FindingDraft $r.LineIkey $draft } catch { Send-Json $ctx 500 @{ error = "草稿存不進去（$(Get-FindingDraftDir)）：$($_.Exception.Message)" }; continue }
            Send-Json $ctx 200 $draft
        } else {
            Send-Json $ctx 404 @{ error = 'not found' }
        }
    } catch {
        Write-Host "處理 $($ctx.Request.Url.AbsolutePath) 時發生錯誤：$($_.Exception.Message)"
        try { Send-Json $ctx 500 @{ error = $_.Exception.Message } } catch { try { $ctx.Response.Close() } catch {} }
    }
}
