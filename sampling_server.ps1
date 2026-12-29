# sampling_server.ps1
# The 「檢查抽審資料」 page (2026-12-28, the clinic: 「新增一個「檢查抽審資料」按鈕，點擊後
# 可調出…抽審病歷，讓醫師檢視 X 光片與病歷內容是否有誤。抽審名單目前僅支援手動匯入」): the
# cases 健保署 drew, by doctor; the pictures attached in Cooper and the films on the
# left, the chart on the right. The chart's texts can be corrected there and written into Cooper
# (same day: 「可以看病歷內容 且可以修改 > 寫入cooper」), under the rules of Set-CooperChartText in
# cooper_chart_write.ps1; codes, teeth and attachments only in Cooper. Practice or live is
# the finding page's switch (findingWriteLive in attachment_settings.json, per PC).
#
#   powershell -ExecutionPolicy Bypass -File sampling_server.ps1     (32-bit PowerShell: the film databases' drivers)
#
# Started by the launcher's button. Serves http://localhost:8791/; nothing outside this
# computer can reach it. How a drawn case is found in Cooper: sampling_data.ps1.

param([int]$Port = 8791, [switch]$NoAutoOpen, [switch]$ForcePractice, [ValidateSet('', 'changes')][string]$Page = '')    # -ForcePractice: testing, whatever the setting says
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
try {
    . "$PSScriptRoot\site_config.ps1"
    Assert-CooperReachable
    foreach ($f in 'dbflib', 'fastdbf', 'cooper_list_make', 'nhi_rules', 'attachment_gaps', 'xray_finding_check', 'cooper_chart_write', 'dimaxis_sql_export', 'ezdent_pano_sql', 'willmaster_export', 'idixel_export', 'visit_films', 'sampling_data') { . "$PSScriptRoot\$f.ps1" }
} catch { Write-Host "執行中斷：$($_.Exception.Message)"; exit 1 }
try { & "$PSScriptRoot\cleanup_old_files.ps1" -Auto } catch { Write-Host "自動清理沒有完成（不影響使用）：$($_.Exception.Message)" }

$filmDir = Join-Path $PSScriptRoot 'xray_staging\finding_films'    # shared with the finding page, cleared with it
$panoCodes = @('34004C', '012711')    # visit_films.ps1 reads both
$olderPanoOk = $panoOkCodes + $panoRequiredCodes + $perioXrayCodes + $sameDayPanoCodes + $panoCodes
$token = [guid]::NewGuid().ToString('N')
$script:Cases = @{}; $script:Checked = @{}; $script:PracticeReady = $false

function Get-LoadedCases([string]$Month, [switch]$Fresh) {
    if ($Fresh) { $script:PracticeReady = $false; $script:GapsBase = $null; $script:FilmsByVisit = @{} }    # the doctor may just have corrected the chart
    if ($Fresh -or -not $script:Cases.ContainsKey($Month)) { $script:Cases[$Month] = @(Get-SamplingCases $Month); $script:Checked[$Month] = $false }
    return $script:Cases[$Month]
}
function Get-LoadedCase([string]$Month, [string]$Id) { return @(@($script:Cases[$Month]) | Where-Object { $_ -and $_.Id -eq $Id })[0] }
function ConvertTo-CaseJson($c) {
    return [ordered]@{ id = $c.Id; class = $c.Class; serial = $c.Serial; pid = $c.Pid; name = $c.Name; birth = $c.Birth; age = $c.Age; sex = $c.Sex; from = $c.From; to = $c.To; doctor = $c.Doctor
        visits = @($c.Visits | ForEach-Object { [ordered]@{ date = $_.date; doctor = $_.doctor; inCase = $_.inCase; exam = $_.exam; sign = (Get-CooperSignState -PatientId $c.Pid -VisitNo $_.visitNo); lines = @($_.lines); drugs = @($_.drugs) } })
        warn = [string[]]@($c.Warn) }
}
# The pictures of a case: what is attached in Cooper (what goes to 健保署), and the films in the X-ray systems.
function Get-CaseImages($c) {
    $att = New-Object System.Collections.ArrayList; $films = New-Object System.Collections.ArrayList; $notes = New-Object System.Collections.ArrayList
    for ($vi = 0; $vi -lt @($c.Visits).Count; $vi++) {
        $v = @($c.Visits)[$vi]
        for ($i = 0; $i -lt @($v.attached).Count; $i++) { $a = @($v.attached)[$i]; if ($a.Name -match '\.(jpe?g|png)$' -and (Test-Path -LiteralPath (Get-SamplingAttachedPath $a))) { [void]$att.Add([ordered]@{ v = $vi; i = $i; name = $a.Name; tooth = $a.Fdi; date = $v.date; inCase = $v.inCase }) } }
        $codes = @($v.lines | ForEach-Object { $_.codes; $_.item }) + @($v.exam)
        $code = $(if (@($codes | Where-Object { $_ -in $olderPanoOk }).Count) { $panoCodes[0] } else { '' })
        $got = Get-VisitFilms ([pscustomobject]@{ Pid = $c.Pid; Roc = $v.roc; VisitNo = $v.visitNo; Date = $v.date; Code = $code }) -FilmsOnly
        foreach ($f in $got.films) { if (-not @($films | Where-Object { $_.kind -eq $f.kind -and $_.date -eq $f.date -and $f.older }).Count) { [void]$films.Add($f) } }    # the same older pano, found for two visits
        foreach ($n in $got.notes) { if (-not $notes.Contains($n)) { [void]$notes.Add($n) } }
    }
    return [ordered]@{ attached = @($att); films = @($films); notes = [string[]]@($notes) }
}

# Checked rows -> saved when all of them were found (or the user took the ones that were), and what the page says about it.
function Import-SamplingRows([string]$Month, $Rows, [bool]$Force) {
    $was = @(); if ($Month -in @(Get-SamplingMonths)) { $was = @((Read-SamplingList $Month).cases | ForEach-Object { "$($_.class)|$($_.serial)" }) }
    $res = Resolve-SamplingRows $Month $Rows
    $save = $res.Cases.Count -gt 0 -and ($res.Problems.Count -eq 0 -or $Force)
    if ($save) { Save-SamplingList $Month $res.Cases; $script:Cases.Remove($Month); Write-Host "匯入 $Month 抽審名單：$($res.Cases.Count) 筆" }
    $now = @($res.Cases | ForEach-Object { "$($_.class)|$($_.serial)" }); $serial = { [int]($_ -split '\|')[1] }
    return [ordered]@{ saved = $save; month = $Month; rows = @($Rows).Count; found = $res.Cases.Count; problems = [string[]]@($res.Problems); had = $was.Count
        added = [int[]]@($now | Where-Object { $_ -notin $was } | ForEach-Object $serial); removed = [int[]]@($was | Where-Object { $_ -notin $now } | ForEach-Object $serial) }
}

function Send-Bytes($ctx, [int]$code, [string]$type, [byte[]]$bytes) {
    $ctx.Response.StatusCode = $code; $ctx.Response.ContentType = $type; $ctx.Response.Headers['Cache-Control'] = 'no-store'
    $ctx.Response.ContentLength64 = $bytes.Length; $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length); $ctx.Response.OutputStream.Close()
}
function Send-Json($ctx, [int]$code, $obj) { Send-Bytes $ctx $code 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes(($obj | ConvertTo-Json -Depth 8 -Compress))) }
function Read-Body($req) { (New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)).ReadToEnd() | ConvertFrom-Json }

$listener = New-Object Net.HttpListener
$url = "http://localhost:$Port/"
$listener.Prefixes.Add($url)
try { $listener.Start() } catch { Write-Host "執行中斷：無法啟動抽審檢視頁面（$url），可能已經有一個開著：$($_.Exception.Message)"; exit 1 }
Write-Host "抽審名單存在：$(Get-SamplingDir)$(if ($script:Site.PerioFormsFallback) { '（連不到共用資料夾，這次存在這台電腦，別台電腦看不到）' } else { '' })"
Write-Host "抽審檢視頁面已就緒：$url"
if (-not $NoAutoOpen) { Start-Process ($url + $Page) }

while ($listener.IsListening) {
    try { $ctx = $listener.GetContext() } catch { break }
    try {
        $req = $ctx.Request; $path = $req.Url.AbsolutePath; $q = $req.QueryString; $isPost = $req.HttpMethod -eq 'POST'
        if ($path -eq '/' -or $path -eq '/changes') {    # /changes: 病歷更動清單, for the assistant
            $file = $(if ($path -eq '/') { 'sampling_view.html' } else { 'chart_changes.html' })
            Send-Bytes $ctx 200 'text/html; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes([IO.File]::ReadAllText("$PSScriptRoot\$file", [Text.Encoding]::UTF8).Replace('/*__SAMPLING_TOKEN__*/', "const TOKEN = `"$token`";")))
            continue
        }
        if ($(if ($isPost) { $req.Headers['X-Token'] } else { $q['t'] }) -ne $token) { Send-Json $ctx 403 @{ error = '頁面已過期，請重新整理' }; continue }
        $month = [string]$q['m']
        if ($path -eq '/api/months') {
            Send-Json $ctx 200 @{ months = [string[]]@(Get-SamplingMonths) }
        } elseif ($path -eq '/api/cases') {
            $cs = @(Get-LoadedCases $month -Fresh:($q['fresh'] -eq '1'))
            Send-Json $ctx 200 @{ month = $month; live = (Get-FindingLive); checked = [bool]$script:Checked[$month]; confirmed = (Get-SamplingConfirmed $month $cs); cases = @($cs | ForEach-Object { ConvertTo-CaseJson $_ }) }
        } elseif ($path -eq '/api/checks') {
            $cs = @(Get-LoadedCases $month)
            if (-not $script:Checked[$month]) { Add-SamplingChecks $cs; $script:Checked[$month] = $true }
            $w = @{}; foreach ($c in $cs) { $w[$c.Id] = [string[]]@($c.Warn) }
            Send-Json $ctx 200 @{ month = $month; warn = $w }
        } elseif ($path -eq '/api/confirmed') {    # asked again whenever the page is looked at: another PC may have confirmed some
            Send-Json $ctx 200 @{ month = $month; confirmed = (Get-SamplingConfirmed $month @(Get-LoadedCases $month)) }
        } elseif ($path -eq '/api/confirm' -and $isPost) {
            $body = Read-Body $req; $m = [string]$body.month; $c = Get-LoadedCase $m ([string]$body.id)
            if (-not $c) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            try { Set-SamplingConfirmed $m $c ([bool]$body.done) } catch { Send-Json $ctx 400 @{ error = "沒有記到：$($_.Exception.Message)" }; continue }
            Send-Json $ctx 200 @{ month = $m; confirmed = (Get-SamplingConfirmed $m @(Get-LoadedCases $m)) }
        } elseif ($path -eq '/api/images') {
            $c = Get-LoadedCase $month ([string]$q['id'])
            if (-not $c) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            Send-Json $ctx 200 (Get-CaseImages $c)
        } elseif ($path -eq '/api/film') {
            $name = [string]$q['f']
            if ($name -notmatch '^[A-Za-z0-9_]+\.(jpg|png)$') { Send-Json $ctx 400 @{ error = 'name' }; continue }
            $f = Join-Path $filmDir $name
            if (-not (Test-Path -LiteralPath $f)) { Send-Json $ctx 404 @{ error = 'not found' }; continue }
            Send-Bytes $ctx 200 $(if ($name -like '*.png') { 'image/png' } else { 'image/jpeg' }) ([IO.File]::ReadAllBytes($f))
        } elseif ($path -eq '/api/attached') {    # by its place in the case, never by a path from the page
            $c = Get-LoadedCase $month ([string]$q['id']); $a = $null
            if ($c) { $v = @($c.Visits)[[int]$q['v']]; if ($v) { $a = @($v.attached)[[int]$q['i']] } }
            $f = $(if ($a) { Get-SamplingAttachedPath $a } else { '' })
            if (-not $f -or -not (Test-Path -LiteralPath $f)) { Send-Json $ctx 404 @{ error = 'not found' }; continue }
            Send-Bytes $ctx 200 $(if ($f -like '*.png') { 'image/png' } else { 'image/jpeg' }) ([IO.File]::ReadAllBytes($f))
        } elseif ($path -eq '/api/mode' -and $isPost) {
            $body = Read-Body $req
            if ($ForcePractice -and $body.live) { Send-Json $ctx 400 @{ error = '這次是用測試方式啟動的，只能練習模式。' }; continue }
            Set-FindingLive ([bool]$body.live); $script:PracticeReady = $false; $script:Cases = @{}    # practised texts are not the chart's
            Write-Host $(if ($body.live) { '切換成正式模式：之後按「寫入」會寫進 Cooper 的病歷。' } else { '切換成練習模式：不會寫進 Cooper。' })
            Send-Json $ctx 200 @{ live = (Get-FindingLive) }
        } elseif ($path -eq '/api/write' -and $isPost) {
            $body = Read-Body $req; $live = Get-FindingLive
            # The page says which mode it believes it is in; a write meant as practice must never land in Cooper.
            if ([bool]$body.live -ne $live) { Send-Json $ctx 409 @{ error = '模式已經改了（練習／正式），請重新整理頁面。' }; continue }
            $c = Get-LoadedCase ([string]$body.month) ([string]$body.id); $v = $null; $l = $null
            if ($c) { foreach ($x in $c.Visits) { foreach ($y in $x.lines) { if ($y.ikey -eq [int]$body.ikey) { $v = $x; $l = $y } } } }
            if (-not $l) { Send-Json $ctx 404 @{ error = '清單裡找不到這一筆，請重新整理。' }; continue }
            $ch = @{}; foreach ($p in $body.changes.PSObject.Properties) { $ch[$p.Name] = @{ old = [string]$p.Value.old; new = [string]$p.Value.new } }
            try {
                if (-not $live -and -not $script:PracticeReady) { [void](New-ChartPracticeCopy); $script:PracticeReady = $true }
                $w = Set-CooperChartText -LineIkey $l.ikey -PatientId $c.Pid -VisitNo $v.visitNo -Changes $ch -Practice:(-not $live)
            } catch { Send-Json $ctx 400 @{ error = $_.Exception.Message }; continue }
            foreach ($k in $w.Texts.Keys) { $l[$k] = $w.Texts[$k] }
            Write-Host "$(if ($live) { '已寫入 Cooper' } else { '練習寫入（複本）' })：流水號 $($c.Serial)，$($v.date) $($l.item)，改了 $($w.Fields.Count) 欄"
            Send-Json $ctx 200 @{ ok = $true; live = $live; texts = $w.Texts; listed = $w.Listed; note = $w.ListNote }
        } elseif ($path -eq '/api/changes') {
            $note = Sync-ChartChanges    # this PC's writes that did not reach the shared folder yet
            $visits = @(Get-ChartChangeList); Write-StaleCount $visits    # the launcher's button shows the number
            Send-Json $ctx 200 @{ note = $note; visits = $visits }
        } elseif ($path -eq '/api/changes/done' -and $isPost) {
            $body = Read-Body $req
            Set-ChartChangeDone ([string]$body.pid) ([int]$body.visitNo) ([string[]]@($body.ids)) ([bool]$body.done)
            Send-Json $ctx 200 @{ at = (Get-Date).ToString('yyyyMMddHHmmss') }
        } elseif ($path -eq '/api/import' -and $isPost) {
            $body = Read-Body $req; $m = ([string]$body.month).Trim()
            if ($m -notmatch '^1\d{2}(0[1-9]|1[0-2])$') { Send-Json $ctx 400 @{ error = '費用年月請填民國年月 5 碼，例如 11511。' }; continue }
            $rows = @(ConvertFrom-SamplingText ([string]$body.text))
            if (-not $rows.Count) { Send-Json $ctx 400 @{ error = '沒有看到流水號：每一行一筆，流水號要在最前面。' }; continue }
            try { $out = Import-SamplingRows $m $rows ([bool]$body.force) } catch { Send-Json $ctx 400 @{ error = $_.Exception.Message }; continue }
            Send-Json $ctx 200 $out
        } elseif ($path -eq '/api/importfile' -and $isPost) {    # the file downloaded from 健保署
            $body = Read-Body $req; $name = [string]$body.name
            try {
                $got = ConvertFrom-SamplingFile $name ([Convert]::FromBase64String([string]$body.data))
                if (-not $got) { throw "「$name」裡面沒有抽審名單。" }
                $out = Import-SamplingRows $got.Month $got.Rows ([bool]$body.force)
            } catch { Send-Json $ctx 400 @{ error = $_.Exception.Message }; continue }
            Send-Json $ctx 200 $out
        } else { Send-Json $ctx 404 @{ error = 'not found' } }
    } catch {
        Write-Host "處理 $($ctx.Request.Url.AbsolutePath) 時發生錯誤：$($_.Exception.Message)"
        try { Send-Json $ctx 500 @{ error = $_.Exception.Message } } catch { try { $ctx.Response.Close() } catch {} }
    }
}
