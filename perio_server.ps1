# perio_server.ps1
# The 牙周病統合治療 form page: pick the dentist, pick a patient in a perio
# course, fill in the pocket chart and plaque record next to the patient's
# panoramic film, and finish. Finished sheets are saved as images; the next
# run of the attachment tool (run_attachment_review.ps1 -> doc_photo_match.ps1)
# offers them for the course's 91022C / 91023C visit, so they go into Cooper
# through the same review-and-upload step as everything else.
#
#   powershell -ExecutionPolicy Bypass -File perio_server.ps1     (32-bit PowerShell, for the EzDent ODBC driver)
#
# Started by the launcher's 「牙周病填表」 button. Serves http://localhost:8789/
# and nothing outside this computer can reach it. Writes only to
# $Site.PerioFormsPath (see perio_data.ps1) and a pano cache under
# xray_staging; nothing is written to Cooper here.

param(
    [int]$Port = 8789,
    [int]$SinceDays = 240,     # list courses with a perio visit in this many days
    [switch]$NoAutoOpen,
    [string]$StorePath         # testing: keep charts here instead of $Site.PerioFormsPath
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
try {
    . "$PSScriptRoot\site_config.ps1"
    Assert-CooperReachable
    . "$PSScriptRoot\dbflib.ps1"
    . "$PSScriptRoot\fastdbf.ps1"
    . "$PSScriptRoot\perio_data.ps1"
    . "$PSScriptRoot\ezdent_pano_sql.ps1"
} catch { Write-Host "執行中斷：$($_.Exception.Message)"; exit 1 }
if ($StorePath) { $script:Site.PerioFormsPath = $StorePath; $script:Site.PerioFormsFallback = $false }

$panoDir = Join-Path $PSScriptRoot 'xray_staging\perio_pano'
$token = [guid]::NewGuid().ToString('N')
$script:Courses = @(); $script:CoursesAt = [datetime]::MinValue
$script:EzConn = $null; $script:EzError = ''

function Get-Courses([switch]$Fresh) {
    if ($Fresh -or ((Get-Date) - $script:CoursesAt).TotalSeconds -gt 60) {
        $script:Courses = @(Get-PerioCourses -SinceDays $SinceDays)
        $script:CoursesAt = Get-Date
    }
    return $script:Courses
}
$script:Manual = @{}
function Find-Course([string]$Key) {
    $c = @(Get-Courses | Where-Object { $_.Key -eq $Key })[0]
    if ($c) { return $c }
    # Opened by chart number (no perio code in Cooper yet): only today's date is allowed.
    if ($script:Manual.ContainsKey($Key)) { return $script:Manual[$Key] }
    $parts = $Key -split '_'
    if ($parts.Count -eq 2 -and $parts[1] -eq (ConvertTo-RocDateString (Get-Date))) {
        $m = New-PerioManualCourse $parts[0]
        if ($m) { $script:Manual[$Key] = $m; return $m }
    }
    return $null
}
function Format-RocDisplay([string]$roc) { $d = ConvertFrom-PerioRocDate $roc; if ($d) { $d.ToString('yyyy/MM/dd') } else { $roc } }
function ConvertTo-CourseInfo($c, [switch]$WithId) {
    $o = [ordered]@{
        key = $c.Key; pid = $c.Pid; name = $c.Name; sex = $c.Sex; age = $c.Age; doctor = $c.Doctor
        visits = @($c.Visits | ForEach-Object { [ordered]@{ codes = @($_.Codes); date = (Format-RocDisplay $_.RocDate) } })
    }
    if ($WithId) { $o.idNo = $c.IdNo }
    return $o
}
# What the list shows about a course's chart, from its saved file.
function Get-RecordStatus([string]$Key) {
    $raw = $null; try { $raw = Read-PerioRecord $Key } catch {}
    if (-not $raw) { return $null }
    try { $r = $raw | ConvertFrom-Json } catch { return [ordered]@{ broken = $true } }
    return [ordered]@{ savedAt = $r.savedAt; savedBy = $r.savedBy; finishedAt = $r.finishedAt; finishedSummary = $r.finishedSummary; summary = $r.summary }
}
function New-RecordText([string]$StateText, $Summary, [string]$FinishedAt, $FinishedSummary) {
    if ($StateText -notmatch '^\s*\{') { throw '表單內容是空的，沒有儲存' }
    $null = $StateText | ConvertFrom-Json    # must be valid JSON; throws otherwise
    $now = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
    # 'now' = finished with this save: the same time stamp, so the sheets do not look out of date.
    if ($FinishedAt -eq 'now') { $FinishedAt = $now }
    $head = [ordered]@{ version = 1; savedAt = $now; savedBy = $env:COMPUTERNAME; finishedAt = $(if ($FinishedAt) { $FinishedAt } else { $null }); finishedSummary = $FinishedSummary; summary = $Summary }
    $headJson = ($head | ConvertTo-Json -Depth 6 -Compress)
    # The chart itself is kept exactly as the page sent it.
    return @{ Text = $headJson.Substring(0, $headJson.Length - 1) + ',"state":' + $StateText + '}'; SavedAt = $now; FinishedAt = $FinishedAt }
}
function Get-SavedAt([string]$Key) { $s = Get-RecordStatus $Key; if ($s) { [string]$s.savedAt } else { '' } }

# Looked up in EzDent once per course per run (a film taken after the first
# look is found next time the server starts); the converted file is reused
# (Export-VisitPanoSql skips films it already converted). A failed connection
# is retried after a minute rather than given up on for the day.
$script:PanoByKey = @{}; $script:EzFailedAt = [datetime]::MinValue
function Get-CoursePano($c) {
    if ($script:PanoByKey.ContainsKey($c.Key) -and [IO.File]::Exists($script:PanoByKey[$c.Key])) { return $script:PanoByKey[$c.Key] }
    $d = ConvertFrom-PerioRocDate $c.StartRoc
    for ($try = 1; $try -le 2; $try++) {
        if (-not $script:EzConn) {
            if (((Get-Date) - $script:EzFailedAt).TotalSeconds -lt 60) { throw $script:EzError }
            try { $script:EzConn = Connect-EzDentPanoDb } catch { $script:EzFailedAt = Get-Date; $script:EzError = "連不到 EzDent-i 的資料庫（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:EzError }
        }
        try {
            $files = @(Export-VisitPanoSql -Conn $script:EzConn -PatientID $c.Pid -VisitDateYmd $d.ToString('yyyyMMdd') -OutDir $panoDir -NamePrefix $c.Key -AllowOlder)
            if ($files.Count -eq 0) { return $null }
            $script:PanoByKey[$c.Key] = $files[0]
            return $files[0]
        } catch {
            # The connection may have dropped (database PC restarted): reconnect once.
            try { $script:EzConn.Close() } catch {}
            $script:EzConn = $null
            if ($try -eq 2) { throw }
        }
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
function Send-JsonText($ctx, [string]$text) { Send-Bytes $ctx 200 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($text)) }
function Read-Body($req) { (New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)).ReadToEnd() | ConvertFrom-Json }

$listener = New-Object Net.HttpListener
$url = "http://localhost:$Port/"
$listener.Prefixes.Add($url)
try { $listener.Start() } catch { Write-Host "執行中斷：無法啟動牙周填表頁面（$url），可能已經有一個開著：$($_.Exception.Message)"; exit 1 }

Write-Host '讀取 Cooper 的牙周病統合治療就診…'
try { $n = @(Get-Courses -Fresh).Count } catch { Write-Host "執行中斷：$($_.Exception.Message)"; exit 1 }
Write-Host "最近 $SinceDays 天有 $n 個牙周病統合治療療程。"
if ($script:Site.PerioFormsFallback) { Write-Host "注意：連不到共用資料夾，填表內容這次存在這台電腦（$($script:Site.PerioFormsPath)）。" }
else { Write-Host "填表內容存在：$($script:Site.PerioFormsPath)" }
Write-Host "牙周填表頁面已就緒：$url"
if (-not $NoAutoOpen) { Start-Process $url }

while ($listener.IsListening) {
    try { $ctx = $listener.GetContext() } catch { break }
    try {
        $req = $ctx.Request; $path = $req.Url.AbsolutePath; $q = $req.QueryString
        $isPost = $req.HttpMethod -eq 'POST'
        if ($isPost -and $req.Headers['X-Perio-Token'] -ne $token) { Send-Json $ctx 403 @{ error = '頁面已過期，請重新整理' }; continue }
        if ($path -eq '/') {
            $html = [IO.File]::ReadAllText("$PSScriptRoot\perio_form.html", [Text.Encoding]::UTF8).Replace('/*__PERIO_API__*/', "const PERIO_API = { token: `"$token`" };")
            Send-Bytes $ctx 200 'text/html; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($html))
        } elseif ($path -eq '/api/courses') {
            $list = @(Get-Courses -Fresh:([bool]$q['fresh']))
            $out = foreach ($c in $list) { $o = ConvertTo-CourseInfo $c; $o.status = Get-RecordStatus $c.Key; $o }
            Send-Json $ctx 200 ([ordered]@{ courses = @($out); store = $script:Site.PerioFormsPath; storeLocal = [bool]$script:Site.PerioFormsFallback })
        } elseif ($path -eq '/api/record' -and -not $isPost) {
            $c = Find-Course ([string]$q['key'])
            if (-not $c) { Send-Json $ctx 404 @{ error = '找不到這個療程（清單可能已更新，請回病患清單重新選）' }; continue }
            $raw = Read-PerioRecord $c.Key
            if ($raw) { try { $null = $raw | ConvertFrom-Json } catch { Send-Json $ctx 500 @{ error = "這位病患的存檔讀不懂（$(Get-PerioRecordPath $c.Key)），可能存到一半被中斷。請把這個檔名告訴管理的人，不要重新填，以免蓋掉。" }; continue } }
            $info = (ConvertTo-CourseInfo $c -WithId | ConvertTo-Json -Depth 6 -Compress)
            Send-JsonText $ctx ('{"course":' + $info + ',"record":' + $(if ($raw) { $raw } else { 'null' }) + '}')
        } elseif ($path -eq '/api/record' -or $path -eq '/api/finish') {
            $c = Find-Course ([string]$q['key'])
            if (-not $c) { Send-Json $ctx 404 @{ error = '找不到這個療程' }; continue }
            $body = Read-Body $req
            $current = Get-SavedAt $c.Key
            # Someone else (another PC) saved since this page loaded the chart.
            if ($current -and $current -ne [string]$body.baseSavedAt) { Send-Json $ctx 409 @{ error = "另一台電腦（或另一個分頁）在 $current 改過這位病患的表，請重新載入再填，免得蓋掉對方的內容。"; savedAt = $current }; continue }
            $finishedAt = $null; $finishedSummary = $null
            if ($path -eq '/api/finish') {
                foreach ($t in 'perio_chart', 'plaque_record') {
                    $data = [string]$body.sheets.$t
                    if ($data -notmatch '^data:image/jpeg;base64,') { throw "缺少 $t 圖檔" }
                    $bytes = [Convert]::FromBase64String($data.Substring($data.IndexOf(',') + 1))
                    if ($bytes.Length -lt 1000 -or $bytes[0] -ne 0xFF -or $bytes[1] -ne 0xD8) { throw "$t 圖檔格式不對" }
                    Write-PerioFileAtomic (Get-PerioSheetPath $c.Key $t) $bytes
                }
                $finishedAt = 'now'; $finishedSummary = $body.summary
            } else {
                # Editing a finished chart keeps the finish time and what the sheets showed
                # until it is finished again (the attachment run then sees the sheets are out of date).
                $old = Get-RecordStatus $c.Key; if ($old -and $old.finishedAt) { $finishedAt = [string]$old.finishedAt; $finishedSummary = $old.finishedSummary }
            }
            $rec = New-RecordText ([string]$body.stateText) $body.summary $finishedAt $finishedSummary
            Write-PerioFileAtomic (Get-PerioRecordPath $c.Key) ([Text.Encoding]::UTF8.GetBytes($rec.Text))
            if ($path -eq '/api/finish') { Write-Host ("完成：{0} {1}（{2}）" -f $c.Name, $c.Pid, $c.Key) }
            Send-Json $ctx 200 @{ savedAt = $rec.SavedAt; finishedAt = $rec.FinishedAt }
        } elseif ($path -eq '/api/pano') {
            if ($q['t'] -ne $token) { Send-Json $ctx 403 @{ error = 'token' }; continue }
            $c = Find-Course ([string]$q['key'])
            if (-not $c) { Send-Json $ctx 404 @{ error = '找不到這個療程' }; continue }
            $file = $null
            try { $file = Get-CoursePano $c } catch { Send-Json $ctx 503 @{ error = $_.Exception.Message }; continue }
            if (-not $file) { Send-Json $ctx 404 @{ error = 'EzDent-i 裡找不到這位病患的環口片' }; continue }
            $name = [IO.Path]::GetFileName($file)
            $ctx.Response.Headers['X-Pano-Date'] = $(if ($name -match '_PAN_(\d{8})_') { $Matches[1] } else { '' })
            Send-Bytes $ctx 200 'image/jpeg' ([IO.File]::ReadAllBytes($file))
        } else {
            Send-Json $ctx 404 @{ error = 'not found' }
        }
    } catch {
        Write-Host "處理 $($ctx.Request.Url.AbsolutePath) 時發生錯誤：$($_.Exception.Message)"
        try { Send-Json $ctx 500 @{ error = $_.Exception.Message } } catch { try { $ctx.Response.Close() } catch {} }
    }
}
