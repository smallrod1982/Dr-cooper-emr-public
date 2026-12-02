# review_server.ps1
# Serves the review page on localhost and takes its "upload the confirmed
# items" request, so confirming in the browser leads straight to the upload
# with no export/import step in between. Same background-HttpListener pattern
# as progress_web_ui.ps1; nothing leaves this computer.
#
# The page only ever sends item ids. What each id means (visit, file) stays in
# the calling script, and ids it did not issue are ignored. Uploads are run by
# the calling script's own thread (Wait-ReviewUploads), not by the HTTP thread.

function Start-ReviewServer {
    param(
        [Parameter(Mandatory)][string]$HtmlPath,
        [string[]]$ValidIds = @(),
        [int]$Port = 8788,
        [switch]$NoAutoOpen
    )
    $state = [hashtable]::Synchronized(@{
        Token    = [guid]::NewGuid().ToString('N')
        Phase    = 'idle'      # idle | queued | running | done
        Request  = 'upload'    # what the queued ids are for: upload | undo
        Message  = ''
        Pending  = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Items    = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Missing  = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Notices  = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        SettingsJson  = '{}'   # what the settings panel shows; written by the calling script
        SettingsQueue = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        # Things that appear after the page was built: files a person picked by
        # hand (Extra) and earlier uploads that can still be taken back
        # (History). The page re-reads /dynamic whenever DynVersion changes.
        Extra    = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        History  = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        DynVersion = 0
        PickQueue = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        PickBusy = $false
        PickMessage = ''
        ImagePaths = [hashtable]::Synchronized(@{})    # item id -> full-size image file, for the big viewer
        # 翻轉／旋轉 asked for in the viewer (EditQueue), and what the page should
        # show for an image that has been turned (Edits: id -> @{ photo; v }).
        EditQueue = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        EditBusy = $false
        Edits = [hashtable]::Synchronized(@{})
        ValidIds = $ValidIds
        HtmlPath = $HtmlPath
    })

    $listener = New-Object Net.HttpListener
    $url = "http://localhost:$Port/"
    $listener.Prefixes.Add($url)
    try { $listener.Start() } catch { throw "無法啟動本機審核頁面伺服器於 $url（可能上一次執行的視窗還開著）：$($_.Exception.Message)" }

    $ps = [PowerShell]::Create()
    [void]$ps.AddScript({
        param($listener, $state)
        function Send-Text($ctx, [int]$code, [string]$type, [string]$text) {
            $bytes = [Text.Encoding]::UTF8.GetBytes($text)
            $ctx.Response.StatusCode = $code
            $ctx.Response.ContentType = $type
            $ctx.Response.ContentLength64 = $bytes.Length
            $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
            $ctx.Response.OutputStream.Close()
        }
        while ($listener.IsListening) {
            try { $ctx = $listener.GetContext() } catch { break }
            try {
                $req = $ctx.Request
                $path = $req.Url.AbsolutePath
                if ($path -eq '/status') {
                    $snap = [ordered]@{ phase = $state.Phase; message = $state.Message; items = @($state.Items); missing = @($state.Missing); notices = @($state.Notices); dynVersion = $state.DynVersion; pickBusy = [bool]($state.PickBusy -or $state.PickQueue.Count -gt 0); pickMessage = $state.PickMessage; simulate = [bool]$state.Simulate; editBusy = [bool]($state.EditBusy -or $state.EditQueue.Count -gt 0) }    # simulate: the page's 練習模式／正式模式 bar
                    Send-Text $ctx 200 'application/json; charset=utf-8' ($snap | ConvertTo-Json -Depth 6 -Compress)
                } elseif ($path -eq '/dynamic') {
                    $dyn = [ordered]@{ extra = @($state.Extra); history = @($state.History); edits = $state.Edits }
                    Send-Text $ctx 200 'application/json; charset=utf-8' ($dyn | ConvertTo-Json -Depth 6 -Compress)
                } elseif ($path -eq '/image') {
                    # Full-size image for the viewer. <img> cannot send a header, so the token rides in the query.
                    $q = $req.QueryString
                    $file = $(if ($q['t'] -eq $state.Token -and $q['id']) { $state.ImagePaths[[string]$q['id']] } else { $null })
                    if ($file -and [IO.File]::Exists($file)) {
                        $bytes = [IO.File]::ReadAllBytes($file)
                        $ctx.Response.StatusCode = 200
                        $ctx.Response.ContentType = 'image/jpeg'
                        $ctx.Response.Headers['Cache-Control'] = 'private, max-age=600'
                        $ctx.Response.ContentLength64 = $bytes.Length
                        $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
                        $ctx.Response.OutputStream.Close()
                    } else {
                        Send-Text $ctx 404 'text/plain; charset=utf-8' 'not found'
                    }
                } elseif ($path -eq '/pick' -and $req.HttpMethod -eq 'POST') {
                    if ($req.Headers['X-Review-Token'] -ne $state.Token) {
                        Send-Text $ctx 403 'application/json; charset=utf-8' '{"error":"頁面已過期，請重新整理"}'
                    } else {
                        $reader = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
                        $body = $reader.ReadToEnd() | ConvertFrom-Json
                        [void]$state.PickQueue.Add([pscustomobject]@{ pid = [string]$body.pid; visitNo = [string]$body.visitNo; kind = [string]$body.kind })
                        Send-Text $ctx 200 'application/json; charset=utf-8' '{"queued":1}'
                    }
                } elseif ($path -eq '/transform' -and $req.HttpMethod -eq 'POST') {
                    # Turn or flip one image before it is uploaded (the calling script does the work).
                    if ($req.Headers['X-Review-Token'] -ne $state.Token) {
                        Send-Text $ctx 403 'application/json; charset=utf-8' '{"error":"頁面已過期，請重新整理"}'
                    } else {
                        $reader = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
                        $body = $reader.ReadToEnd() | ConvertFrom-Json
                        # "code:34002C@3646" moves a film to another X-ray line (code and 牙位) ticked on the same visit.
                        if ($state.ValidIds -notcontains [string]$body.id -or ([string]$body.op -notin 'hflip', 'vflip', 'cw', 'ccw', 'reset' -and [string]$body.op -cnotmatch '^code:[A-Z0-9]{3,8}(@[A-Z0-9]{0,32})?$')) {
                            Send-Text $ctx 400 'application/json; charset=utf-8' '{"error":"不認得的項目或動作"}'
                        } else {
                            [void]$state.EditQueue.Add([pscustomobject]@{ id = [string]$body.id; op = [string]$body.op })
                            Send-Text $ctx 200 'application/json; charset=utf-8' '{"queued":1}'
                        }
                    }
                } elseif (($path -eq '/upload' -or $path -eq '/undo') -and $req.HttpMethod -eq 'POST') {
                    if ($req.Headers['X-Review-Token'] -ne $state.Token) {
                        Send-Text $ctx 403 'application/json; charset=utf-8' '{"error":"頁面已過期，請重新整理"}'
                    } elseif ($state.Phase -eq 'queued' -or $state.Phase -eq 'running') {
                        Send-Text $ctx 409 'application/json; charset=utf-8' '{"error":"上一批還在處理中"}'
                    } else {
                        $reader = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
                        $body = $reader.ReadToEnd() | ConvertFrom-Json
                        $ids = @($body.ids | Where-Object { $state.ValidIds -contains $_ } | Select-Object -Unique)
                        if ($ids.Count -eq 0) {
                            Send-Text $ctx 400 'application/json; charset=utf-8' '{"error":"沒有可處理的項目"}'
                        } else {
                            $state.Pending.Clear()
                            foreach ($i in $ids) { [void]$state.Pending.Add($i) }
                            $state.Request = $path.TrimStart('/')    # upload | undo
                            $state.Message = ''
                            $state.PickMessage = ''
                            $state.Phase = 'queued'
                            Send-Text $ctx 200 'application/json; charset=utf-8' ('{"queued":' + $ids.Count + '}')
                        }
                    }
                } elseif ($path -eq '/settings' -and $req.HttpMethod -eq 'GET') {
                    Send-Text $ctx 200 'application/json; charset=utf-8' ([string]$state.SettingsJson)
                } elseif ($path -eq '/settings' -and $req.HttpMethod -eq 'POST') {
                    if ($req.Headers['X-Review-Token'] -ne $state.Token) {
                        Send-Text $ctx 403 'application/json; charset=utf-8' '{"error":"頁面已過期，請重新整理"}'
                    } else {
                        $reader = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
                        $body = $reader.ReadToEnd() | ConvertFrom-Json
                        [void]$state.SettingsQueue.Add([pscustomobject]@{ action = [string]$body.action; provider = [string]$body.provider; model = [string]$body.model })
                        Send-Text $ctx 200 'application/json; charset=utf-8' '{"queued":1}'
                    }
                } elseif ($path -eq '/') {
                    $html = [IO.File]::ReadAllText($state.HtmlPath, [Text.Encoding]::UTF8).Replace('/*__TOKEN__*/', 'const REVIEW_TOKEN = "' + $state.Token + '";')
                    Send-Text $ctx 200 'text/html; charset=utf-8' $html
                } else {
                    Send-Text $ctx 404 'text/plain; charset=utf-8' 'not found'
                }
            } catch { try { $ctx.Response.Close() } catch {} }
        }
    })
    [void]$ps.AddArgument($listener)
    [void]$ps.AddArgument($state)
    $handle = $ps.BeginInvoke()

    if (-not $NoAutoOpen) { Start-Process $url }
    Write-Host "審核頁面: $url"
    return [pscustomobject]@{ Listener = $listener; PS = $ps; Handle = $handle; Url = $url; State = $state }
}

function Stop-ReviewServer {
    param($Server)
    try { $Server.Listener.Stop() } catch {}
    try { $Server.Listener.Close() } catch {}
}

# Blocks, running $OnUpload / $OnUndo (with the list of ids) every time the
# page asks for one. Ends when the window is closed / Ctrl+C.
function Wait-ReviewUploads {
    # OnIdle: called about every IdleSeconds while nothing else is going on (P3601C pages waiting for Cooper's list).
    param([Parameter(Mandatory)]$Server, [Parameter(Mandatory)][scriptblock]$OnUpload, [scriptblock]$OnUndo, [scriptblock]$OnSettings, [scriptblock]$OnPick, [scriptblock]$OnEdit, [scriptblock]$OnIdle, [int]$IdleSeconds = 30)
    $idleClock = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        while ($OnEdit -and $Server.State.EditQueue.Count -gt 0) {
            $req = $Server.State.EditQueue[0]; $Server.State.EditQueue.RemoveAt(0)
            $Server.State.EditBusy = $true
            try { & $OnEdit $req } catch { $Server.State.PickMessage = "調整圖片方向時發生錯誤：$($_.Exception.Message)" }
            $Server.State.EditBusy = $false
        }
        while ($OnPick -and $Server.State.PickQueue.Count -gt 0) {
            $req = $Server.State.PickQueue[0]; $Server.State.PickQueue.RemoveAt(0)
            $Server.State.PickBusy = $true
            try { & $OnPick $req } catch { $Server.State.PickMessage = "選檔案時發生錯誤：$($_.Exception.Message)" }
            $Server.State.PickBusy = $false
        }
        while ($OnSettings -and $Server.State.SettingsQueue.Count -gt 0) {
            $req = $Server.State.SettingsQueue[0]; $Server.State.SettingsQueue.RemoveAt(0)
            try { & $OnSettings $req } catch { Write-Host "設定動作失敗：$($_.Exception.Message)" -ForegroundColor Yellow }
        }
        if ($Server.State.Phase -eq 'queued') {
            $Server.State.Phase = 'running'
            $ids = @($Server.State.Pending)
            try {
                if ($Server.State.Request -eq 'undo') { if ($OnUndo) { & $OnUndo $ids } } else { & $OnUpload $ids }
            } catch { $Server.State.Message = "處理時發生錯誤：$($_.Exception.Message)" }
            $Server.State.Phase = 'done'
        }
        if ($OnIdle -and $idleClock.Elapsed.TotalSeconds -ge $IdleSeconds) {
            $idleClock.Restart()
            try { & $OnIdle } catch { Write-Host "背景檢查失敗：$($_.Exception.Message)" -ForegroundColor Yellow }
        }
        Start-Sleep -Milliseconds 300
    }
}
