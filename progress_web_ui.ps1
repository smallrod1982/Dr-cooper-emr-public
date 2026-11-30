# progress_web_ui.ps1
# Reusable live progress page for long-running batch scripts
# (xray_export.ps1, xray_photo_match.ps1, ...). Starts a tiny local
# HTTP server (no external component, no file bundled -- System.Net.
# HttpListener ships with .NET) on a background thread and opens a
# browser tab that polls it once a second. The calling script just
# updates a shared, thread-safe state object as it works; nothing is
# written to disk and nothing leaves localhost.
#
# Usage:
#   . "$PSScriptRoot\progress_web_ui.ps1"
#   Start-ProgressWebUI -Title "11月 X光/照片比對"
#   Set-ProgressStatus -Current 1 -Total 10 -Message "王小明 (000012345) ..."
#   Add-ProgressResultRow -Columns ([ordered]@{ 姓名='...'; 狀態='已配對' })
#   Add-ProgressMissingRow -Columns ([ordered]@{ 姓名='...'; 原因='當天沒有照片' })
#   Complete-ProgressWebUI -Summary "完成：6 筆處理，2 筆需人工調查"

$script:ProgressState = [hashtable]::Synchronized(@{
    Title     = "執行進度"
    Current   = 0
    Total     = 0
    Message   = ""
    Done      = $false
    Summary   = ""
    Results   = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
    Missing   = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
    StartedAt = (Get-Date)
    Next      = ""     # what happens after this step (shown when done)
    NextUrl   = ""     # the page to go on to; a button appears once it answers
})
$script:ProgressServer = $null

function Get-ProgressHtmlPage {
    return @'
<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<title>執行進度</title>
<style>
  :root{ --bg:#f5f6f8; --card:#fff; --border:#e2e4e8; --text:#1d2129; --muted:#6b7280; --accent:#2563eb; --good:#1a7f37; --good-bg:#e6f6ea; --bad:#c0292e; --bad-bg:#fde8e8; }
  @media (prefers-color-scheme: dark){
    :root{ --bg:#15171c; --card:#1e2128; --border:#30333c; --text:#eceef1; --muted:#9aa0ab; --accent:#60a5fa; --good:#4ade80; --good-bg:#123420; --bad:#f87171; --bad-bg:#3a1414; }
  }
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--text);font-family:-apple-system,"PingFang TC","Microsoft JhengHei",sans-serif;padding:20px 16px 60px}
  .wrap{max-width:760px;margin:0 auto}
  h1{font-size:19px;margin:0 0 14px}
  .barWrap{background:var(--border);border-radius:999px;height:10px;overflow:hidden;margin-bottom:8px}
  .bar{background:var(--accent);height:100%;width:0%;transition:width .3s}
  .statusLine{font-size:13px;color:var(--muted);margin-bottom:20px;min-height:18px}
  h2{font-size:14px;margin:22px 0 8px;display:flex;align-items:center;gap:8px}
  .count{font-size:11px;font-weight:600;padding:1px 7px;border-radius:999px;background:var(--border);color:var(--muted)}
  table{width:100%;border-collapse:collapse;font-size:13px}
  td,th{padding:6px 8px;border-bottom:1px solid var(--border);text-align:left}
  .card{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:4px 14px;margin-bottom:14px}
  .dateGroup{margin:14px 0}
  .dateGroup:first-child{margin-top:4px}
  .dateHeading{font-size:13px;font-weight:700;color:var(--accent);padding:8px 0 4px;border-top:1px solid var(--border)}
  .dateGroup:first-child .dateHeading{border-top:none}
  .summary{font-size:14px;font-weight:600;padding:12px 14px;border-radius:8px;background:var(--good-bg);color:var(--good);margin-bottom:16px;display:none}
  .missing-title{color:var(--bad)}
  .empty{color:var(--muted);font-size:13px;padding:6px 0}
  .next{display:none;font-size:14px;padding:12px 14px;border-radius:8px;border:2px solid var(--accent);margin-bottom:16px;line-height:1.6}
  .next a{display:inline-block;margin-top:8px;padding:8px 16px;border-radius:8px;background:var(--accent);color:#fff;font-weight:700;text-decoration:none}
  .pulse{display:inline-block;width:8px;height:8px;border-radius:50%;background:var(--accent);margin-right:6px;animation:pulse 1s infinite}
  @keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}
</style>
</head>
<body>
<div class="wrap">
  <h1 id="title">執行進度</h1>
  <div class="barWrap"><div class="bar" id="bar"></div></div>
  <div class="statusLine"><span class="pulse" id="pulse"></span><span id="status"></span></div>
  <div class="summary" id="summary"></div>
  <div class="next" id="next"><b>下一步：</b><span id="nextText"></span><div id="nextGo"></div></div>
  <h2>已完成的案例（依日期分類） <span class="count" id="cnt-results">0</span></h2>
  <div class="card"><div id="resultsGroups"></div><div class="empty" id="resultsEmpty">尚無資料</div></div>
  <h2 class="missing-title">檔案缺失 / 需人工調查 <span class="count" id="cnt-missing">0</span></h2>
  <div class="card"><table id="missingTable"><thead></thead><tbody></tbody></table><div class="empty" id="missingEmpty">目前沒有</div></div>
</div>
<script>
function renderTable(tableId, emptyId, rows){
  const table = document.getElementById(tableId);
  const empty = document.getElementById(emptyId);
  if (!rows || rows.length === 0){ table.style.display='none'; empty.style.display='block'; return; }
  table.style.display=''; empty.style.display='none';
  const cols = Object.keys(rows[0]);
  table.querySelector('thead').innerHTML = '<tr>' + cols.map(c=>`<th>${c}</th>`).join('') + '</tr>';
  table.querySelector('tbody').innerHTML = rows.map(r => '<tr>' + cols.map(c=>`<td>${r[c] ?? ''}</td>`).join('') + '</tr>').join('');
}
// Groups rows by the value of their FIRST column (meant to be a date)
// and renders one mini-table per group, the remaining columns only.
function renderGroupedResults(containerId, emptyId, rows){
  const container = document.getElementById(containerId);
  const empty = document.getElementById(emptyId);
  if (!rows || rows.length === 0){ container.innerHTML=''; empty.style.display='block'; return; }
  empty.style.display='none';
  const dateKey = Object.keys(rows[0])[0];
  const restCols = Object.keys(rows[0]).slice(1);
  const groups = new Map();
  for (const r of rows){
    const g = r[dateKey] ?? '(無日期)';
    if (!groups.has(g)) groups.set(g, []);
    groups.get(g).push(r);
  }
  const sortedDates = [...groups.keys()].sort();
  container.innerHTML = sortedDates.map(date => {
    const rs = groups.get(date);
    const rowsHtml = rs.map(r => '<tr>' + restCols.map(c=>`<td>${r[c] ?? ''}</td>`).join('') + '</tr>').join('');
    return `<div class="dateGroup">
      <div class="dateHeading">${date}（${rs.length}）</div>
      <table><thead><tr>${restCols.map(c=>`<th>${c}</th>`).join('')}</tr></thead><tbody>${rowsHtml}</tbody></table>
    </div>`;
  }).join('');
}
async function poll(){
  try {
    const r = await fetch('/status.json', {cache:'no-store'});
    const d = await r.json();
    document.getElementById('title').textContent = d.title;
    document.title = d.title;
    const pct = d.total > 0 ? Math.round(100 * d.current / d.total) : (d.done ? 100 : 0);
    document.getElementById('bar').style.width = pct + '%';
    document.getElementById('status').textContent = d.total > 0 ? `(${d.current}/${d.total}) ${d.message}` : d.message;
    document.getElementById('cnt-results').textContent = d.results.length;
    document.getElementById('cnt-missing').textContent = d.missing.length;
    renderGroupedResults('resultsGroups','resultsEmpty', d.results);
    renderTable('missingTable','missingEmpty', d.missing);
    if (d.done){
      document.getElementById('pulse').style.display = 'none';
      if (d.summary){ const s = document.getElementById('summary'); s.textContent = d.summary; s.style.display='block'; }
      if (d.next){
        document.getElementById('next').style.display = 'block';
        document.getElementById('nextText').textContent = d.next;
        if (d.nextUrl) {
          // Another port: no-cors only tells whether it answers, which is all we need.
          let up = false; try { await fetch(d.nextUrl + 'status', { mode: 'no-cors', cache: 'no-store' }); up = true; } catch (e) {}
          document.getElementById('nextGo').innerHTML = up ? `<a href="${d.nextUrl}">開啟審核頁面 →</a>` : '<span class="pulse"></span>審核頁面準備中…';
        }
      }
    }
  } catch(e) { /* server not ready yet, keep polling */ }
  setTimeout(poll, 1000);
}
poll();
</script>
</body>
</html>
'@
}

function Start-ProgressWebUI {
    param([string]$Title = "執行進度", [int]$Port = 8787, [switch]$NoBrowser)

    $script:ProgressState.Title = $Title
    $script:ProgressState.Current = 0
    $script:ProgressState.Total = 0
    $script:ProgressState.Message = "準備中..."
    $script:ProgressState.Done = $false
    $script:ProgressState.Summary = ""
    $script:ProgressState.Results.Clear()
    $script:ProgressState.Missing.Clear()
    $script:ProgressState.StartedAt = Get-Date
    $script:ProgressState.Next = ""; $script:ProgressState.NextUrl = ""

    $listener = New-Object Net.HttpListener
    $url = "http://localhost:$Port/"
    $listener.Prefixes.Add($url)
    try {
        $listener.Start()
    } catch {
        # Inside the full run nobody opens this page (the launcher shows the
        # progress), so a busy port -- another run on this PC -- must not stop the work.
        if ($NoBrowser) { Write-Host "（進度頁面沒有啟動：$url 已經有別的程式在用，不影響找片。）"; return }
        throw "無法啟動本機網頁伺服器於 $url（可能該埠號已被佔用）：$($_.Exception.Message)"
    }

    $html = Get-ProgressHtmlPage
    $ps = [PowerShell]::Create()
    $ps.AddScript({
        param($listener, $state, $html)
        $htmlBytes = [Text.Encoding]::UTF8.GetBytes($html)
        while ($listener.IsListening) {
            try {
                $ctx = $listener.GetContext()
            } catch { break }
            try {
                $req = $ctx.Request
                $resp = $ctx.Response
                if ($req.Url.AbsolutePath -eq '/status.json') {
                    $snapshot = [ordered]@{
                        title   = $state.Title
                        current = $state.Current
                        total   = $state.Total
                        message = $state.Message
                        done    = $state.Done
                        summary = $state.Summary
                        next    = $state.Next
                        nextUrl = $state.NextUrl
                        results = @($state.Results)
                        missing = @($state.Missing)
                    }
                    $json = $snapshot | ConvertTo-Json -Depth 6 -Compress
                    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
                    $resp.ContentType = 'application/json; charset=utf-8'
                    $resp.ContentLength64 = $bytes.Length
                    $resp.OutputStream.Write($bytes, 0, $bytes.Length)
                } else {
                    $resp.ContentType = 'text/html; charset=utf-8'
                    $resp.ContentLength64 = $htmlBytes.Length
                    $resp.OutputStream.Write($htmlBytes, 0, $htmlBytes.Length)
                }
                $resp.OutputStream.Close()
            } catch { try { $ctx.Response.Close() } catch {} }
        }
    }) | Out-Null
    [void]$ps.AddArgument($listener)
    [void]$ps.AddArgument($script:ProgressState)
    [void]$ps.AddArgument($html)
    $handle = $ps.BeginInvoke()

    $script:ProgressServer = [pscustomobject]@{ Listener = $listener; PS = $ps; Handle = $handle; Url = $url }
    if (-not $NoBrowser) { Start-Process $url }
    Write-Host "進度頁面: $url"
}

function Set-ProgressStatus {
    param([int]$Current = -1, [int]$Total = -1, [string]$Message = $null)
    if ($Current -ge 0) { $script:ProgressState.Current = $Current }
    if ($Total -ge 0) { $script:ProgressState.Total = $Total }
    if ($null -ne $Message) { $script:ProgressState.Message = $Message }
}

function Add-ProgressResultRow {
    param([Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Columns)
    [void]$script:ProgressState.Results.Add($Columns)
}

function Add-ProgressMissingRow {
    param([Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Columns)
    [void]$script:ProgressState.Missing.Add($Columns)
}

function Complete-ProgressWebUI {
    param([string]$Summary = "", [string]$Next = "", [string]$NextUrl = "")
    $script:ProgressState.Next = $Next; $script:ProgressState.NextUrl = $NextUrl
    $script:ProgressState.Done = $true
    $script:ProgressState.Summary = $Summary
    $script:ProgressState.Message = "已完成"
}

# Stops the local server. Optional -- the page keeps working (polling
# will just start failing silently) even if the script exits without
# calling this, since it's a background thread tied to this process.
function Stop-ProgressWebUI {
    if ($script:ProgressServer) {
        try { $script:ProgressServer.Listener.Stop() } catch {}
        try { $script:ProgressServer.Listener.Close() } catch {}
        $script:ProgressServer = $null
    }
}
