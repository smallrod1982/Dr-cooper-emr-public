# Stand-in for perio_server.ps1 in the screen-recorded how-to video (see
# demo_stubs\run_attachment_review.ps1). Serves the real perio_form.html with
# the made-up server of docs\perio_guide_hook.js inside the page (made-up
# patients; saving and 「完成」 only change the page). The panoramic film is a
# real one when video\real_xrays.local.json names one ("perio_pano"; no
# patient name on the film), otherwise the guide's drawn placeholder.
param([int]$Port = 8789, [switch]$NoAutoOpen)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$video = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$root = Split-Path $video -Parent

$hook = [IO.File]::ReadAllText((Join-Path $root 'docs\perio_guide_hook.js'), [Text.Encoding]::UTF8)
$backend = [regex]::Match($hook, '(?s)//__BACKEND__(.*?)//__END_BACKEND__').Groups[1].Value
$pano = Join-Path $video 'work\perio_pano.jpg'
$panoJs = ''
if (Test-Path -LiteralPath $pano) {
    # The guide's server answers /api/pano with a drawing; hand out the film instead.
    $panoJs = @'
(function () {
  const demoFetch = window.fetch;
  window.fetch = (url, opt) => new URL(url, 'http://demo/').pathname === '/api/pano'
    ? window.__nativeFetch('/demo_pano.jpg').then(r => r.blob()).then(b => new Response(b, { headers: { 'X-Pano-Date': '20260902' } }))
    : demoFetch(url, opt);
})();
'@
}
$page = [IO.File]::ReadAllText((Join-Path $root 'perio_form.html'), [Text.Encoding]::UTF8)
if ($page -notmatch '/\*__PERIO_API__\*/') { throw 'perio_form.html 裡找不到 /*__PERIO_API__*/' }
$page = $page.Replace('/*__PERIO_API__*/', "window.__nativeFetch = window.fetch.bind(window);`n$backend`n$panoJs")
$pageBytes = [Text.Encoding]::UTF8.GetBytes($page)

$listener = New-Object Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "牙周填表頁面已就緒：http://localhost:$Port/"
while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    try {
        if ($ctx.Request.Url.AbsolutePath -eq '/demo_pano.jpg' -and (Test-Path -LiteralPath $pano)) { $b = [IO.File]::ReadAllBytes($pano); $ctx.Response.ContentType = 'image/jpeg' }
        else { $b = $pageBytes; $ctx.Response.ContentType = 'text/html; charset=utf-8' }
        $ctx.Response.Headers['Cache-Control'] = 'no-store'
        $ctx.Response.OutputStream.Write($b, 0, $b.Length)
    } catch {} finally { try { $ctx.Response.Close() } catch {} }
}
