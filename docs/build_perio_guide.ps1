# build_perio_guide.ps1
# Re-takes the screenshots of docs\perio_guide.html (the doctors' guide to the
# 牙周病統合治療 form) after the form changes:
#
#   powershell -ExecutionPolicy Bypass -File docs\build_perio_guide.ps1
#
# The form runs from a temporary copy with docs\perio_guide_hook.js inside:
# made-up patients, a drawn placeholder instead of a panoramic film, a fixed
# AI reading. No server, no Cooper, no EzDent, no AI service, no real data.
# Screenshots go to docs\perio_guide\<scene>.png (headless Microsoft Edge).

param([int]$Width = 1280)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path $PSScriptRoot 'work'
$shots = Join-Path $PSScriptRoot 'perio_guide'
foreach ($d in $work, $shots) { New-Item -ItemType Directory -Force -Path $d | Out-Null }
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $edge) { throw '找不到 Microsoft Edge' }

$hook = [IO.File]::ReadAllText("$PSScriptRoot\perio_guide_hook.js", [Text.Encoding]::UTF8)
$backend = [regex]::Match($hook, '(?s)//__BACKEND__(.*?)//__END_BACKEND__').Groups[1].Value
$scene = [regex]::Match($hook, '(?s)//__SCENE__(.*?)//__END_SCENE__').Groups[1].Value
$page = [IO.File]::ReadAllText("$root\perio_form.html", [Text.Encoding]::UTF8)
if ($page -notmatch '/\*__PERIO_API__\*/') { throw 'perio_form.html 裡找不到 /*__PERIO_API__*/' }
$page = $page.Replace('/*__PERIO_API__*/', $backend).Replace('</body>', "<script>`n$scene`n</script>`n</body>")
$demo = Join-Path $work 'perio_guide_demo.html'
[IO.File]::WriteAllText($demo, $page, (New-Object Text.UTF8Encoding($false)))
$url = 'file:///' + (($demo -replace '\\', '/') -replace ' ', '%20')

$scenes = [ordered]@{ list = 560; batch = 560; pre_ai = 980; pre_edit = 980; pre_lock = 700; plaque = 980; post = 980; out_draft = 1000; out_ready = 1000; finish = 420 }
foreach ($s in $scenes.Keys) {
    $out = Join-Path $shots "$s.png"
    if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
    $p = Start-Process -FilePath $edge -ArgumentList @('--headless=new', '--disable-gpu', '--hide-scrollbars', '--no-first-run', '--no-default-browser-check',
        "--user-data-dir=`"$work\edge_profile`"", "--window-size=$Width,$($scenes[$s])", '--force-device-scale-factor=1.25',
        '--virtual-time-budget=15000', "--screenshot=`"$out`"", "`"$url#s=$s`"") -PassThru -WindowStyle Hidden
    $p.WaitForExit(60000) | Out-Null
    for ($i = 0; $i -lt 40 -and -not (Test-Path -LiteralPath $out); $i++) { Start-Sleep -Milliseconds 300 }
    if (-not (Test-Path -LiteralPath $out)) { throw "拍不到 $s" }
    Write-Host "$s.png"
}
Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
