# rec_lib.ps1 -- helpers for video\record_video.ps1 (the screen-recorded how-to video).
#   - moves the real mouse pointer smoothly (so the recording shows it), and
#     clicks the launcher / file window with it (our own windows only)
#   - drives the browser pages through Edge's DevTools connection (clicks,
#     keys, wheel) instead of synthetic OS input
#   - records the screen with ffmpeg (gdigrab) and notes when things happened,
#     so the narration, key labels and zooms can be lined up afterwards
# Nothing here reads patient data: the recorded pages are the demo pages.

Add-Type -AssemblyName System.Windows.Forms, System.Drawing, UIAutomationClient, UIAutomationTypes
if (-not ('RecNative' -as [type])) {
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Net.WebSockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

public static class RecNative {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint flags, int dx, int dy, int data, IntPtr extra);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr dlg, int id);
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
    [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr h, int attr, out RECT r, int size);

    public static IntPtr[] TopWindows() {
        List<IntPtr> list = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr l) { if (IsWindowVisible(h)) list.Add(h); return true; }, IntPtr.Zero);
        return list.ToArray();
    }
    public static string Title(IntPtr h) { StringBuilder s = new StringBuilder(512); GetWindowText(h, s, 512); return s.ToString(); }
    public static string Cls(IntPtr h) { StringBuilder s = new StringBuilder(256); GetClassName(h, s, 256); return s.ToString(); }
    public static uint Pid(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
    // The visible frame (Windows 11 windows have invisible resize borders around it).
    public static RECT Frame(IntPtr h) { RECT r; if (DwmGetWindowAttribute(h, 9, out r, Marshal.SizeOf(typeof(RECT))) != 0) GetWindowRect(h, out r); return r; }
    public static RECT Outer(IntPtr h) { RECT r; GetWindowRect(h, out r); return r; }
    // Puts the visible frame of a window exactly on the given rectangle.
    public static void Place(IntPtr h, int x, int y, int w, int hgt) {
        ShowWindow(h, 9);
        SetWindowPos(h, IntPtr.Zero, x, y, w, hgt, 0x0040);
        RECT o = Outer(h), f = Frame(h);
        int l = f.Left - o.Left, t = f.Top - o.Top, r = o.Right - f.Right, b = o.Bottom - f.Bottom;
        SetWindowPos(h, IntPtr.Zero, x - l, y - t, w + l + r, hgt + t + b, 0x0040);
    }
    public static void Click(int x, int y) { SetCursorPos(x, y); mouse_event(0x0002, 0, 0, 0, IntPtr.Zero); Thread.Sleep(70); mouse_event(0x0004, 0, 0, 0, IntPtr.Zero); }
}

// A minimal Chrome DevTools Protocol client: send a command, wait for its
// answer; events are kept in a list so a caller can wait for one.
public class Cdp : IDisposable {
    ClientWebSocket ws = new ClientWebSocket();
    int nextId = 0;
    readonly object gate = new object();
    readonly Dictionary<int, string> results = new Dictionary<int, string>();
    readonly List<string> events = new List<string>();
    Thread reader;
    public Cdp(string url) {
        ws.Options.KeepAliveInterval = TimeSpan.FromSeconds(20);
        ws.ConnectAsync(new Uri(url), CancellationToken.None).Wait(10000);
        reader = new Thread(Read); reader.IsBackground = true; reader.Start();
    }
    void Read() {
        byte[] buf = new byte[1 << 20];
        try {
            while (ws.State == WebSocketState.Open) {
                StringBuilder sb = new StringBuilder();
                WebSocketReceiveResult r;
                do { r = ws.ReceiveAsync(new ArraySegment<byte>(buf), CancellationToken.None).Result; sb.Append(Encoding.UTF8.GetString(buf, 0, r.Count)); } while (!r.EndOfMessage);
                string m = sb.ToString();
                int i = m.IndexOf("\"id\":");
                lock (gate) {
                    if (i >= 0 && i < 12) { int j = i + 5, k = j; while (k < m.Length && char.IsDigit(m[k])) k++; results[int.Parse(m.Substring(j, k - j))] = m; }
                    else events.Add(m);
                    Monitor.PulseAll(gate);
                }
            }
        } catch { }
    }
    public int Send(string method, string paramsJson) {
        int id;
        lock (gate) { id = ++nextId; }
        string msg = "{\"id\":" + id + ",\"method\":\"" + method + "\",\"params\":" + (string.IsNullOrEmpty(paramsJson) ? "{}" : paramsJson) + "}";
        byte[] b = Encoding.UTF8.GetBytes(msg);
        lock (ws) { ws.SendAsync(new ArraySegment<byte>(b), WebSocketMessageType.Text, true, CancellationToken.None).Wait(); }
        return id;
    }
    public string Wait(int id, int timeoutMs) {
        DateTime end = DateTime.Now.AddMilliseconds(timeoutMs);
        lock (gate) {
            while (!results.ContainsKey(id)) { int left = (int)(end - DateTime.Now).TotalMilliseconds; if (left <= 0) return null; Monitor.Wait(gate, left); }
            string r = results[id]; results.Remove(id); return r;
        }
    }
    public string WaitEvent(string method, int timeoutMs) {
        DateTime end = DateTime.Now.AddMilliseconds(timeoutMs);
        string key = "\"method\":\"" + method + "\"";
        lock (gate) {
            while (true) {
                for (int i = 0; i < events.Count; i++) if (events[i].Contains(key)) { string e = events[i]; events.RemoveRange(0, i + 1); return e; }
                int left = (int)(end - DateTime.Now).TotalMilliseconds; if (left <= 0) return null; Monitor.Wait(gate, left);
            }
        }
    }
    public void ClearEvents() { lock (gate) { events.Clear(); } }
    public void Dispose() { try { ws.CloseAsync(WebSocketCloseStatus.NormalClosure, "", CancellationToken.None).Wait(2000); } catch { } }
}
'@
}

# ---------------------------------------------------------------- the log of one recording
# Times are seconds since the first recorded frame (ffmpeg says when that was).
$script:Rec = $null
function Get-Now { [DateTimeOffset]::Now.ToUnixTimeMilliseconds() / 1000.0 }
function Get-RecTime { if ($script:Rec -and $script:Rec.Start) { [Math]::Round((Get-Now) - $script:Rec.Start, 3) } else { 0 } }
function Add-RecEvent([hashtable]$e) { if ($script:Rec) { $e.t = Get-RecTime; [void]$script:Rec.Events.Add($e) } }

function Start-ScreenRecording([string]$out, [int]$x = 0, [int]$y = 0, [int]$w = 1920, [int]$h = 1032) {
    $psi = New-Object Diagnostics.ProcessStartInfo $script:FfmpegExe, ("-y -hide_banner -f gdigrab -framerate 30 -offset_x $x -offset_y $y -video_size ${w}x$h -draw_mouse 1 -i desktop -c:v libx264 -preset ultrafast -crf 14 -pix_fmt yuv420p -fps_mode cfr -r 30 `"$out`"")
    $psi.UseShellExecute = $false; $psi.RedirectStandardInput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true
    $launched = Get-Now
    $p = [Diagnostics.Process]::Start($psi)
    # Events are stamped against an estimate of the first frame; Stop-ScreenRecording
    # moves them onto the real one (gdigrab reports it as wall-clock seconds).
    $script:Rec = @{ Proc = $p; Out = $out; Start = $launched + 0.08; Events = (New-Object Collections.ArrayList); Beats = (New-Object Collections.ArrayList) }
    $script:Rec.ErrTask = $p.StandardError.ReadToEndAsync()
    $deadline = $launched + 8
    while ((Get-Now) -lt $deadline -and -not (Test-Path -LiteralPath $out)) { Start-Sleep -Milliseconds 50 }
    Start-Sleep -Milliseconds 500
}
function Stop-ScreenRecording {
    $r = $script:Rec
    $stopAt = Get-Now
    $r.Proc.StandardInput.Write('q'); $r.Proc.StandardInput.Flush()
    if (-not $r.Proc.WaitForExit(60000)) { $r.Proc.Kill() }
    $err = $r.ErrTask.Result
    $m = [regex]::Match($err, 'start:? ([0-9]{9,}\.[0-9]+)')
    if (-not $m.Success) { throw "讀不到錄影開始時間：$($err.Substring(0, [Math]::Min(600, $err.Length)))" }
    $start = [double]$m.Groups[1].Value
    $shift = $r.Start - $start
    foreach ($e in $r.Events) { $e.t = [Math]::Round($e.t + $shift, 3) }
    foreach ($b in $r.Beats) { $b.Start = [Math]::Round($b.Start + $shift, 3) }
    $r.Start = $start
    $r.Duration = [Math]::Round($stopAt - $start, 2)
    $script:Rec = $null
    return $r
}

# ---------------------------------------------------------------- the pointer
$script:CursorAt = [Drawing.Point]::new(960, 540)
function Move-Pointer([double]$x, [double]$y, [double]$sec = -1) {
    $from = [Windows.Forms.Cursor]::Position
    $dx = $x - $from.X; $dy = $y - $from.Y; $dist = [Math]::Sqrt($dx * $dx + $dy * $dy)
    if ($sec -lt 0) { $sec = [Math]::Min(1.0, 0.32 + $dist / 2400) }
    $n = [Math]::Max(1, [int]($sec * 90))
    # A slight curve, like a hand: the middle bends a little off the straight line.
    $bend = [Math]::Min(60, $dist * 0.08)
    $nx = if ($dist -gt 0) { -$dy / $dist } else { 0 }; $ny = if ($dist -gt 0) { $dx / $dist } else { 0 }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    for ($i = 1; $i -le $n; $i++) {
        $u = $i / $n; $s = $u * $u * (3 - 2 * $u); $arc = [Math]::Sin([Math]::PI * $s) * $bend
        [void][RecNative]::SetCursorPos([int]($from.X + $dx * $s + $nx * $arc), [int]($from.Y + $dy * $s + $ny * $arc))
        $wait = [int]($sec * 1000 * $i / $n - $sw.ElapsedMilliseconds); if ($wait -gt 0) { Start-Sleep -Milliseconds $wait }
    }
    [void][RecNative]::SetCursorPos([int]$x, [int]$y)
}
function Wait-Sec([double]$s) { if ($s -gt 0) { Start-Sleep -Milliseconds ([int]($s * 1000)) } }

# ---------------------------------------------------------------- browser pages (Edge + DevTools)
$script:EdgeExe = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
$script:CdpPort = 9333
$script:Pages = @{}
# Opens an app window (no tabs or address bar) on $url and connects to it.
# An app window (no tabs or address bar) on $url, connected through DevTools.
# It is loaded once more after $initJs is in place (runs before the page's own
# scripts) and the light system theme is emulated, so it looks the same on every PC.
function Open-RecPage([string]$name, [string]$url, [string]$profileDir, [int[]]$rect, [double]$scale = 1.25, [string]$initJs = '') {
    $known = @(Get-RecHwnds)
    $before = @(); try { $before = @((Invoke-RestMethod "http://127.0.0.1:$($script:CdpPort)/json" -TimeoutSec 2) | ForEach-Object { $_ } | ForEach-Object { $_.id }) } catch {}
    Start-Process $script:EdgeExe -ArgumentList @("--remote-debugging-port=$($script:CdpPort)", "--user-data-dir=`"$profileDir`"", '--no-first-run', '--no-default-browser-check', '--disable-features=msEdgeSidebarV2,msHubApps,msUndersideButton,TranslateUI,msEdgeEnableNurturingFramework,CalculateNativeWinOcclusion', '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding', '--disable-extensions', '--disable-sync', '--disable-component-update', '--no-pings', "--force-device-scale-factor=$scale", '--disable-session-crashed-bubble', "--app=$url")
    $target = $null
    for ($i = 0; $i -lt 80 -and -not $target; $i++) {
        Start-Sleep -Milliseconds 250
        try { $list = Invoke-RestMethod "http://127.0.0.1:$($script:CdpPort)/json" -TimeoutSec 2; $target = $list | ForEach-Object { $_ } | Where-Object { $_.type -eq 'page' -and $before -notcontains $_.id } | Select-Object -First 1 } catch {}
    }
    if (-not $target) { throw "Edge 沒有打開 $url" }
    $cdp = [Cdp]::new([string]$target.webSocketDebuggerUrl)
    $page = @{ Name = $name; Cdp = $cdp; Hwnd = [IntPtr]::Zero; Scale = $scale; Rect = $rect; TargetId = [string]$target.id }
    $script:Pages[$name] = $page
    [void](Invoke-Cdp $page 'Page.enable')
    [void](Invoke-Cdp $page 'Emulation.setEmulatedMedia' @{ features = @(@{ name = 'prefers-color-scheme'; value = 'light' }) })
    if ($initJs) { [void](Invoke-Cdp $page 'Page.addScriptToEvaluateOnNewDocument' @{ source = $initJs }) }
    Wait-PageReady $page
    [void](Invoke-Cdp $page 'Page.reload' @{ ignoreCache = $true })
    Start-Sleep -Milliseconds 300
    # Its window: the new msedge top-level window.
    for ($i = 0; $i -lt 60 -and $page.Hwnd -eq [IntPtr]::Zero; $i++) {
        $new = @(Get-RecHwnds | Where-Object { $known -notcontains $_ })
        if ($new.Count) { $page.Hwnd = $new[0] } else { Start-Sleep -Milliseconds 200 }
    }
    if ($page.Hwnd -eq [IntPtr]::Zero) { throw "找不到 $name 的 Edge 視窗" }
    [RecNative]::Place($page.Hwnd, $rect[0], $rect[1], $rect[2], $rect[3])
    Wait-PageReady $page ("location.href.startsWith(" + ($url | ConvertTo-Json) + ") && document.readyState === 'complete'")
    Close-StrayPages
    return $page
}
function Get-RecHwnds { [RecNative]::TopWindows() | Where-Object { [RecNative]::Cls($_) -eq 'Chrome_WidgetWin_1' -and (Get-Process -Id ([RecNative]::Pid($_)) -ErrorAction SilentlyContinue).ProcessName -eq 'msedge' -and [RecNative]::Title($_) } }
function Invoke-Cdp($page, [string]$method, $params = $null, [int]$timeout = 15000, [switch]$NoWait) {
    $json = if ($null -eq $params) { '{}' } elseif ($params -is [string]) { $params } else { $params | ConvertTo-Json -Compress -Depth 8 }
    $id = $page.Cdp.Send($method, $json)
    if ($NoWait) { return $id }
    $r = $page.Cdp.Wait($id, $timeout)
    if (-not $r) { throw "DevTools 沒有回應：$method" }
    $o = $r | ConvertFrom-Json
    if ($o.error) { throw "DevTools $method：$($o.error.message)" }
    return $o.result
}
function Invoke-Js($page, [string]$expr) {
    $r = Invoke-Cdp $page 'Runtime.evaluate' @{ expression = $expr; returnByValue = $true; awaitPromise = $true }
    if ($r.exceptionDetails) { throw "頁面 JS 錯誤：$($r.exceptionDetails.exception.description) <- $expr" }
    return $r.result.value
}
function Wait-PageReady($page, [string]$cond = "document.readyState === 'complete'") {
    for ($i = 0; $i -lt 100; $i++) { try { if (Invoke-Js $page $cond) { return } } catch {}; Start-Sleep -Milliseconds 200 }
    throw "頁面沒有準備好：$cond"
}
# Screen position of the page's top-left corner (physical pixels).
function Get-PageOrigin($page) {
    $child = [RecNative]::FindWindowEx($page.Hwnd, [IntPtr]::Zero, 'Chrome_RenderWidgetHostHWND', $null)
    if ($child -ne [IntPtr]::Zero) { $r = [RecNative]::Outer($child); return @($r.Left, $r.Top) }
    # The visible frame minus a thin border on the left, right and bottom; the title bar is on top.
    if (-not $page.Origin -or ((Get-Now) - $page.OriginAt) -gt 2) {
        $f = [RecNative]::Frame($page.Hwnd)
        $v = Invoke-Js $page '[innerWidth, innerHeight]'
        $bw = (($f.Right - $f.Left) - $v[0] * $page.Scale) / 2
        $page.Origin = @(($f.Left + $bw), ($f.Bottom - $bw - $v[1] * $page.Scale)); $page.OriginAt = Get-Now
    }
    return $page.Origin
}
# Screen rectangle [x, y, w, h] of the first element matching a CSS selector
# (or a JS expression giving an element when it starts with "js:").
function Get-ElRect($page, [string]$sel) {
    $el = if ($sel.StartsWith('js:')) { $sel.Substring(3) } else { "document.querySelector(" + ($sel | ConvertTo-Json) + ")" }
    $v = Invoke-Js $page "(() => { const e = $el; if (!e) return null; const r = e.getBoundingClientRect(); return [r.left, r.top, r.width, r.height, innerHeight]; })()"
    if (-not $v) { throw "頁面上找不到：$sel" }
    $o = Get-PageOrigin $page; $k = $page.Scale
    return @{ X = $o[0] + $v[0] * $k; Y = $o[1] + $v[1] * $k; W = $v[2] * $k; H = $v[3] * $k; CssTop = $v[1]; CssH = $v[3]; ViewH = $v[4] }
}
# Wheel-scrolls (like a person) until the element is comfortably in view.
function Wait-ScrollStill($page) {
    $last = -1
    for ($i = 0; $i -lt 40; $i++) { $y = Invoke-Js $page 'scrollY'; if ($y -eq $last) { return }; $last = $y; Start-Sleep -Milliseconds 90 }
}
function Show-El($page, [string]$sel, [double]$topFrac = 0.22) {
    # Smooth scrolling, as a mouse wheel would do it, until the element sits
    # comfortably in view and nothing stuck to the top of the page (a sticky
    # film panel, a toolbar) covers it.
    $el = if ($sel.StartsWith('js:')) { $sel.Substring(3) } else { "document.querySelector(" + ($sel | ConvertTo-Json) + ")" }
    $coverJs = "(() => { const e = $el; if (!e) return 0; const r = e.getBoundingClientRect(); const y = r.top + Math.min(r.height / 2, 14); if (y < 0 || y > innerHeight) return 0; const hit = document.elementFromPoint(r.left + Math.min(r.width / 2, 40), y); if (!hit || e.contains(hit) || hit.contains(e)) return 0; return hit.getBoundingClientRect().bottom; })()"
    for ($n = 0; $n -lt 4; $n++) {
        Wait-ScrollStill $page
        $r = Get-ElRect $page $sel
        $cover = [double](Invoke-Js $page $coverJs)
        $minTop = [Math]::Max(60, $cover + 24)
        if ($cover -le 0 -and $r.CssTop -ge 60 -and ($r.CssTop + [Math]::Min($r.CssH, $r.ViewH * 0.6)) -le ($r.ViewH - 40)) { return $r }
        $dy = if ($cover -gt 0) { $r.CssTop - $minTop } else { $r.CssTop - [Math]::Max($minTop, $r.ViewH * $topFrac) }
        if ($env:REC_DEBUG) { Write-Host "  show-el $sel top=$($r.CssTop) cover=$cover dy=$dy scrollY=$(Invoke-Js $page 'scrollY')" }
        $y0 = Invoke-Js $page 'scrollY'
        [void](Invoke-Js $page "window.scrollBy({ top: $([Math]::Round($dy)), behavior: 'smooth' }); 0")
        Start-Sleep -Milliseconds 250
        # No animation frames (the window counted as hidden): jump instead.
        if ((Invoke-Js $page 'scrollY') -eq $y0) { [void](Invoke-Js $page "window.scrollBy(0, $([Math]::Round($dy))); 0") }
        Start-Sleep -Milliseconds 100
        if ((Invoke-Js $page 'scrollY') -eq $y0) { break }    # cannot scroll further
    }
    Wait-ScrollStill $page
    return (Get-ElRect $page $sel)
}function Scroll-Page($page, [double]$cssDy) {
    [void](Invoke-Js $page "window.scrollBy({ top: $([Math]::Round($cssDy)), behavior: 'smooth' }); 0")
    Start-Sleep -Milliseconds 150
    Wait-ScrollStill $page
}# Moves the pointer onto an element and clicks it through DevTools.
# -Dialog: the click opens a confirm() box; it is shown for a moment, then accepted.
function Click-El($page, [string]$sel, [double]$fx = 0.5, [double]$fy = 0.5, [switch]$Dialog, [switch]$NoScroll, [double]$moveSec = -1) {
    $r = if ($NoScroll) { Get-ElRect $page $sel } else { Show-El $page $sel }
    $x = $r.X + $r.W * $fx; $y = $r.Y + $r.H * $fy
    Move-Pointer $x $y $moveSec
    # The page may still have been moving (smooth scrolling, a card redrawn): aim again.
    $r = Get-ElRect $page $sel; $x2 = $r.X + $r.W * $fx; $y2 = $r.Y + $r.H * $fy
    if ([Math]::Abs($x2 - $x) + [Math]::Abs($y2 - $y) -gt 3) { $x = $x2; $y = $y2; Move-Pointer $x $y 0.18 }
    Start-Sleep -Milliseconds 140
    $o = Get-PageOrigin $page; $cx = ($x - $o[0]) / $page.Scale; $cy = ($y - $o[1]) / $page.Scale
    Add-RecEvent @{ type = 'click'; x = [int]$x; y = [int]$y }
    $page.Cdp.ClearEvents()
    [void](Invoke-Cdp $page 'Input.dispatchMouseEvent' @{ type = 'mouseMoved'; x = $cx; y = $cy })
    [void](Invoke-Cdp $page 'Input.dispatchMouseEvent' @{ type = 'mousePressed'; x = $cx; y = $cy; button = 'left'; buttons = 1; clickCount = 1 })
    Start-Sleep -Milliseconds 60
    $up = Invoke-Cdp $page 'Input.dispatchMouseEvent' @{ type = 'mouseReleased'; x = $cx; y = $cy; button = 'left'; buttons = 0; clickCount = 1 } -NoWait
    if ($Dialog) {
        $ev = $page.Cdp.WaitEvent('Page.javascriptDialogOpening', 5000)
        if ($ev) { Start-Sleep -Milliseconds 2200; [void](Invoke-Cdp $page 'Page.handleJavaScriptDialog' @{ accept = $true }) }
    }
    [void]$page.Cdp.Wait($up, 15000)
    Start-Sleep -Milliseconds 120
}
$script:KeyDefs = @{
    Enter = @(13, 'Enter', "`r"); Delete = @(46, 'Delete', ''); Escape = @(27, 'Escape', ''); ArrowRight = @(39, 'ArrowRight', ''); ArrowLeft = @(37, 'ArrowLeft', '')
    ArrowDown = @(40, 'ArrowDown', ''); ArrowUp = @(38, 'ArrowUp', ''); Backspace = @(8, 'Backspace', ''); Tab = @(9, 'Tab', '')
}
$script:KeyLabels = @{ Enter = 'Enter'; Delete = 'Delete'; Escape = 'Esc'; ArrowRight = '→'; ArrowLeft = '←'; ArrowDown = '↓'; ArrowUp = '↑'; Backspace = 'Backspace'; Tab = 'Tab' }
function Send-Key($page, [string]$key, [switch]$NoLabel) {
    if ($script:KeyDefs.ContainsKey($key)) { $d = $script:KeyDefs[$key]; $vk = $d[0]; $code = $d[1]; $text = $d[2] }
    elseif ($key -match '^[0-9]$') { $vk = 48 + [int]$key; $code = "Digit$key"; $text = $key }
    else { throw "不認得的按鍵 $key" }
    if (-not $NoLabel) { Add-RecEvent @{ type = 'key'; label = $(if ($script:KeyLabels[$key]) { $script:KeyLabels[$key] } else { $key }) } }
    $down = @{ type = $(if ($text) { 'keyDown' } else { 'rawKeyDown' }); key = $key; code = $code; windowsVirtualKeyCode = $vk; nativeVirtualKeyCode = $vk }
    if ($text) { $down.text = $text; $down.unmodifiedText = $text }
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' $down)
    Start-Sleep -Milliseconds 50
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' @{ type = 'keyUp'; key = $key; code = $code; windowsVirtualKeyCode = $vk; nativeVirtualKeyCode = $vk })
}
function Show-Page($page) {
    Close-StrayPages
    [void][RecNative]::ShowWindow($page.Hwnd, 9)
    [void](Invoke-Cdp $page 'Page.bringToFront')
    [RecNative]::Place($page.Hwnd, $page.Rect[0], $page.Rect[1], $page.Rect[2], $page.Rect[3])
}
# Pages this browser opened on its own (a welcome page, an extension's page):
# closed, so they never cover the recorded window.
function Close-StrayPages {
    $ours = @($script:Pages.Values | ForEach-Object { $_.TargetId })
    try { $list = Invoke-RestMethod "http://127.0.0.1:$($script:CdpPort)/json" -TimeoutSec 2 } catch { return }
    foreach ($tg in ($list | ForEach-Object { $_ })) {
        if ($tg.type -eq 'page' -and $ours -notcontains $tg.id) { try { $null = Invoke-WebRequest "http://127.0.0.1:$($script:CdpPort)/json/close/$($tg.id)" -UseBasicParsing -TimeoutSec 2 } catch {} }
    }
}