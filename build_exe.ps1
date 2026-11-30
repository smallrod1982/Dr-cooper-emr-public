# build_exe.ps1
# Builds 健保附件工具.exe -- the window assistants double-click -- from
# launcher\AttachmentTool.cs, with the C# compiler that ships with Windows'
# .NET Framework 4 (nothing to install). Run it again after changing the .cs
# file; the .ps1 scripts are not compiled in, so changing those needs no
# rebuild.
#
# The exe is only a launcher: it has to stay in this folder next to the
# scripts. To put it on a desktop, make a shortcut to it (-DesktopShortcut).

param([switch]$DesktopShortcut)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$csc = @("$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe", "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $csc) { throw "找不到 .NET Framework 4 的 C# 編譯器（csc.exe）。" }

$src = "$PSScriptRoot\launcher\AttachmentTool.cs"
$out = "$PSScriptRoot\健保附件工具.exe"
# The icon (launcher\app.ico, drawn by launcher\make_icon.ps1).
$ico = "$PSScriptRoot\launcher\app.ico"
$icoArg = @(if (Test-Path -LiteralPath $ico) { "/win32icon:$ico" })
& $csc /nologo /target:winexe /platform:anycpu /codepage:65001 /optimize+ "/out:$out" @icoArg /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll $src
if ($LASTEXITCODE -ne 0) { throw "編譯失敗（csc 結束代碼 $LASTEXITCODE）。" }
Write-Host "已產生：$out（$((Get-Item -LiteralPath $out).Length) bytes）"

if ($DesktopShortcut) {
    $lnk = Join-Path ([Environment]::GetFolderPath('Desktop')) '健保附件工具.lnk'
    $sh = New-Object -ComObject WScript.Shell
    $s = $sh.CreateShortcut($lnk)
    $s.TargetPath = $out
    $s.WorkingDirectory = $PSScriptRoot
    $s.Description = '找出缺 X 光片／照片的就診，確認後寫入 Cooper'
    $s.IconLocation = "$out,0"
    $s.Save()
    Write-Host "已在桌面建立捷徑：$lnk"
}
