# Stand-in for self_eval_settings.ps1 in the screen-recorded how-to video: the
# real window (code read from the project's own self_eval_settings.ps1) with a
# made-up doctor list. "Uploaded" pages go into video\work\demo_eval, never to
# the clinic's folder; Cooper is not read.
$ErrorActionPreference = 'Stop'
$repo = Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent
$here = $PSScriptRoot
$demoEval = Join-Path (Split-Path $PSScriptRoot -Parent) 'demo_eval'
$src = [IO.File]::ReadAllText((Join-Path $repo 'self_eval_settings.ps1'), [Text.Encoding]::UTF8)
$src = $src.Replace('. "$PSScriptRoot\self_eval.ps1"', '').Replace('$PSScriptRoot', '$here')

$script:Site = [pscustomobject]@{ SelfEvalPath = '\\ClinicNAS\共用\self_eval_forms'; SelfEvalFallback = $false }
function Assert-CooperReachable { }
function Get-SelfEvalDoctors { $o = [ordered]@{}; foreach ($n in '陳醫師', '林醫師', '王醫師') { $o[$n] = @($n) }; return $o }
function Get-SelfEvalFolder([string]$Doctor) { Join-Path $demoEval $Doctor }
function Get-SelfEvalFiles([string]$Doctor) {
    $dir = Get-SelfEvalFolder $Doctor
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    return @(Get-ChildItem -LiteralPath $dir -File -Filter *.jpg | Sort-Object Name)
}
function Set-SiteSetting { }
function Get-SiteConfig { $script:Site }

. ([scriptblock]::Create($src))
