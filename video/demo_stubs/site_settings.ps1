# Stand-in for site_settings.ps1 in the screen-recorded how-to video: the real
# window (its code is read from the project's own site_settings.ps1), with
# made-up locations behind it. Nothing is looked up, tested for real or saved.
$ErrorActionPreference = 'Stop'
$repo = Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent
$here = $PSScriptRoot
$src = [IO.File]::ReadAllText((Join-Path $repo 'site_settings.ps1'), [Text.Encoding]::UTF8)
$src = $src.Replace('. "$PSScriptRoot\ezdent_pano_sql.ps1"', '').Replace('function Get-Dsn32 {', 'function Get-Dsn32Real {').Replace('$PSScriptRoot', '$here')
# The periapical test answers without connecting.
$src = $src.Replace('try { $c.Open(); $c.Close(); Set-Msg', 'try { Set-Msg')

$script:Site = [pscustomobject]@{ DimaxisDsn = 'Dimaxis SOLID'; CameraFolders = [string[]]@('\\ClinicNAS\camera\1F camera', '\\ClinicNAS\camera\2F camera'); SelfEvalPath = '\\ClinicNAS\共用\self_eval_forms'; SelfEvalFallback = $false }
function Find-CooperRoot { [pscustomobject]@{ Path = 'Z:\COOPER'; How = '從執行中的 Cooper 找到'; Problem = '' } }
function Test-CooperFolder($p) { $true }
function Resolve-CooperFolders($p) { @('Z:\COOPER') }
function Find-EzDentDbConfig { [pscustomobject]@{ Host = '192.168.1.50'; Port = 5432 } }
function Find-EzDentFilesRoot($h) { [pscustomobject]@{ Path = '\\XRAY-PC\D\VATECH\Common\FM\FMData\Files'; How = '自動找到（資料庫主機的分享資料夾）'; Problem = '' } }
function Resolve-EzDentFilesFolder($p) { "$p\Common\FM\FMData\Files" }
function Get-OrPromptWindowsCredential { [pscustomobject]@{ Username = 'demo'; Password = '' } }
function Connect-EzDentPanoDb { $null }
function Invoke-EzDentPanoQuery { [pscustomobject]@{ n = 20481 } }
function Set-SiteSetting { }
function Get-Dsn32 { $o = [ordered]@{}; $o['Dimaxis SOLID'] = 'SOLID ODBC Driver 4.1 - (UNICODE)'; $o['EzDent PostgreSQL'] = 'PostgreSQL Unicode'; return $o }
function Test-Path { param([Parameter(ValueFromPipeline)]$Path, [string]$LiteralPath) $true }

. ([scriptblock]::Create($src))
