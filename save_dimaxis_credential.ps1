<#
.SYNOPSIS
  Run this YOURSELF in your own terminal. It asks for the Dimaxis SOLID
  database username/password using Windows' own secure credential prompt
  (masked, not saved in your command history), and stores it in Windows
  Credential Manager under the name "DimaxisSolidDB".

  Nobody -- including this script, and Claude -- sees or logs the password.
  Future scripts read it back from Windows Credential Manager at run time.

  Run again any time to replace/update the stored password.
#>

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\credmgr.ps1"

Write-Host "=== 儲存 Dimaxis SOLID 資料庫帳密到 Windows 認證管理員 ===" -ForegroundColor Cyan
Write-Host "密碼輸入時不會顯示，也不會留在指令歷史紀錄裡。" -ForegroundColor DarkGray
Write-Host ""

$username = Read-Host "帳號 (例如 dba)"
$securePwd = Read-Host "密碼" -AsSecureString

Save-WindowsCredential -Target "DimaxisSolidDB" -Username $username -Password $securePwd

Write-Host ""
Write-Host "已儲存。帳號：$username（密碼已安全存放，不會顯示）" -ForegroundColor Green
