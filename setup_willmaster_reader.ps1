# setup_willmaster_reader.ps1
# Makes a read-only SQL Server account for this tool on Will-Master's database
# host, so the other PCs of the clinic can find films without knowing the
# account Will-Master itself uses (that one is not in any settings file, and
# the people at the clinic were never told it -- 2026-12-10).
#
# Run ON THE DATABASE HOST, signed in to Windows as an administrator of its SQL
# Server (the same sign-in the tool already reads the database with there):
#   「位置設定」→「建立唯讀帳號…」, or
#   powershell -ExecutionPolicy Bypass -STA -File setup_willmaster_reader.ps1
#
# What it does:
#   - asks for a new password in a window of its own (typed twice). The
#     password goes straight to SQL Server; it is not written to any file, not
#     kept on this PC and not shown anywhere.
#   - creates the login $script:WillMasterReaderLogin (or, when it is there
#     already, sets a new password after asking), a user for it in the
#     "willmaster" database, and GRANT SELECT on the tables this tool reads
#     ($script:WillMasterReaderTables: image, storagemgr) -- nothing else: not
#     the patient table, no writing. Will-Master's own accounts and data are
#     not touched.
#   - signs in with the new account and checks: both tables can be read,
#     another table cannot, nothing can be changed.
#
# On the other PCs: 「位置設定」→「測試連線」, account as shown at the end here,
# the password chosen here; it is kept there in Windows Credential Manager.
#
#   -Check   no window, changes nothing: says whether the account exists and
#            what it may do (run as the administrator).
#
# To take the account away again (as the administrator, in the database):
#   USE willmaster; DROP USER drcooper_reader;  then  DROP LOGIN drcooper_reader;
param([switch]$Check)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\willmaster_export.ps1"    # site_config; $script:WillMasterReaderLogin, $script:WillMasterReaderTables
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$login = $script:WillMasterReaderLogin
if ($login -notmatch '^[a-z][a-z0-9_]{2,30}$') { throw "帳號名稱不合規定：$login" }
foreach ($t in $script:WillMasterReaderTables) { if ($t -notmatch '^[A-Za-z][A-Za-z0-9_]{0,60}$') { throw "資料表名稱不合規定：$t" } }

function Show-Note([string]$text, [string]$icon = 'Information') {
    if ($Check) { Write-Output $text; return }
    [void][Windows.Forms.MessageBox]::Show($text, 'Will-Master 唯讀帳號', 'OK', $icon)
}
function Open-Sql([string]$server, [string]$database, [string]$user, [string]$password) {
    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $b['Data Source'] = $server; $b['Initial Catalog'] = $database; $b['Connect Timeout'] = 10; $b['Application Name'] = 'DrCooperAttachmentSetup'
    if ($user) { $b['Integrated Security'] = $false; $b['User ID'] = $user; $b['Password'] = $password } else { $b['Integrated Security'] = $true }
    $c = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
    $c.Open()
    return $c
}
function Get-Scalar($conn, [string]$sql, [hashtable]$params = @{}) {
    $cmd = $conn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = 30
    foreach ($k in $params.Keys) { [void]$cmd.Parameters.AddWithValue("@$k", $params[$k]) }
    return $cmd.ExecuteScalar()
}
function Invoke-Sql($conn, [string]$sql, [hashtable]$params = @{}) {
    $cmd = $conn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = 30
    foreach ($k in $params.Keys) { [void]$cmd.Parameters.AddWithValue("@$k", $params[$k]) }
    [void]$cmd.ExecuteNonQuery()
}
function Get-InnerMessage($err) { $e = $err.Exception; while ($e.InnerException) { $e = $e.InnerException }; return $e.Message }

# What the account may do in the database, as the administrator sees it: one
# line per permission ("SELECT on dbo.image").
function Get-ReaderPermissions($adminConn) {
    $cmd = $adminConn.CreateCommand()
    $cmd.CommandText = @"
SELECT CAST(p.permission_name AS nvarchar(200)) COLLATE DATABASE_DEFAULT + N' on ' + ISNULL(s.name COLLATE DATABASE_DEFAULT + N'.' + o.name COLLATE DATABASE_DEFAULT, CAST(p.class_desc AS nvarchar(200)) COLLATE DATABASE_DEFAULT) AS what
FROM sys.database_permissions p
JOIN sys.database_principals u ON u.principal_id = p.grantee_principal_id
LEFT JOIN sys.objects o ON p.class = 1 AND o.object_id = p.major_id
LEFT JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE u.name = @n AND p.state IN ('G', 'W')
UNION ALL
SELECT N'member of ' + r.name COLLATE DATABASE_DEFAULT FROM sys.database_role_members m
JOIN sys.database_principals r ON r.principal_id = m.role_principal_id
JOIN sys.database_principals u ON u.principal_id = m.member_principal_id
WHERE u.name = @n
ORDER BY 1
"@
    [void]$cmd.Parameters.AddWithValue('@n', $login)
    $out = @(); $r = $cmd.ExecuteReader()
    try { while ($r.Read()) { $out += [string]$r[0] } } finally { $r.Close() }
    return $out
}

# ---- where, and as whom ----
$server = [string]$script:Site.WillMasterServer
if (-not $server -or -not (Test-WillMasterOnDbHost)) {
    Show-Note "請在 Will-Master 的資料庫主機上執行（這台電腦不是：$(if ($server) { "資料庫在 $server" } else { '找不到 Will-Master 的資料庫' })）。" 'Warning'
    exit 2
}
try { $admin = Open-Sql $server 'willmaster' }
catch { Show-Note "用這台電腦的 Windows 登入連不上 Will-Master 的資料庫（$server）：$(Get-InnerMessage $_)" 'Error'; exit 2 }
try {
    if ([int](Get-Scalar $admin "SELECT ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0)") -ne 1) {
        Show-Note '目前登入 Windows 的帳號不是這台 SQL Server 的管理員，不能建立帳號。請用安裝 Will-Master 時的那個 Windows 帳號登入再試。' 'Warning'; exit 2
    }
    $exists = [int](Get-Scalar $admin 'SELECT COUNT(*) FROM sys.server_principals WHERE name = @n' @{ n = $login }) -gt 0

    if ($Check) {
        Write-Output "server: $server"
        Write-Output "account $login exists: $exists"
        if ($exists) {
            Write-Output "disabled: $([int](Get-Scalar $admin 'SELECT CAST(is_disabled AS int) FROM sys.server_principals WHERE name = @n' @{ n = $login }))"
            Write-Output "server roles: $([int](Get-Scalar $admin 'SELECT COUNT(*) FROM sys.server_role_members m JOIN sys.server_principals u ON u.principal_id = m.member_principal_id WHERE u.name = @n' @{ n = $login }))"
            $perms = @(Get-ReaderPermissions $admin)
            Write-Output "permissions in willmaster ($($perms.Count)):"
            $perms | ForEach-Object { Write-Output "  $_" }
        }
        exit 0
    }

    if ([int](Get-Scalar $admin "SELECT CAST(SERVERPROPERTY('IsIntegratedSecurityOnly') AS int)") -eq 1) {
        Show-Note '這台 SQL Server 只接受 Windows 登入，不接受帳號密碼登入，所以建了帳號其他電腦也用不了。要改這個設定得重新啟動資料庫，請找安裝 Will-Master 的廠商處理。' 'Warning'; exit 2
    }
    if ($exists -and [Windows.Forms.MessageBox]::Show("唯讀帳號 $login 已經有了。要重新設定它的密碼嗎？`n`n重設之後，其他電腦要在「位置設定」按「測試連線」重新輸入新密碼。", 'Will-Master 唯讀帳號', 'YesNo', 'Question') -ne 'Yes') { exit 1 }

    # ---- the password: typed here, twice ----
    $form = New-Object Windows.Forms.Form
    $form.Text = 'Will-Master 唯讀帳號'; $form.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 10)
    $form.ClientSize = New-Object Drawing.Size(470, 300); $form.StartPosition = 'CenterScreen'; $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false; $form.MinimizeBox = $false; $form.TopMost = $true
    $info = New-Object Windows.Forms.Label; $info.Location = New-Object Drawing.Point(18, 14); $info.Size = New-Object Drawing.Size(434, 96)
    $info.Text = "要在這台電腦的 Will-Master 資料庫建立一個只能讀片子記錄的帳號，給健保附件工具在其他電腦上用。`n`n帳號：$login`n請自己設定一組新密碼（至少 10 個字），並記下來：其他電腦第一次連線時要輸入。"
    $form.Controls.Add($info)
    $boxes = @()
    foreach ($row in @(@('新密碼', 126), @('再輸入一次', 166))) {
        $l = New-Object Windows.Forms.Label; $l.Text = $row[0]; $l.Location = New-Object Drawing.Point(18, ($row[1] + 3)); $l.Size = New-Object Drawing.Size(100, 24); $form.Controls.Add($l)
        $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(124, $row[1]); $t.Size = New-Object Drawing.Size(328, 28); $t.UseSystemPasswordChar = $true; $t.MaxLength = 64
        $form.Controls.Add($t); $boxes += $t
    }
    $warn = New-Object Windows.Forms.Label; $warn.Location = New-Object Drawing.Point(18, 204); $warn.Size = New-Object Drawing.Size(434, 40); $warn.ForeColor = [Drawing.Color]::FromArgb(190, 40, 46); $form.Controls.Add($warn)
    $ok = New-Object Windows.Forms.Button; $ok.Text = '建立'; $ok.Location = New-Object Drawing.Point(262, 252); $ok.Size = New-Object Drawing.Size(90, 32); $form.Controls.Add($ok)
    $cancel = New-Object Windows.Forms.Button; $cancel.Text = '取消'; $cancel.Location = New-Object Drawing.Point(362, 252); $cancel.Size = New-Object Drawing.Size(90, 32); $cancel.DialogResult = 'Cancel'; $form.Controls.Add($cancel)
    $form.AcceptButton = $ok; $form.CancelButton = $cancel
    $ok.Add_Click({
        if ($boxes[0].Text.Length -lt 10) { $warn.Text = '密碼至少要 10 個字。'; return }
        if ($boxes[0].Text -cne $boxes[1].Text) { $warn.Text = '兩次輸入的密碼不一樣。'; return }
        if ($boxes[0].Text -ieq $login) { $warn.Text = '密碼不能跟帳號一樣。'; return }
        $form.DialogResult = 'OK'
    })
    if ($form.ShowDialog() -ne 'OK') { exit 1 }
    $password = $boxes[0].Text
    $boxes | ForEach-Object { $_.Text = '' }

    # ---- the login, its user in the database, and what it may read ----
    # The password travels as a parameter and is quoted by SQL Server itself
    # (QUOTENAME); the names are the fixed ones checked at the top.
    try {
        $verb = $(if ($exists) { 'ALTER' } else { 'CREATE' })
        $options = $(if ($exists) { '' } else { ', DEFAULT_DATABASE = [willmaster], CHECK_POLICY = ON, CHECK_EXPIRATION = OFF' })
        Invoke-Sql $admin "DECLARE @sql nvarchar(max) = N'$verb LOGIN [$login] WITH PASSWORD = ' + QUOTENAME(@pwd, '''') + N'$options'; EXEC (@sql);" @{ pwd = $password }
        if ($exists) { Invoke-Sql $admin "ALTER LOGIN [$login] ENABLE" }
        Invoke-Sql $admin "IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = N'$login') CREATE USER [$login] FOR LOGIN [$login] ELSE ALTER USER [$login] WITH LOGIN = [$login]"
        foreach ($t in $script:WillMasterReaderTables) { Invoke-Sql $admin "GRANT SELECT ON OBJECT::dbo.[$t] TO [$login]" }
    } catch {
        $password = $null
        $m = Get-InnerMessage $_
        if ($m -match '(?i)password|密碼') { $m = "SQL Server 不接受這組密碼（太簡單，不符合這台電腦的密碼規則）。請再執行一次，換一組有大小寫英文、數字的密碼。`n`n$m" }
        Show-Note "建立帳號失敗：$m" 'Error'; exit 2
    }

    # ---- try it: signed in as the new account ----
    $readOk = $false; $otherDenied = $false; $canWrite = $true; $problem = ''
    try {
        $other = [string](Get-Scalar $admin "SELECT TOP 1 name FROM sys.tables WHERE schema_id = SCHEMA_ID('dbo') AND name NOT IN ('$($script:WillMasterReaderTables -join "', '")') AND name LIKE '[A-Za-z]%' AND name NOT LIKE '%[^A-Za-z0-9_]%' ORDER BY name")
        $reader = Open-Sql $server 'willmaster' $login $password
        try {
            foreach ($t in $script:WillMasterReaderTables) { [void](Get-Scalar $reader "SELECT COUNT(*) FROM dbo.[$t]") }
            $readOk = $true
            if ($other) { try { [void](Get-Scalar $reader "SELECT COUNT(*) FROM dbo.[$other]") } catch { $otherDenied = $true } } else { $otherDenied = $true }
            $canWrite = [int](Get-Scalar $reader "SELECT ISNULL(HAS_PERMS_BY_NAME('dbo.image', 'OBJECT', 'UPDATE'), 0) + ISNULL(HAS_PERMS_BY_NAME('dbo.image', 'OBJECT', 'INSERT'), 0) + ISNULL(HAS_PERMS_BY_NAME('dbo.image', 'OBJECT', 'DELETE'), 0) + ISNULL(HAS_PERMS_BY_NAME('willmaster', 'DATABASE', 'CREATE TABLE'), 0)") -gt 0
        } finally { $reader.Close() }
    } catch { $problem = Get-InnerMessage $_ }
    $password = $null

    # For whoever started this from a console: the outcome, nothing secret.
    Write-Output "account=$login action=$(if ($exists) { 'password reset' } else { 'created' }) signin_and_read=$readOk other_table_refused=$otherDenied can_change_data=$canWrite $(if ($problem) { "problem=$problem" })"
    if (-not $readOk) { Show-Note "帳號 $login 已經$(if ($exists) { '重設密碼' } else { '建立' })，但用它登入測試失敗：$problem" 'Warning'; exit 2 }
    $notes = @("唯讀帳號已經$(if ($exists) { '重設密碼' } else { '建立' })，登入測試成功。", '', "帳號：$login", '密碼：你剛才設定的那一組', '',
               '其他電腦：打開「健保附件工具」→「位置設定」→「測試連線」，在跳出的視窗輸入這組帳號密碼（只要輸入一次）。')
    if (-not $otherDenied -or $canWrite) { $notes += @('', "注意：這個帳號的權限比預期的大（$(if (-not $otherDenied) { '讀得到其他資料表' })$(if (-not $otherDenied -and $canWrite) { '、' })$(if ($canWrite) { '可以修改資料' })），可能是資料庫本來就開放給所有帳號。請把這個畫面拍給管理的人。") }
    Show-Note ($notes -join "`n") $(if (-not $otherDenied -or $canWrite) { 'Warning' } else { 'Information' })
} finally { $admin.Close() }
