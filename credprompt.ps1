# credprompt.ps1
# A small GUI popup (Windows Forms) that asks for a username/password and
# saves it to Windows Credential Manager under the given target name.
# Used automatically by other scripts the first time they run on a new
# computer and find no stored credential yet -- no terminal needed.
#
# Dot-source this alongside credmgr.ps1. Requires -STA (see Show-CredentialPromptDialog).

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Shows the prompt and, on OK, saves the credential via Save-WindowsCredential
# (from credmgr.ps1, must already be dot-sourced). Returns $true if saved,
# $false if the user cancelled.
function Show-CredentialPromptDialog {
    param(
        [string]$Target,
        [string]$Title = "輸入資料庫帳號密碼",
        [string]$Message = "請輸入帳號密碼，儲存後下次不用再輸入。",
        [string]$DefaultUsername = ""
    )

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(380, 230)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.TopMost = $true

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Message
    $lbl.Location = New-Object System.Drawing.Point(15, 15)
    $lbl.Size = New-Object System.Drawing.Size(340, 40)
    $form.Controls.Add($lbl)

    $lblUser = New-Object System.Windows.Forms.Label
    $lblUser.Text = "帳號："
    $lblUser.Location = New-Object System.Drawing.Point(15, 65)
    $lblUser.Size = New-Object System.Drawing.Size(60, 23)
    $form.Controls.Add($lblUser)

    $txtUser = New-Object System.Windows.Forms.TextBox
    $txtUser.Location = New-Object System.Drawing.Point(85, 62)
    $txtUser.Size = New-Object System.Drawing.Size(260, 23)
    $txtUser.Text = $DefaultUsername
    $form.Controls.Add($txtUser)

    $lblPwd = New-Object System.Windows.Forms.Label
    $lblPwd.Text = "密碼："
    $lblPwd.Location = New-Object System.Drawing.Point(15, 100)
    $lblPwd.Size = New-Object System.Drawing.Size(60, 23)
    $form.Controls.Add($lblPwd)

    $txtPwd = New-Object System.Windows.Forms.TextBox
    $txtPwd.Location = New-Object System.Drawing.Point(85, 97)
    $txtPwd.Size = New-Object System.Drawing.Size(260, 23)
    $txtPwd.UseSystemPasswordChar = $true
    $form.Controls.Add($txtPwd)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "儲存並繼續"
    $btnOk.Location = New-Object System.Drawing.Point(170, 145)
    $btnOk.Size = New-Object System.Drawing.Size(90, 28)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "取消"
    $btnCancel.Location = New-Object System.Drawing.Point(270, 145)
    $btnCancel.Size = New-Object System.Drawing.Size(75, 28)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.Controls.Add($btnCancel)

    $form.AcceptButton = $btnOk
    $form.CancelButton = $btnCancel

    $result = $form.ShowDialog()
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) {
        return $false
    }
    if ([string]::IsNullOrWhiteSpace($txtUser.Text) -or $txtPwd.Text.Length -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("帳號密碼不能空白。", "錯誤", "OK", "Error") | Out-Null
        return $false
    }

    $secure = ConvertTo-SecureString -String $txtPwd.Text -AsPlainText -Force
    Save-WindowsCredential -Target $Target -Username $txtUser.Text -Password $secure

    # best-effort: clear the plaintext from the textbox/variable
    $txtPwd.Text = ""

    [System.Windows.Forms.MessageBox]::Show("已儲存，之後不用再輸入。", "完成", "OK", "Information") | Out-Null
    return $true
}

# Convenience: ensures a credential exists for $Target, prompting (and saving)
# via the popup if it's missing. Returns the credential hashtable (Username/Password)
# ready to use, or $null if the user cancelled.
function Get-OrPromptWindowsCredential {
    param([string]$Target, [string]$DefaultUsername = "")
    try {
        return Get-WindowsCredential -Target $Target
    } catch {
        if (-not (Show-CredentialPromptDialog -Target $Target -DefaultUsername $DefaultUsername)) {
            return $null
        }
        return Get-WindowsCredential -Target $Target
    }
}
