# rec_stage.ps1 -- a plain backdrop behind the windows while record_video.ps1
# records the screen, so nothing else on this PC's desktop ends up in the video.
# Covers the screen above the taskbar; closed by record_video.ps1 when done.
param([int]$X = 0, [int]$Y = 0, [int]$W = 1920, [int]$H = 1032)
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$f = New-Object Windows.Forms.Form
$f.FormBorderStyle = 'None'; $f.StartPosition = 'Manual'; $f.ShowInTaskbar = $false
$f.Bounds = New-Object Drawing.Rectangle($X, $Y, $W, $H)
$f.BackColor = [Drawing.Color]::FromArgb(231, 241, 250)
$f.Text = 'rec_stage'
$f.Add_Paint({
    param($s, $e)
    $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.Rectangle(0, 0, $W, $H)), [Drawing.Color]::FromArgb(236, 244, 251), [Drawing.Color]::FromArgb(220, 233, 245), 60)
    $g.FillRectangle($b, 0, 0, $W, $H)
    $g.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(70, 255, 255, 255))), 1480, 640, 640, 640)
    $g.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(60, 255, 255, 255))), -200, -160, 520, 520)
    $g.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(40, 43, 123, 185))), 1500, -120, 300, 300)
    $font = New-Object Drawing.Font('Microsoft JhengHei UI', 15, [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
    $g.DrawString('示範畫面：病患姓名、病歷號都是假的', $font, (New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(120, 100, 116, 139))), 64, ($H - 40))
})
[Windows.Forms.Application]::Run($f)
