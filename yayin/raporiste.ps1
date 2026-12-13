# Rapor isteme ekranı — masaüstündeki "Rapor İste" kısayolu açar.
# Gün ya da ay seçilir, düğmeye basılır; ajan en geç 5 dakika içinde raporu e-postayla gönderir.
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$VERI = if ($env:UGURLU_KOK) { Join-Path $env:UGURLU_KOK 'veri' } else { Join-Path (Split-Path -Parent $PSCommandPath) 'veri' }
$ISTEK = Join-Path $VERI 'istek'
$tr = [Globalization.CultureInfo]::GetCultureInfo('tr-TR')

function Iste($tur, $deger, $yazi) {
    try {
        New-Item -ItemType Directory -Force $ISTEK | Out-Null
        "$tur|$deger|$env:USERNAME" | Out-File (Join-Path $ISTEK ((Get-Date -Format 'yyyyMMddHHmmss') + '-' + $tur + '.txt')) -Encoding utf8
        [Windows.Forms.MessageBox]::Show("$yazi istendi.`n`nEn geç 5 dakika içinde e-postanıza gelir.", 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
    } catch { [Windows.Forms.MessageBox]::Show('İstenemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
}

$f = New-Object Windows.Forms.Form
$f.Text = 'Rapor İste'; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false
$f.ClientSize = New-Object Drawing.Size(380, 210); $f.Font = New-Object Drawing.Font('Segoe UI', 11); $f.BackColor = 'White'; $f.TopMost = $true

$ust = New-Object Windows.Forms.Label; $ust.Text = '  Rapor iste'; $ust.Dock = 'Top'; $ust.Height = 40
$ust.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $ust.ForeColor = 'White'; $ust.TextAlign = 'MiddleLeft'
$ust.Font = New-Object Drawing.Font('Segoe UI', 13, [Drawing.FontStyle]::Bold); $f.Controls.Add($ust)

$l = New-Object Windows.Forms.Label; $l.Text = 'GÜN / AY'; $l.Location = New-Object Drawing.Point(16, 63); $l.AutoSize = $true; $f.Controls.Add($l)
$tarih = New-Object Windows.Forms.DateTimePicker; $tarih.Format = 'Short'; $tarih.Location = New-Object Drawing.Point(200, 60); $tarih.Width = 160
$tarih.MaxDate = (Get-Date).Date; $tarih.Value = $(if ((Get-Date).Hour -lt 6) { (Get-Date).AddDays(-1).Date } else { (Get-Date).Date }); $f.Controls.Add($tarih)

function Dugme($yazi, $x) {
    $b = New-Object Windows.Forms.Button; $b.Text = $yazi; $b.Location = New-Object Drawing.Point($x, 110); $b.Size = New-Object Drawing.Size(165, 44)
    $b.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $b.ForeColor = 'White'; $b.FlatStyle = 'Flat'; $f.Controls.Add($b); return $b
}
$gun = Dugme 'Günlük rapor' 16
$ay = Dugme 'Aylık rapor' 199
$not = New-Object Windows.Forms.Label; $not.Text = 'Aylık rapor seçilen günün ayını gönderir.'; $not.Location = New-Object Drawing.Point(16, 172); $not.AutoSize = $true
$not.ForeColor = [Drawing.Color]::Gray; $not.Font = New-Object Drawing.Font('Segoe UI', 9); $f.Controls.Add($not)

$gun.Add_Click({ Iste 'gun' $tarih.Value.ToString('yyyy-MM-dd') ($tarih.Value.ToString('dd.MM.yyyy') + ' günlük raporu') })
$ay.Add_Click({ Iste 'ay' $tarih.Value.ToString('yyyy-MM') ($tarih.Value.ToString('MMMM yyyy', $tr) + ' aylık raporu') })
[void]$f.ShowDialog()
