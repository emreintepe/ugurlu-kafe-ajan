# Z raporu giriş ekranı — masaüstündeki "Z Raporu Gir" kısayolu açar.
# Kutuların adı Z fişindeki satırların adıyla aynıdır.
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$VERI = if ($env:UGURLU_KOK) { Join-Path $env:UGURLU_KOK 'veri' } else { Join-Path (Split-Path -Parent $PSCommandPath) 'veri' }
$CSV = Join-Path $VERI 'z.csv'
$tr = [Globalization.CultureInfo]::GetCultureInfo('tr-TR')

function Sayi($s) {          # "3.330,00" / "3330" / "3330.5" → decimal ya da $null
    $s = ($s -replace '[^\d,\.]', '').Trim()
    if (-not $s) { return $null }
    if ($s -match ',') { $s = $s.Replace('.', '').Replace(',', '.') }
    elseif ($s -match '\.\d{3}$') { $s = $s.Replace('.', '') }
    $d = 0; if ([decimal]::TryParse($s, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $d }
    return $null
}
function TL($d) { if ($null -eq $d) { '—' } else { $d.ToString('N2', $tr) + ' ₺' } }

$f = New-Object Windows.Forms.Form
$f.Text = 'Z Raporu Gir'; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false
$f.ClientSize = New-Object Drawing.Size(380, 430); $f.Font = New-Object Drawing.Font('Segoe UI', 11); $f.BackColor = 'White'; $f.TopMost = $true

$ust = New-Object Windows.Forms.Label; $ust.Text = '  Yazar kasa Z raporu'; $ust.Dock = 'Top'; $ust.Height = 40
$ust.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $ust.ForeColor = 'White'; $ust.TextAlign = 'MiddleLeft'
$ust.Font = New-Object Drawing.Font('Segoe UI', 13, [Drawing.FontStyle]::Bold); $f.Controls.Add($ust)

$y = 52
function Alan($etiket, $ipucu) {
    $l = New-Object Windows.Forms.Label; $l.Text = $etiket; $l.Location = New-Object Drawing.Point(16, ($script:y + 3)); $l.AutoSize = $true; $f.Controls.Add($l)
    $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(200, $script:y); $t.Width = 160; $t.TextAlign = 'Right'; $f.Controls.Add($t)
    if ($ipucu) { $tt = New-Object Windows.Forms.ToolTip; $tt.SetToolTip($t, $ipucu) }
    $script:y += 38; return $t
}
$lt = New-Object Windows.Forms.Label; $lt.Text = 'TARİH'; $lt.Location = New-Object Drawing.Point(16, ($y + 3)); $lt.AutoSize = $true; $f.Controls.Add($lt)
$tarih = New-Object Windows.Forms.DateTimePicker; $tarih.Format = 'Short'; $tarih.Location = New-Object Drawing.Point(200, $y); $tarih.Width = 160
if ((Get-Date).Hour -lt 6) { $tarih.Value = (Get-Date).AddDays(-1) }; $f.Controls.Add($tarih); $y += 38

$inet = Alan 'İNTERNET' 'İNTERNET satırının altındaki tutar'
$gida = Alan 'GIDA' 'GIDA satırının altındaki tutar'
$kart = Alan 'K.KARTI (yoksa boş)' 'K.KARTI satırının altındaki tutar'
$zno = Alan 'Z NO (varsa)' 'Fişin en altındaki Z NO'
$fis = Alan 'FİŞ ADETİ (varsa)' ''

$ozet = New-Object Windows.Forms.Label; $ozet.Location = New-Object Drawing.Point(16, ($y + 4)); $ozet.Size = New-Object Drawing.Size(350, 60)
$ozet.Font = New-Object Drawing.Font('Segoe UI', 11, [Drawing.FontStyle]::Bold); $f.Controls.Add($ozet); $y += 70
function Hesapla {
    $i = Sayi $inet.Text; $g = Sayi $gida.Text; $k = Sayi $kart.Text
    if ($null -ne $i -and $null -ne $g) {
        $top = $i + $g; $nak = if ($null -ne $k) { $top - $k } else { $null }
        $ozet.Text = "NET SATIŞ: " + (TL $top) + "`nNakit: " + (TL $nak) + "    ← fişteki NET SATIŞ ile aynı mı?"
        $ozet.ForeColor = [Drawing.Color]::FromArgb(30, 115, 190)
    } else { $ozet.Text = '' }
}
foreach ($t in $inet, $gida, $kart) { $t.Add_TextChanged({ Hesapla }) }

$kaydet = New-Object Windows.Forms.Button; $kaydet.Text = 'Kaydet'; $kaydet.Location = New-Object Drawing.Point(200, $y); $kaydet.Size = New-Object Drawing.Size(160, 40)
$kaydet.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $kaydet.ForeColor = 'White'; $kaydet.FlatStyle = 'Flat'; $f.Controls.Add($kaydet)
# Enter: sonraki kutu; son kutuda kaydet
$sira = @($inet, $gida, $kart, $zno, $fis)
for ($i = 0; $i -lt $sira.Count; $i++) { $sira[$i].Tag = $i; $sira[$i].Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; if ($s.Tag -eq $sira.Count - 1) { $kaydet.PerformClick() } else { $sira[$s.Tag + 1].Focus() } } }) }
$f.Add_Shown({ $inet.Focus() })

$kaydet.Add_Click({
    $i = Sayi $inet.Text; $g = Sayi $gida.Text; $k = Sayi $kart.Text; if ($null -eq $k -and -not $kart.Text.Trim()) { $k = [decimal]0 }; $n = ($fis.Text -replace '\D', '')
    if ($null -eq $i -or $null -eq $g -or $null -eq $k) {
        [Windows.Forms.MessageBox]::Show('İNTERNET ve GIDA tutarlarını yazın.', 'Eksik', 'OK', 'Warning') | Out-Null; return
    }
    $top = $i + $g; $gun = $tarih.Value.ToString('yyyy-MM-dd')
    if ($k -gt $top) { [Windows.Forms.MessageBox]::Show('K.KARTI, toplamdan büyük olamaz. Rakamları kontrol edin.', 'Hata', 'OK', 'Warning') | Out-Null; return }
    $onceki = if (Test-Path $CSV) { @(Import-Csv $CSV -Encoding UTF8 | Where-Object { $_.tarih -eq $gun }) } else { @() }
    $soru = "Tarih: " + $tarih.Value.ToString('dd.MM.yyyy') + "`nNET SATIŞ: " + (TL $top) + "`nKart: " + (TL $k) + "`nNakit: " + (TL ($top - $k))
    if ($onceki.Count) { $soru = "Bu gün için Z daha önce girilmiş. Yeni giriş DÜZELTME olarak kaydedilecek ve rapora yazılacak.`n`n" + $soru }
    if ($onceki.Count -and [Windows.Forms.MessageBox]::Show($soru + "`n`nKaydedilsin mi?", 'Onay', 'YesNo', 'Question') -ne 'Yes') { return }
    $kayit = [pscustomobject]@{
        kayit_zamani = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); tarih = $gun; z_no = $zno.Text.Trim()
        internet = $i.ToString([Globalization.CultureInfo]::InvariantCulture); gida = $g.ToString([Globalization.CultureInfo]::InvariantCulture)
        toplam = $top.ToString([Globalization.CultureInfo]::InvariantCulture); kart = $k.ToString([Globalization.CultureInfo]::InvariantCulture)
        nakit = ($top - $k).ToString([Globalization.CultureInfo]::InvariantCulture); fis_adedi = $n; kullanici = $env:USERNAME; pc = $env:COMPUTERNAME
    }
    try {
        New-Item -ItemType Directory -Force $VERI | Out-Null
        $kayit | Export-Csv $CSV -Append -NoTypeInformation -Encoding UTF8
        [Windows.Forms.MessageBox]::Show(('Kaydedildi.' + "`n`nNET SATIŞ: " + (TL $top) + "`nKart: " + (TL $k) + "`nNakit: " + (TL ($top - $k))), 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
    } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
})
[void]$f.ShowDialog()
