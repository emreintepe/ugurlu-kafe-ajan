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
$f.ClientSize = New-Object Drawing.Size(380, 288); $f.Font = New-Object Drawing.Font('Segoe UI', 11); $f.BackColor = 'White'; $f.TopMost = $true

$ust = New-Object Windows.Forms.Label; $ust.Text = '  Yazar kasa Z raporu'; $ust.Dock = 'Top'; $ust.Height = 40
$ust.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $ust.ForeColor = 'White'; $ust.TextAlign = 'MiddleLeft'
$ust.Font = New-Object Drawing.Font('Segoe UI', 13, [Drawing.FontStyle]::Bold); $f.Controls.Add($ust)

$y = 52
function Alan($etiket, $ipucu) {
    $l = New-Object Windows.Forms.Label; $l.Text = $etiket; $l.Location = New-Object Drawing.Point(16, ($y + 3)); $l.AutoSize = $true; $f.Controls.Add($l)
    $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(200, $y); $t.Width = 160; $t.TextAlign = 'Right'; $f.Controls.Add($t)
    if ($ipucu) { $tt = New-Object Windows.Forms.ToolTip; $tt.SetToolTip($t, $ipucu) }
    return $t
}
$lt = New-Object Windows.Forms.Label; $lt.Text = 'TARİH'; $lt.Location = New-Object Drawing.Point(16, ($y + 3)); $lt.AutoSize = $true; $f.Controls.Add($lt)
$tarih = New-Object Windows.Forms.DateTimePicker; $tarih.Format = 'Short'; $tarih.Location = New-Object Drawing.Point(200, $y); $tarih.Width = 160
if ((Get-Date).Hour -lt 6) { $tarih.Value = (Get-Date).AddDays(-1) }; $f.Controls.Add($tarih); $y += 38

$kart = Alan 'KREDİ KARTI (yoksa 0)' 'GÜNSONU RAPORU: GENEL TOPLAM − NAKİT İŞLEMLER. Z fişindeki K.KARTI satırını yazmayın.'; $y += 38
$zno = Alan 'Z NO (varsa)' 'Fişin en altındaki Z NO'; $y += 38
$lk = New-Object Windows.Forms.Label; $lk.Text = 'KASİYER'; $lk.Location = New-Object Drawing.Point(16, ($y + 3)); $lk.AutoSize = $true; $f.Controls.Add($lk)
$kim = New-Object Windows.Forms.ComboBox; $kim.Location = New-Object Drawing.Point(200, $y); $kim.Width = 160; $kim.DropDownStyle = 'DropDown'
$kisiler = @(foreach ($ad in 'z.csv', 'sayim.csv', 'masraf.csv') { $p = Join-Path $VERI $ad; if (Test-Path $p) { Import-Csv $p -Encoding UTF8 | ForEach-Object { if ($_.PSObject.Properties['kasiyer']) { $_.kasiyer } } } }) | Where-Object { $_ } | Sort-Object -Unique
if (@($kisiler).Count) { [void]$kim.Items.AddRange([object[]]@($kisiler)) }
$f.Controls.Add($kim); $y += 38
$y += 10

$kaydet = New-Object Windows.Forms.Button; $kaydet.Text = 'Kaydet'; $kaydet.Location = New-Object Drawing.Point(200, $y); $kaydet.Size = New-Object Drawing.Size(160, 40)
$kaydet.BackColor = [Drawing.Color]::FromArgb(30, 115, 190); $kaydet.ForeColor = 'White'; $kaydet.FlatStyle = 'Flat'; $f.Controls.Add($kaydet)
# Enter: sonraki kutu; son kutuda kaydet
$sira = @($kart, $zno, $kim)
for ($i = 0; $i -lt $sira.Count; $i++) { $sira[$i].Tag = $i; $sira[$i].Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; if ($s.Tag -eq $sira.Count - 1) { $kaydet.PerformClick() } else { $sira[$s.Tag + 1].Focus() } } }) }
$f.Add_Shown({ $kart.Focus() })

$kaydet.Add_Click({
    $k = Sayi $kart.Text
    if ($null -eq $k) { [Windows.Forms.MessageBox]::Show('KREDİ KARTI tutarını yazın. Kart yoksa 0 yazın.', 'Eksik', 'OK', 'Warning') | Out-Null; $kart.Focus(); return }
    if (-not $kim.Text.Trim()) { [Windows.Forms.MessageBox]::Show('KASİYER adını seçin ya da yazın.', 'Eksik', 'OK', 'Warning') | Out-Null; $kim.Focus(); return }
    $gun = $tarih.Value.ToString('yyyy-MM-dd')
    $onceki = if (Test-Path $CSV) { @(Import-Csv $CSV -Encoding UTF8 | Where-Object { $_.tarih -eq $gun }) } else { @() }
    if ($onceki.Count) {
        $soru = "Bu gün için Z daha önce girilmiş. Yeni giriş DÜZELTME olarak kaydedilecek ve rapora yazılacak.`n`nTarih: " + $tarih.Value.ToString('dd.MM.yyyy') + "`nKredi kartı: " + (TL $k) + "`n`nKaydedilsin mi?"
        if ([Windows.Forms.MessageBox]::Show($soru, 'Onay', 'YesNo', 'Question') -ne 'Yes') { return }
    }
    $kayit = [pscustomobject]@{
        kayit_zamani = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); tarih = $gun; z_no = $zno.Text.Trim()
        internet = ''; gida = ''; toplam = ''; kart = $k.ToString([Globalization.CultureInfo]::InvariantCulture)
        nakit = ''; fis_adedi = ''; kasiyer = $kim.Text.Trim(); kullanici = $env:USERNAME; pc = $env:COMPUTERNAME
    }
    try {
        New-Item -ItemType Directory -Force $VERI | Out-Null
        if (Test-Path $CSV) {
            $eskiler = @(Import-Csv $CSV -Encoding UTF8)
            if ($eskiler.Count -and -not $eskiler[0].PSObject.Properties['kasiyer']) {
                $eskiler | Select-Object kayit_zamani, tarih, z_no, internet, gida, toplam, kart, nakit, fis_adedi, @{n = 'kasiyer'; e = { '' } }, kullanici, pc | Export-Csv $CSV -NoTypeInformation -Encoding UTF8
            }
        }
        $kayit | Export-Csv $CSV -Append -NoTypeInformation -Encoding UTF8
        try { $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null; "gun|$gun|z" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-z.txt')) -Encoding utf8 } catch { }   # günlük rapor hemen gitsin
        [Windows.Forms.MessageBox]::Show(('Kaydedildi.' + "`n`nKredi kartı: " + (TL $k) + "`n`nKasa sayımı da girildiyse günlük rapor 5 dakika içinde e-postayla gider."), 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
    } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
})
[void]$f.ShowDialog()
