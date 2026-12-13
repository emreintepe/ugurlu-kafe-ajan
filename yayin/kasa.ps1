# Kasa ekranları:
#   kasa.ps1 sayim     → "Kasa Sayımı" (vardiya devri / gün sonu nakit sayımı)  → veri\sayim.csv
#   kasa.ps1 masraf    → "Kasadan Para Çıkışı" (masraf, avans, patron aldı…)    → veri\masraf.csv
#   kasa.ps1 hatirlat  → Z girilmediyse kasiyere hatırlatma penceresi (her 15 dk, oturumdaki kullanıcı olarak)
# Gün sınırı sabah 06:00: gece 00:00–05:59 arası girişler önceki güne yazılır.
param([string]$Mod = 'sayim')
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$KOK = if ($env:UGURLU_KOK) { $env:UGURLU_KOK } else { Split-Path -Parent $PSCommandPath }
$VERI = Join-Path $KOK 'veri'
$tr = [Globalization.CultureInfo]::GetCultureInfo('tr-TR')
$inv = [Globalization.CultureInfo]::InvariantCulture
$MAVI = [Drawing.Color]::FromArgb(30, 115, 190)

function Sayi($s) {
    $s = ($s -replace '[^\d,\.]', '').Trim()
    if (-not $s) { return $null }
    if ($s -match ',') { $s = $s.Replace('.', '').Replace(',', '.') }
    elseif ($s -match '\.\d{3}$') { $s = $s.Replace('.', '') }
    $d = 0; if ([decimal]::TryParse($s, [Globalization.NumberStyles]::Number, $inv, [ref]$d)) { return $d }
    return $null
}
function TL($d) { $d.ToString('N2', $tr) + ' ₺' }
function IsGunu { $n = Get-Date; if ($n.Hour -lt 6) { $n.AddDays(-1).ToString('yyyy-MM-dd') } else { $n.ToString('yyyy-MM-dd') } }
function Ayar { try { Get-Content (Join-Path $KOK 'ayar.json') -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $null } }
function Oku($ad) { $p = Join-Path $VERI $ad; if (Test-Path $p) { @(Import-Csv $p -Encoding UTF8) } else { @() } }
function Yaz($ad, $kayit) { New-Item -ItemType Directory -Force $VERI | Out-Null; $kayit | Export-Csv (Join-Path $VERI $ad) -Append -NoTypeInformation -Encoding UTF8 }

function Form($baslik, $yukseklik) {
    $f = New-Object Windows.Forms.Form
    $f.Text = $baslik; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.ClientSize = New-Object Drawing.Size(380, $yukseklik); $f.Font = New-Object Drawing.Font('Segoe UI', 11); $f.BackColor = 'White'; $f.TopMost = $true
    $u = New-Object Windows.Forms.Label; $u.Text = '  ' + $baslik; $u.Dock = 'Top'; $u.Height = 40; $u.BackColor = $MAVI; $u.ForeColor = 'White'; $u.TextAlign = 'MiddleLeft'
    $u.Font = New-Object Drawing.Font('Segoe UI', 13, [Drawing.FontStyle]::Bold); $f.Controls.Add($u)
    return $f
}
function Etiket($f, $metin, $y) { $l = New-Object Windows.Forms.Label; $l.Text = $metin; $l.Location = New-Object Drawing.Point(16, ($y + 3)); $l.AutoSize = $true; $f.Controls.Add($l) }
function Kutu($f, $y, $sag = $true) { $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(170, $y); $t.Width = 190; if ($sag) { $t.TextAlign = 'Right' }; $f.Controls.Add($t); $t }
function Secim($f, $y, $liste, $serbest = $true) {
    $c = New-Object Windows.Forms.ComboBox; $c.Location = New-Object Drawing.Point(170, $y); $c.Width = 190
    $c.DropDownStyle = $(if ($serbest) { 'DropDown' } else { 'DropDownList' }); [void]$c.Items.AddRange([object[]]@($liste)); $f.Controls.Add($c); $c
}
function Dugme($f, $metin, $y) {
    $b = New-Object Windows.Forms.Button; $b.Text = $metin; $b.Location = New-Object Drawing.Point(170, $y); $b.Size = New-Object Drawing.Size(190, 40)
    $b.BackColor = $MAVI; $b.ForeColor = 'White'; $b.FlatStyle = 'Flat'; $f.Controls.Add($b); $f.AcceptButton = $b; $b
}
function Uyar($m) { [Windows.Forms.MessageBox]::Show($m, 'Eksik', 'OK', 'Warning') | Out-Null }
function Kisiler { @(Oku 'sayim.csv') + @(Oku 'masraf.csv') | ForEach-Object { $_.kasiyer } | Where-Object { $_ } | Sort-Object -Unique }

switch ($Mod) {
'sayim' {
    $f = Form 'Kasa Sayımı' 330
    Etiket $f 'Sayım türü' 56; $tur = Secim $f 52 @('Vardiya devri', 'Gün sonu') $false; $tur.SelectedIndex = $(if ((Get-Date).Hour -lt 6 -or (Get-Date).Hour -ge 22) { 1 } else { 0 })
    Etiket $f 'Sayan kasiyer' 96; $kim = Secim $f 92 (Kisiler)
    Etiket $f 'Kasadaki nakit' 136; $nakit = Kutu $f 132
    Etiket $f 'Not' 176; $not = Kutu $f 172 $false
    $bilgi = New-Object Windows.Forms.Label; $bilgi.Location = New-Object Drawing.Point(16, 212); $bilgi.Size = New-Object Drawing.Size(350, 40); $bilgi.ForeColor = 'Gray'
    $bilgi.Text = 'Çekmecedeki bütün nakdi sayın (bozuk para dahil).'; $f.Controls.Add($bilgi)
    $b = Dugme $f 'Kaydet' 266
    $b.Add_Click({
        $n = Sayi $nakit.Text
        if (-not $kim.Text.Trim() -or $null -eq $n) { Uyar 'Kasiyer adı ve kasadaki nakit dolu olmalı.'; return }
        if ([Windows.Forms.MessageBox]::Show(($tur.Text + "`nKasiyer: " + $kim.Text.Trim() + "`nNakit: " + (TL $n) + "`n`nKaydedilsin mi?"), 'Onay', 'YesNo', 'Question') -ne 'Yes') { return }
        try {
            Yaz 'sayim.csv' ([pscustomobject]@{ zaman = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); gun = (IsGunu); tur = $tur.Text; kasiyer = $kim.Text.Trim()
                nakit = $n.ToString($inv); not_ = $not.Text.Trim(); kullanici = $env:USERNAME })
            [Windows.Forms.MessageBox]::Show('Kaydedildi.', 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
        } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
    })
    [void]$f.ShowDialog()
}
'masraf' {
    $f = Form 'Kasadan Para Çıkışı' 330
    Etiket $f 'Ne için' 56; $tur = Secim $f 52 @('Tüp / su', 'Temizlik', 'Market / içecek alımı', 'Fatura', 'Personel avansı', 'Patron aldı', 'Bankaya yatırıldı', 'Diğer') $false
    Etiket $f 'Tutar' 96; $tutar = Kutu $f 92
    Etiket $f 'Açıklama' 136; $acik = Kutu $f 132 $false
    Etiket $f 'Kasiyer' 176; $kim = Secim $f 172 (Kisiler)
    $bilgi = New-Object Windows.Forms.Label; $bilgi.Location = New-Object Drawing.Point(16, 212); $bilgi.Size = New-Object Drawing.Size(350, 40); $bilgi.ForeColor = 'Gray'
    $bilgi.Text = 'Kasadan çıkan HER parayı buraya yazın; yazılmayan para kasa açığı görünür.'; $f.Controls.Add($bilgi)
    $b = Dugme $f 'Kaydet' 266
    $b.Add_Click({
        $t = Sayi $tutar.Text
        if (-not $tur.Text -or $null -eq $t -or $t -le 0 -or -not $kim.Text.Trim()) { Uyar 'Ne için, tutar ve kasiyer dolu olmalı.'; return }
        if ($tur.Text -in 'Diğer', 'Personel avansı' -and -not $acik.Text.Trim()) { Uyar ('"' + $tur.Text + '" için açıklama yazın (kime / ne için).'); return }
        if ([Windows.Forms.MessageBox]::Show(($tur.Text + ': ' + (TL $t) + "`n" + $acik.Text + "`n`nKaydedilsin mi?"), 'Onay', 'YesNo', 'Question') -ne 'Yes') { return }
        try {
            Yaz 'masraf.csv' ([pscustomobject]@{ zaman = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); gun = (IsGunu); tur = $tur.Text; tutar = $t.ToString($inv)
                aciklama = $acik.Text.Trim(); kasiyer = $kim.Text.Trim(); kullanici = $env:USERNAME })
            [Windows.Forms.MessageBox]::Show('Kaydedildi.', 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
        } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
    })
    [void]$f.ShowDialog()
}
'hatirlat' {
    # yalnız hatırlatma saatinden sabah 06:00'ya kadar; o iş günü için Z yoksa
    $a = Ayar; $saat = if ($a -and $a.z_hatirlatma) { [string]$a.z_hatirlatma } else { '23:30' }
    $n = Get-Date; $esik = [datetime]::ParseExact($n.ToString('yyyy-MM-dd') + ' ' + $saat, 'yyyy-MM-dd HH:mm', $null)
    if (-not ($n -ge $esik -or $n.Hour -lt 6)) { return }
    $gun = IsGunu
    if (@(Oku 'z.csv' | Where-Object { $_.tarih -eq $gun }).Count) { return }
    $m = New-Object Threading.Mutex($false, 'Global\UgurluKafeHatirlat'); if (-not $m.WaitOne(0)) { return }
    try {
        $f = Form 'Z raporu girilmedi' 190
        $l = New-Object Windows.Forms.Label; $l.Location = New-Object Drawing.Point(16, 56); $l.Size = New-Object Drawing.Size(350, 60)
        $l.Text = "Bugünün yazar kasa Z raporu henüz girilmedi.`nKapanışta Z fişini alıp rakamları girin."; $f.Controls.Add($l)
        $b = Dugme $f 'Şimdi gir' 128
        $b.Add_Click({ Start-Process wscript.exe -ArgumentList ('"' + (Join-Path $KOK 'gizli.vbs') + '" "' + (Join-Path $KOK 'zform.ps1') + '"'); $f.Close() })
        $s = New-Object Windows.Forms.Button; $s.Text = 'Sonra'; $s.Location = New-Object Drawing.Point(16, 128); $s.Size = New-Object Drawing.Size(140, 40); $s.FlatStyle = 'Flat'; $f.Controls.Add($s); $f.CancelButton = $s
        $s.Add_Click({ $f.Close() })
        [void]$f.ShowDialog()
    } finally { $m.ReleaseMutex() }
}
}
