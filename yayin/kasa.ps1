# Kasa ekranları:
#   kasa.ps1 sayim     → "Kasa Sayımı" (tek kutu: kasadaki nakit; günün son sayımı = gün sonu)  → veri\sayim.csv
#   kasa.ps1 masraf    → "Kasadan Para Çıkışı" (masraf, avans, patron aldı…)    → veri\masraf.csv
#   kasa.ps1 hatirlat  → Z girilmediyse kasiyere hatırlatma penceresi (her 15 dk, oturumdaki kullanıcı olarak)
# Gün 00:00'da döner (kafe 03-04'te kapanır). Para çıkışı saatine göre o güne yazılır.
# Kasa sayımı 00:00–02:00 arasında yapılırsa önceki günün gün sonu sayılır; Z 00:00–06:00 arasında girilirse önceki güne.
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
function Takvim { (Get-Date).ToString('yyyy-MM-dd') }
function SayimGunu { $n = Get-Date; if ($n.Hour -lt 2) { $n.AddDays(-1).ToString('yyyy-MM-dd') } else { $n.ToString('yyyy-MM-dd') } }
function ZGunu { $n = Get-Date; if ($n.Hour -lt 6) { $n.AddDays(-1).ToString('yyyy-MM-dd') } else { $n.ToString('yyyy-MM-dd') } }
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
    $c.DropDownStyle = $(if ($serbest) { 'DropDown' } else { 'DropDownList' }); $l = @($liste | Where-Object { $_ }); if ($l.Count) { [void]$c.Items.AddRange([object[]]$l) }; $f.Controls.Add($c); $c
}
function Dugme($f, $metin, $y) {
    $b = New-Object Windows.Forms.Button; $b.Text = $metin; $b.Location = New-Object Drawing.Point(170, $y); $b.Size = New-Object Drawing.Size(190, 40)
    $b.BackColor = $MAVI; $b.ForeColor = 'White'; $b.FlatStyle = 'Flat'; $f.Controls.Add($b); $b
}
function Uyar($m) { [Windows.Forms.MessageBox]::Show($m, 'Eksik', 'OK', 'Warning') | Out-Null }
if (Test-Path (Join-Path $PSScriptRoot 'kisiler.ps1')) { . (Join-Path $PSScriptRoot 'kisiler.ps1') }
function Kisiler { @(Oku 'sayim.csv') + @(Oku 'masraf.csv') + @(Oku 'z.csv') | ForEach-Object { $_.kasiyer } | Where-Object { $_ } | Sort-Object -Unique }

function Son-Kisi { $l = @(@(Oku 'sayim.csv') + @(Oku 'masraf.csv') | Where-Object { $_.kasiyer } | Sort-Object zaman); if ($l.Count) { $l[-1].kasiyer } else { '' } }
function Enter-Sirasi($f, $kutular, $dugme) {   # Enter: sonraki kutu, sonuncuda kaydet
    for ($i = 0; $i -lt $kutular.Count; $i++) {
        $kutular[$i].Tag = $i
        $kutular[$i].Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; if ($s.Tag -eq $kutular.Count - 1) { $dugme.PerformClick() } else { $kutular[$s.Tag + 1].Focus() } } }.GetNewClosure())
    }
    $f.AcceptButton = $null; $ilk = $kutular[0]; $f.Add_Shown({ $ilk.Focus() }.GetNewClosure())
}
function Gun-Sonu($gun, $zIste, $sayIste) {   # gece 00:00'dan sonra: kasiyer + POS kartı + kasa sayımı girilmeden KAPANMAZ (Emre 2026-12-17)
    $gunYazi = ([datetime]::ParseExact($gun, 'yyyy-MM-dd', $null)).ToString('dd.MM.yyyy dddd', $tr)
    $f = New-Object Windows.Forms.Form
    $f.Text = 'GÜN SONU'; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'; $f.ControlBox = $false; $f.TopMost = $true; $f.ShowInTaskbar = $true
    $f.Font = New-Object Drawing.Font('Segoe UI', 12); $f.BackColor = 'White'
    $u = New-Object Windows.Forms.Label; $u.Text = '  GÜN SONU · ' + $gunYazi; $u.Dock = 'Top'; $u.Height = 48; $u.BackColor = $MAVI; $u.ForeColor = 'White'; $u.TextAlign = 'MiddleLeft'
    $u.Font = New-Object Drawing.Font('Segoe UI', 15, [Drawing.FontStyle]::Bold); $f.Controls.Add($u)
    $script:gy = 60
    function Baslik($metin) { $l = New-Object Windows.Forms.Label; $l.Text = $metin; $l.Location = New-Object Drawing.Point(16, $script:gy); $l.AutoSize = $true; $l.Font = New-Object Drawing.Font('Segoe UI', 12, [Drawing.FontStyle]::Bold); $f.Controls.Add($l); $script:gy += 30 }
    function Not_($metin) { $l = New-Object Windows.Forms.Label; $l.Text = $metin; $l.Location = New-Object Drawing.Point(34, $script:gy); $l.Size = New-Object Drawing.Size(420, 40); $l.ForeColor = 'DimGray'; $l.Font = New-Object Drawing.Font('Segoe UI', 10); $f.Controls.Add($l); $script:gy += 40 }
    function Para { $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(34, $script:gy); $t.Width = 220; $t.TextAlign = 'Right'; $t.Font = New-Object Drawing.Font('Segoe UI', 16, [Drawing.FontStyle]::Bold); $f.Controls.Add($t); $script:gy += 48; $t }
    $no = 1
    $sira = @()
    Baslik ("$no. Adınızı seçin"); $no++
    $kim = New-Object Windows.Forms.ComboBox; $kim.Location = New-Object Drawing.Point(34, $script:gy); $kim.Width = 260; $kim.Font = New-Object Drawing.Font('Segoe UI', 13); $f.Controls.Add($kim); Kisi-Kutusu $kim $VERI; $script:gy += 50
    $sira += $kim
    $kart = $null; $zno = $null; $nakit = $null
    if ($zIste) {
        Baslik ("$no. POS gün sonu: KREDİ KARTI toplamı"); $no++
        Not_ 'POS cihazından gün sonu raporu alın. GENEL TOPLAM − NAKİT İŞLEMLER. Kart yoksa 0.'
        $kart = Para; $sira += $kart
        $l = New-Object Windows.Forms.Label; $l.Text = 'Z NO (varsa):'; $l.Location = New-Object Drawing.Point(34, ($script:gy + 4)); $l.AutoSize = $true; $l.Font = New-Object Drawing.Font('Segoe UI', 10); $f.Controls.Add($l)
        $zno = New-Object Windows.Forms.TextBox; $zno.Location = New-Object Drawing.Point(140, $script:gy); $zno.Width = 114; $f.Controls.Add($zno); $script:gy += 44; $sira += $zno
    }
    if ($sayIste) {
        Baslik ("$no. Çekmecedeki BÜTÜN parayı sayın, yazın"); $no++
        Not_ 'Bozuklukla birlikte, kasadaki nakdin tamamı.'
        $nakit = Para; $sira += $nakit
    }
    $b = New-Object Windows.Forms.Button; $b.Text = 'KAYDET'; $b.Location = New-Object Drawing.Point(34, ($script:gy + 6)); $b.Size = New-Object Drawing.Size(420, 50)
    $b.BackColor = $MAVI; $b.ForeColor = 'White'; $b.FlatStyle = 'Flat'; $b.Font = New-Object Drawing.Font('Segoe UI', 14, [Drawing.FontStyle]::Bold); $f.Controls.Add($b)
    $alt = New-Object Windows.Forms.Label; $alt.Text = 'Bu pencere doldurulmadan kapanmaz.'; $alt.Location = New-Object Drawing.Point(34, ($script:gy + 62)); $alt.AutoSize = $true; $alt.ForeColor = 'DimGray'; $alt.Font = New-Object Drawing.Font('Segoe UI', 9); $f.Controls.Add($alt)
    $f.ClientSize = New-Object Drawing.Size(480, ($script:gy + 90))
    Enter-Sirasi $f $sira $b
    $script:gsTamam = $false
    $f.Add_FormClosing({ param($s, $e) if (-not $script:gsTamam -and $e.CloseReason -eq 'UserClosing') { $e.Cancel = $true; Uyar 'Gün sonu bitmeden bu pencere kapanmaz. Kutuları doldurup KAYDET''e basın.' } })
    $b.Add_Click({
        if (-not $kim.Text.Trim() -or $kim.Text -eq $global:YENI_KISI) { Uyar 'Önce ADINIZI listeden seçin (1. adım).'; $kim.Focus(); $kim.DroppedDown = $true; return }
        $k = $null; $n = $null
        if ($kart) { $k = Sayi $kart.Text; if ($null -eq $k) { Uyar 'KREDİ KARTI toplamını yazın. Kart yoksa 0 yazın.'; $kart.Focus(); return } }
        if ($nakit) {
            $n = Sayi $nakit.Text; if ($null -eq $n) { Uyar 'Kasadaki nakdi sayıp yazın.'; $nakit.Focus(); return }
            if ($n -eq 0 -and [Windows.Forms.MessageBox]::Show('Kasada hiç para yok mu? (0 yazdınız)', 'Emin misiniz?', 'YesNo', 'Question') -ne 'Yes') { $nakit.Focus(); return }
        }
        $ozet = 'Kasiyer: ' + $kim.Text.Trim()
        if ($kart) { $ozet += "`nKredi kartı: " + (TL $k) }
        if ($nakit) { $ozet += "`nKasadaki nakit: " + (TL $n) }
        if ([Windows.Forms.MessageBox]::Show(($ozet + "`n`nRakamlar doğru mu?"), 'Kontrol', 'YesNo', 'Question') -ne 'Yes') { return }
        try {
            $simdi = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            if ($kart) {
                Yaz 'z.csv' ([pscustomobject][ordered]@{ kayit_zamani = $simdi; tarih = $gun; z_no = $zno.Text.Trim(); internet = ''; gida = ''; toplam = ''; kart = $k.ToString($inv)
                    nakit = ''; fis_adedi = ''; kasiyer = $kim.Text.Trim(); kullanici = $env:USERNAME; pc = $env:COMPUTERNAME })
            }
            if ($nakit) {
                Yaz 'sayim.csv' ([pscustomobject][ordered]@{ zaman = $simdi; gun = $gun; tur = 'Sayım'; kasiyer = $kim.Text.Trim(); nakit = $n.ToString($inv); not_ = 'gün sonu'; kullanici = $env:USERNAME })
            }
            try { $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null; "gun|$gun|z" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-gunsonu.txt')) -Encoding utf8 } catch { }
            $script:gsTamam = $true
            [Windows.Forms.MessageBox]::Show('Kaydedildi. Teşekkürler, iyi geceler.', 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
        } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
    })
    [void]$f.ShowDialog()
}
switch ($Mod) {
'sayim' {
    $f = Form 'Kasa Sayımı' 250
    Etiket $f 'Kasadaki nakit' 60; $nakit = Kutu $f 56; $nakit.Font = New-Object Drawing.Font('Segoe UI', 14, [Drawing.FontStyle]::Bold)
    Etiket $f 'Sayan' 110; $kim = Secim $f 106 @(); Kisi-Kutusu $kim $VERI
    $bilgi = New-Object Windows.Forms.Label; $bilgi.Location = New-Object Drawing.Point(16, 144); $bilgi.Size = New-Object Drawing.Size(350, 40); $bilgi.ForeColor = 'Gray'
    $bilgi.Text = 'Çekmecedeki bütün parayı sayın. Gece Z''den sonra ve vardiya devrinde.'; $f.Controls.Add($bilgi)
    $b = Dugme $f 'Kaydet' 192
    Enter-Sirasi $f @($nakit, $kim) $b
    $b.Add_Click({
        $n = Sayi $nakit.Text
        if ($null -eq $n) { Uyar 'Kasadaki nakdi yazın.'; $nakit.Focus(); return }
        if (-not $kim.Text.Trim()) { Uyar 'Adınızı listeden seçin.'; $kim.Focus(); return }
        try {
            Yaz 'sayim.csv' ([pscustomobject]@{ zaman = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); gun = (SayimGunu); tur = 'Sayım'; kasiyer = $kim.Text.Trim()
                nakit = $n.ToString($inv); not_ = ''; kullanici = $env:USERNAME })
            try { $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null; ("gun|" + (SayimGunu) + "|sayim") | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-sayim.txt')) -Encoding utf8 } catch { }   # Z de girildiyse günlük rapor gitsin
            $ek = if ((Get-Date).Hour -lt 2) { "`n(dünün gün sonu sayımı)" } else { '' }
            [Windows.Forms.MessageBox]::Show(('Kaydedildi: ' + (TL $n) + $ek), 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
        } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
    })
    [void]$f.ShowDialog()
}
'masraf' {
    $f = Form 'Kasadan Para Çıkışı' 420
    $tl = New-Object Windows.Forms.Label; $tl.Text = 'Ne için?'; $tl.Location = New-Object Drawing.Point(16, 50); $tl.AutoSize = $true; $f.Controls.Add($tl)
    $script:secilen = $null; $dugmeler = @()
    $turler = @('Tüp / su', 'Temizlik', 'Market / içecek', 'Fatura', 'Personel avansı', 'Patron aldı', 'Bankaya yatırıldı', 'Diğer')
    for ($i = 0; $i -lt $turler.Count; $i++) {
        $d = New-Object Windows.Forms.Button; $d.Text = $turler[$i]; $d.Size = New-Object Drawing.Size(170, 38)
        $d.Location = New-Object Drawing.Point((16 + ($i % 2) * 178), (76 + [math]::Floor($i / 2) * 44)); $d.FlatStyle = 'Flat'; $d.BackColor = [Drawing.Color]::FromArgb(238, 243, 249)
        $d.Add_Click({ param($s) foreach ($x in $dugmeler) { $x.BackColor = [Drawing.Color]::FromArgb(238, 243, 249); $x.ForeColor = 'Black' }; $s.BackColor = $MAVI; $s.ForeColor = 'White'; $script:secilen = $s.Text; $tutar.Focus() })
        $f.Controls.Add($d); $dugmeler += $d
    }
    Etiket $f 'Tutar' 262; $tutar = Kutu $f 258; $tutar.Font = New-Object Drawing.Font('Segoe UI', 14, [Drawing.FontStyle]::Bold)
    Etiket $f 'Not (isteğe bağlı)' 306; $acik = Kutu $f 302 $false
    Etiket $f 'Kasiyer' 344; $kim = Secim $f 340 @(); Kisi-Kutusu $kim $VERI
    $b = Dugme $f 'Kaydet' 374; $b.Height = 36
    Enter-Sirasi $f @($tutar, $acik, $kim) $b
    $b.Add_Click({
        $t = Sayi $tutar.Text
        if (-not $script:secilen) { Uyar 'Ne için olduğunu seçin (üstteki düğmeler).'; return }
        if ($null -eq $t -or $t -le 0) { Uyar 'Tutarı yazın.'; $tutar.Focus(); return }
        if (-not $kim.Text.Trim()) { Uyar 'Adınızı listeden seçin.'; $kim.Focus(); return }
        try {
            Yaz 'masraf.csv' ([pscustomobject]@{ zaman = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); gun = (Takvim); tur = $script:secilen; tutar = $t.ToString($inv)
                aciklama = $acik.Text.Trim(); kasiyer = $kim.Text.Trim(); kullanici = $env:USERNAME })
            [Windows.Forms.MessageBox]::Show(('Kaydedildi: ' + $script:secilen + ' ' + (TL $t)), 'Tamam', 'OK', 'Information') | Out-Null; $f.Close()
        } catch { [Windows.Forms.MessageBox]::Show('Kaydedilemedi: ' + $_.Exception.Message, 'Hata', 'OK', 'Error') | Out-Null }
    })
    [void]$f.ShowDialog()
}'hatirlat' {
    # önce: ajanın bıraktığı soru (veri\soru.txt: kimlik, kime, soru satırları…, son iki satır seçenek) — cevaplanana kadar her 15 dk sorulur
    $sp = Join-Path $VERI 'soru.txt'
    if (Test-Path $sp) {
        $sl = @(Get-Content $sp -Encoding UTF8 | Where-Object { $_.Trim() })
        $sm = New-Object Threading.Mutex($false, 'Global\UgurluKafeSoru')
        if ($sl.Count -ge 5 -and $sm.WaitOne(0)) {
            try {
                $f = Form ('Soru: ' + $sl[1]) 330
                $l = New-Object Windows.Forms.Label; $l.Location = New-Object Drawing.Point(16, 52); $l.Size = New-Object Drawing.Size(350, 110)
                $l.Text = ($sl[1] + ' için:`n' + ($sl[2..($sl.Count - 3)] -join "`n")).Replace('`n', "`n"); $f.Controls.Add($l)
                $sec = $null
                $b1 = New-Object Windows.Forms.Button; $b1.Text = $sl[-2]; $b1.Location = New-Object Drawing.Point(16, 166); $b1.Size = New-Object Drawing.Size(344, 48); $f.Controls.Add($b1)
                $b2 = New-Object Windows.Forms.Button; $b2.Text = $sl[-1]; $b2.Location = New-Object Drawing.Point(16, 220); $b2.Size = New-Object Drawing.Size(344, 48); $f.Controls.Add($b2)
                $b3 = New-Object Windows.Forms.Button; $b3.Text = 'Ben ' + $sl[1] + ' değilim / sonra'; $b3.Location = New-Object Drawing.Point(16, 278); $b3.Size = New-Object Drawing.Size(344, 40); $b3.FlatStyle = 'Flat'; $f.Controls.Add($b3)
                $b1.Add_Click({ $script:sec = $sl[-2]; $f.Close() }); $b2.Add_Click({ $script:sec = $sl[-1]; $f.Close() }); $b3.Add_Click({ $f.Close() })
                $script:sec = $null; [void]$f.ShowDialog()
                if ($script:sec) {
                    $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null
                    ('cevap|' + $sl[0] + '|' + $script:sec + '|' + (Get-Date -Format 'yyyy-MM-dd HH:mm') + '|' + $env:USERNAME) | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-cevap.txt')) -Encoding utf8
                    Remove-Item $sp -Force
                    [Windows.Forms.MessageBox]::Show('Teşekkürler, cevabınız iletildi.', 'Tamam', 'OK', 'Information') | Out-Null
                }
            } finally { $sm.ReleaseMutex() }
        }
    }
    # yalnız hatırlatma saatinden sabah 06:00'ya kadar; o iş günü için Z yoksa
    # kafe gece yarısından sonra kapanır: varsayılan 00:00. Eski paketlerdeki 23:30 / 00:30 / 00:05 ayarı 00:00 sayılır.
    $a = Ayar; $saat = if ($a -and $a.z_hatirlatma) { [string]$a.z_hatirlatma } else { '00:00' }
    if ($saat -in '23:30', '00:30', '00:05') { $saat = '00:00' }
    $esik = [TimeSpan]::ParseExact($saat, 'hh\:mm', $null); $s = (Get-Date).TimeOfDay
    $icinde = if ($esik.Hours -lt 6) { $s -ge $esik -and $s.Hours -lt 6 } else { $s -ge $esik -or $s.Hours -lt 6 }
    if (-not $icinde) { return }
    $gun = ZGunu
    $zVar = @(Oku 'z.csv' | Where-Object { $_.tarih -eq $gun }).Count -gt 0
    $geceYarisi = ([datetime]::ParseExact($gun, 'yyyy-MM-dd', $null)).AddDays(1).ToString('yyyy-MM-dd HH:mm:ss')
    $sayimVar = @(Oku 'sayim.csv' | Where-Object { $_.gun -eq $gun -and $_.zaman -ge $geceYarisi }).Count -gt 0   # gece 00:00'dan sonraki sayım = gün sonu
    if ($zVar -and $sayimVar) { return }
    $m = New-Object Threading.Mutex($false, 'Global\UgurluKafeHatirlat'); if (-not $m.WaitOne(0)) { return }
    try { Gun-Sonu $gun (-not $zVar) (-not $sayimVar) } finally { $m.ReleaseMutex() }
}
'gunsonu' {   # elle açmak için (deneme)
    $gun = ZGunu; Gun-Sonu $gun $true $true
}
}
