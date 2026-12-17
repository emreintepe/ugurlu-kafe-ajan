# Uğurlu Kafe ajanı — ana betik. PowerShell 5 (Windows 10/11'de hazır), ek program gerekmez.
#   ajan.ps1 saatlik   → PanCafe veri kopyası + güncelleme + zamanı gelen raporlar (Görev Zamanlayıcı her saat)
#   ajan.ps1 kesif     → PanCafe keşfi, teknik alıcıya e-posta
#   ajan.ps1 rapor [YYYY-AA-GG]  → o günün raporunu hemen gönder (deneme)
#   ajan.ps1 ay [YYYY-AA]        → aylık raporu hemen gönder
#   ajan.ps1 sifre     → e-posta uygulama şifresini (yeniden) kaydet
# Hiçbir zaman PanCafe'ye yazmaz; veri dosyalarını yalnız okur ve kopyalar.
param([string]$Islem = 'saatlik', [string]$Arg = '')

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
# Kök = bu betiğin klasörü (Deep Freeze'li bilgisayarda donmayan sürücüde durur)
$KOK = if ($env:UGURLU_KOK) { $env:UGURLU_KOK } else { Split-Path -Parent $PSCommandPath }
$VERI = Join-Path $KOK 'veri'
$SURUM_DOSYA = Join-Path $KOK 'surum.txt'
$GUNLUK = Join-Path $VERI 'ajan.log'
# Güncellemeler yalnız bu açık anahtarla imzalıysa kurulur (özel anahtar Emre'nin bilgisayarında).
$ACIK_ANAHTAR = '<RSAKeyValue><Modulus>pNfdC3t56uVSJcAVt9iE5USJNwXJfTwS0Cw1hjZU/Gbs2GzPkve0e+x4cV2vkHYw3QINJVbbJM48MHM4dHPL54jbtf6C2pBhzeJlAimI0odK9Q91TEZ7DHTZrVHzgj8sK84+d8clumfGAV5jnWmth8z4yxf7CUG+HpYtYVngPubGhOAe5HHN7eB148JlXXPS/n9QTs+XU5Ly3P15ZlvVXatytAmk+8cQ3OS5xfoIhqFyj3i03JJmhn3bxfZECQpg43O9Zgmsq7w49Ycs1o5fHI4zYnawZsOahVHJEHnG/ZYwAxjwh/P+DaDcpfqqphWF+mdjS223tEYynGlGGfNSnZA7wU3QJfVo64F0VUDAYalSJzUu1rDwRS6We9R1KNMQBmBpcPRdnVgs9eW7EDevbdxZptlbg7z5Tlqvu/Y9Zpnt66Ih7C3AsfhFRGH64LA22kpESbRTMqoF5HyHMdDaFTqT3mIkKPwzqYpzkKPzKt+9UB7UxglBHzgQVRf3QB7N</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>'

New-Item -ItemType Directory -Force $VERI | Out-Null
function Log($m) { try { ("{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $m) | Out-File $GUNLUK -Append -Encoding utf8 } catch {} }
function Ayar { Get-Content (Join-Path $KOK 'ayar.json') -Raw -Encoding UTF8 | ConvertFrom-Json }
function Surum { if (Test-Path $SURUM_DOSYA) { [int](Get-Content $SURUM_DOSYA -Raw).Trim() } else { 0 } }
function Durum($ad, $deger) {       # küçük durum bayrakları (son rapor günü vb.)
    $p = Join-Path $VERI ("durum-" + $ad + ".txt")
    if ($PSBoundParameters.ContainsKey('deger')) { $deger | Out-File $p -Encoding utf8 } elseif (Test-Path $p) { (Get-Content $p -Raw).Trim() } else { '' }
}

# ---------- e-posta ----------
Add-Type -AssemblyName System.Security
function Sifre-Kaydet($duz) {
    $b = [Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($duz), $null, 'LocalMachine')
    [IO.File]::WriteAllBytes((Join-Path $KOK 'sifre.bin'), $b)
}
function Sifre-Oku {
    $b = [IO.File]::ReadAllBytes((Join-Path $KOK 'sifre.bin'))
    [Text.Encoding]::UTF8.GetString([Security.Cryptography.ProtectedData]::Unprotect($b, $null, 'LocalMachine'))
}
function Eposta($alicilar, $konu, $html, $ekler = @()) {
    $a = Ayar
    $kimlik = New-Object Management.Automation.PSCredential($a.smtp.kullanici, (ConvertTo-SecureString (Sifre-Oku) -AsPlainText -Force))
    $p = @{ From = $a.smtp.kullanici; To = @($alicilar); Subject = $konu; Body = $html; BodyAsHtml = $true
            SmtpServer = $a.smtp.sunucu; Port = [int]$a.smtp.port; UseSsl = $true; Credential = $kimlik; Encoding = [Text.Encoding]::UTF8 }
    if (@($ekler).Count) { $p.Attachments = @($ekler) }
    Send-MailMessage @p
    Log ("e-posta gitti: " + $konu)
}

# ---------- tutar biçimi ----------
function TL($x) {
    if ($null -eq $x -or ($x -is [string] -and $x.Trim() -eq '')) { return '—' }
    $t = ([decimal]$x).ToString('N2', [Globalization.CultureInfo]::GetCultureInfo('tr-TR'))
    if ($t.EndsWith(',00')) { $t = $t.Substring(0, $t.Length - 3) }
    return $t + ' ₺'
}

# ---------- Z raporu kayıtları (Z ekranı yazar) ----------
function Z-Kayitlari {
    $p = Join-Path $VERI 'z.csv'
    if (Test-Path $p) { @(Import-Csv $p -Encoding UTF8) } else { @() }
}
function Z-Gun($tarih) {      # o günün son girişi + kaç kez düzeltildiği
    $l = @(Z-Kayitlari | Where-Object { $_.tarih -eq $tarih })
    if (-not $l.Count) { return $null }
    $son = $l[-1]; $son | Add-Member -NotePropertyName duzeltme -NotePropertyValue ($l.Count - 1) -Force
    $son | Add-Member -NotePropertyName ilk -NotePropertyValue $(if ($l.Count -gt 1) { $l[0] } else { $null }) -Force   # düzeltmede ilk girilen değer
    return $son
}

# ---------- kasa sayımı + para çıkışı (kasa.ps1 yazar; gün 00:00'da döner, gün sonu sayımı 00:00–02:00) ----------
function Csv-Oku($ad) { $p = Join-Path $VERI $ad; if (Test-Path $p) { @(Import-Csv $p -Encoding UTF8) } else { @() } }
function Kasa-Gun($tarih) {
    $ms = @(Csv-Oku 'masraf.csv' | Where-Object { $_.gun -eq $tarih })
    $sy = @(Csv-Oku 'sayim.csv' | Where-Object { $_.gun -eq $tarih })
    $son = $sy | Sort-Object zaman | Select-Object -Last 1      # günün son sayımı = gün sonu
    $a = Ayar; $dv = if ($a.PSObject.Properties['kasa_devir'] -and $a.kasa_devir) { [decimal]$a.kasa_devir } else { 0 }
    # devir = önceki günün gün sonu sayımı (2026-12-14'ten itibaren; Emre 2026-12-15)
    if ($tarih -ge '2026-12-14') { $dun = ([datetime]$tarih).AddDays(-1).ToString('yyyy-MM-dd'); $os = @(Csv-Oku 'sayim.csv' | Where-Object { $_.gun -eq $dun }) | Sort-Object zaman | Select-Object -Last 1; if ($os) { $dv = [decimal]$os.nakit } }
    $top = 0; foreach ($m in $ms) { $top += [decimal]$m.tutar }
    [pscustomobject]@{ masraf = $ms; sayim = $sy; son = $son; msTop = $top; devir = $dv }
}

function Sayimsiz-Gun($bas) {
    $var = @(Csv-Oku 'sayim.csv' | ForEach-Object { $_.gun }); $n = 0
    for ($g = $bas; $g -lt $bas.AddMonths(1) -and $g -lt (Get-Date).Date; $g = $g.AddDays(1)) { if ($var -notcontains $g.ToString('yyyy-MM-dd')) { $n++ } }
    $n
}
function Ay-Masraf($ay) {
    $ms = @(Csv-Oku 'masraf.csv' | Where-Object { $_.gun -like "$ay-*" })
    if (-not $ms.Count) { return '<p>Kasadan para çıkışı kaydı yok.</p>' }
    $h = "<p><b>Kasadan çıkan para</b></p><table cellpadding=3>"; $top = 0
    foreach ($g in ($ms | Group-Object tur | Sort-Object { ($_.Group | Measure-Object { [decimal]$_.tutar } -Sum).Sum } -Descending)) {
        $t = 0; foreach ($m in $g.Group) { $t += [decimal]$m.tutar }; $top += $t
        $h += "<tr><td>" + [Net.WebUtility]::HtmlEncode($g.Name) + " (" + $g.Count + ")</td><td align=right>" + (TL $t) + "</td></tr>"
    }
    $h + "<tr style='font-weight:bold'><td>Toplam</td><td align=right>" + (TL $top) + "</td></tr></table>"
}

# ---------- PanCafe (okuyucu pancafe.ps1'de; keşiften sonra güncellemeyle gelir) ----------
. (Join-Path $KOK 'pancafe.ps1')

function PanCafe-Klasor {
    $a = Ayar
    if ($a.pancafe_klasor -and (Test-Path $a.pancafe_klasor)) { return (Get-Item $a.pancafe_klasor).FullName.TrimEnd('\') }
    $s = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^pncserver' -and $_.Path } | Select-Object -First 1
    if ($s) { $p = Split-Path $s.Path -Parent; if ((Durum 'pancafe-klasor') -ne $p) { Durum 'pancafe-klasor' $p }; return $p }
    $son = Durum 'pancafe-klasor'; if ($son -and (Test-Path $son)) { return $son }
    $kokler = @('C:\Program Files (x86)', 'C:\Program Files') + @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue | Where-Object { $_.Root -match '^[A-Z]:\\$' } | ForEach-Object { $_.Root })
    foreach ($k in $kokler) {
        $d = Get-ChildItem $k -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'Pan' } |
             ForEach-Object { Get-ChildItem $_.FullName -Recurse -Filter 'pncserver*.exe' -ErrorAction SilentlyContinue } | Select-Object -First 1
        if ($d) { return $d.DirectoryName }
    }
    return $null
}

# ---------- saatlik veri kopyası (silinen kayıtların kanıtı) ----------
$ATLA = '\.(exe|dll|ocx|chm|ico|png|jpe?g|gif|bmp|wav|mp3|ttf|manifest|cab|msi|zip|lnk|log)$'
# PanCafe'nin kendi Backups (şifreli zip, ~500 MB), Sounds, Updates, Tools klasörleri alınmaz: veri Data\ altında (USDB.DAT, Firebird)
# ---------- kilitli dosya okuma: PanCafe USDB.DAT'ı kilitli tutar → D:'nin geçici VSS anlık kopyasından kopyala ----------
# Asıl dosyaya ve PanCafe'ye dokunulmaz. Anlık kopya çalışma sonunda silinir (VSS-Birak).
$script:VSS = $null; $script:Kopyalar = @{}
function VSS-Al($kok) {
    if ($script:VSS) { return $script:VSS }
    $r = ([wmiclass]'root\cimv2:Win32_ShadowCopy').Create($kok, 'ClientAccessible')
    if ($r.ReturnValue -ne 0) { throw ("anlık kopya alınamadı (VSS kodu " + $r.ReturnValue + ")") }
    $script:VSS = Get-WmiObject Win32_ShadowCopy | Where-Object { $_.ID -eq $r.ShadowID } | Select-Object -First 1
    if (-not $script:VSS) { throw 'anlık kopya bulunamadı' }
    Log ("anlık kopya alındı: " + $kok)
    return $script:VSS
}
function VSS-Birak {
    if ($script:VSS) { try { $script:VSS.Delete(); Log 'anlık kopya silindi' } catch { Log ("anlık kopya silinemedi: " + $_.Exception.Message) }; $script:VSS = $null }
}
function Kilitli-Kopya($yol) {     # okunabilir kopyanın yolu (bu çalışmada bir kez kopyalanır)
    if ($script:Kopyalar[$yol]) { return $script:Kopyalar[$yol] }
    $g = Join-Path $VERI 'fb\kopya'; New-Item -ItemType Directory -Force $g | Out-Null
    $hedef = Join-Path $g ((Split-Path $yol -Leaf) + '.kopya')
    if (Test-Path $hedef) { try { Remove-Item $hedef -Force } catch { $hedef = Join-Path $g ((Split-Path $yol -Leaf) + '.kopya2'); Remove-Item $hedef -Force -ErrorAction SilentlyContinue } }
    $s = VSS-Al ((Split-Path $yol -Qualifier) + '\')
    $kaynak = $s.DeviceObject + $yol.Substring(2)
    $o = cmd /c copy /y "$kaynak" "$hedef" 2>&1
    if (-not (Test-Path $hedef)) { throw ("anlık kopyadan alınamadı: " + ($o -join ' ')) }
    $script:Kopyalar[$yol] = $hedef
    return $hedef
}
function Dosya-Ac($yol) {           # önce doğrudan, kilitliyse anlık kopyadan
    try { return [IO.File]::Open($yol, 'Open', 'Read', 'ReadWrite,Delete') }
    catch { return [IO.File]::Open((Kilitli-Kopya $yol), 'Open', 'Read', 'ReadWrite') }
}
function Veri-Dosyalari($k) {
    $d = Join-Path $k 'Data'
    @(if (Test-Path $d) { Get-ChildItem $d -Recurse -File -ErrorAction SilentlyContinue }) +
    @(Get-ChildItem $k -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -lt 2MB }) |
        Where-Object { $_ -and $_.FullName -notmatch $ATLA -and $_.FullName -notmatch '\\UgurluKafe\\' }
}
function Yedek-Al {
    $k = PanCafe-Klasor
    if (-not $k) { Log 'PanCafe klasörü bulunamadı, kopya alınmadı'; return }
    $hedef = Join-Path $VERI ('yedek\' + (Get-Date -Format 'yyyyMMdd-HH'))
    $ozetDosya = Join-Path $VERI 'yedek-ozet.csv'
    $onceki = @{}
    if (Test-Path $ozetDosya) { Import-Csv $ozetDosya -Encoding UTF8 | ForEach-Object { $onceki[$_.dosya] = $_ } }
    $sha = [Security.Cryptography.SHA256]::Create(); $yeni = @(); $uyari = @()
    Veri-Dosyalari $k | ForEach-Object {
        $f = $_
        try {
            $fs = Dosya-Ac $f.FullName
            try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms) } finally { $fs.Close() }
            $bayt = $ms.ToArray(); $h = ([BitConverter]::ToString($sha.ComputeHash($bayt))).Replace('-', '')
            $goreli = $f.FullName.Substring($k.Length).TrimStart('\')
            $o = $onceki[$goreli]
            if (-not $o -or $o.sha256 -ne $h) {
                $yol = Join-Path $hedef $goreli; New-Item -ItemType Directory -Force (Split-Path $yol -Parent) | Out-Null
                $gz = New-Object IO.Compression.GZipStream([IO.File]::Create($yol + '.gz'), [IO.Compression.CompressionMode]::Compress)
                try { $gz.Write($bayt, 0, $bayt.Length) } finally { $gz.Close() }
                if ($o -and [int64]$bayt.Length -lt [int64]$o.boyut -and $goreli -notmatch 'messages\.msg$') {
                    $uyari += ("{0} küçüldü: {1:N0} → {2:N0} bayt" -f $goreli, [int64]$o.boyut, $bayt.Length)
                }
            }
            $yeni += [pscustomobject]@{ dosya = $goreli; boyut = $bayt.Length; sha256 = $h; zaman = (Get-Date -Format s) }
        } catch { Log ("kopyalanamadı: " + $f.FullName + " — " + $_.Exception.Message) }
    }
    if ($yeni.Count) { $yeni | Export-Csv $ozetDosya -NoTypeInformation -Encoding UTF8 }
    foreach ($u in $uyari) { ("{0:s};{1}" -f (Get-Date), $u) | Out-File (Join-Path $VERI 'kuculme.txt') -Append -Encoding utf8; Log ("UYARI " + $u) }
    # saklama: son 7 gün saatlik, 45 güne kadar günün son kopyası, daha eskisi silinir
    $klas = @(Get-ChildItem (Join-Path $VERI 'yedek') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{8}-\d{2}$' })
    $sinir7 = (Get-Date).AddDays(-7).ToString('yyyyMMdd'); $sinir45 = (Get-Date).AddDays(-45).ToString('yyyyMMdd')
    $klas | Group-Object { $_.Name.Substring(0, 8) } | ForEach-Object {
        if ($_.Name -lt $sinir45) { $_.Group | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
        elseif ($_.Name -lt $sinir7) { $_.Group | Sort-Object Name | Select-Object -SkipLast 1 | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# ---------- bilgisayar sağlığı ----------
# 5 dakikada bir "nabız": PanCafe çalışıyor mu, internet var mı → veri\saglik.csv (zaman;pancafe;internet)
function Internet-Var {
    foreach ($h in '1.1.1.1', '8.8.8.8') {
        $c = New-Object Net.Sockets.TcpClient
        try { if ($c.ConnectAsync($h, 443).Wait(3000) -and $c.Connected) { return $true } } catch {} finally { $c.Close() }
    }
    return $false
}
# ---------- PanCafe olay kaydı (Data\messages.msg) ----------
# Dosya ~1000 satırlık döner kayıt: eski satırlar düşer. Nabızda (5 dk) yeni satırlar veri\olay\YYYY-MM.txt'ye eklenir;
# önceki görüntünün kalan kısmı yeni görüntünün başıyla tutmazsa (satır silinmiş / değiştirilmiş) uyarı + iki görüntü saklanır.
function Olay-Satirlari($bayt) {
    $s = [Text.Encoding]::GetEncoding(1254).GetString($bayt)
    $s = [regex]::Replace($s, "\\'([0-9a-fA-F]{2})", { param($m) [Text.Encoding]::GetEncoding(1254).GetString([byte[]]@([Convert]::ToByte($m.Groups[1].Value, 16))) })
    $s = $s -replace '\\par\b', "`n" -replace '\{\\(fonttbl|colortbl)[^}]*\}+', '' -replace '\\[a-z]+-?\d* ?', '' -replace '[{}\x00]', ''
    @($s -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d\d:\d\d:\d\d->' })
}
function Olay-Topla {
    $k = Durum 'pancafe-klasor'; if (-not $k) { return }
    $p = Join-Path $k 'Data\messages.msg'; if (-not (Test-Path $p)) { return }
    try { $fs = [IO.File]::Open($p, 'Open', 'Read', 'ReadWrite,Delete'); try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms) } finally { $fs.Close() } } catch { return }
    $S = Olay-Satirlari $ms.ToArray(); if (-not $S.Count) { return }
    $D = Join-Path $VERI 'olay'; New-Item -ItemType Directory -Force $D | Out-Null
    $onc = Join-Path $D 'son-goruntu.txt'; $simdi = Get-Date
    $P = if (Test-Path $onc) { @(Get-Content $onc -Encoding UTF8) } else { @() }
    $yeni = $S
    if ($P.Count) {
        $sj = ($S -join "`n") + "`n"; $kay = -1
        for ($i = 0; $i -lt $P.Count; $i++) { $parca = (($P[$i..($P.Count - 1)]) -join "`n") + "`n"; if ($sj.StartsWith($parca)) { $kay = $i; break } }
        if ($kay -ge 0) { $yeni = if ($S.Count -gt $P.Count - $kay) { $S[($P.Count - $kay)..($S.Count - 1)] } else { @() } }
        else {
            $ust = @($S | Where-Object { $P -contains $_ }).Count   # ortak satır varsa kayıt dönmekle açıklanamaz → silme / değişiklik şüphesi
            $tag = $simdi.ToString('yyyyMMdd-HHmm'); Copy-Item $onc (Join-Path $D "uyusmaz-$tag-once.txt"); $S | Out-File (Join-Path $D "uyusmaz-$tag-sonra.txt") -Encoding utf8
            $m = if ($ust) { "PanCafe olay kaydı tutmuyor: önceki satırlardan bazıları silinmiş ya da değiştirilmiş ($tag)" } else { "PanCafe olay kaydında boşluk: iki okuma arasında 1000+ satır geçmiş ya da dosya sıfırlanmış ($tag)" }
            ("{0:s};{1}" -f $simdi, $m) | Out-File (Join-Path $D 'uyari.txt') -Append -Encoding utf8; Log ("UYARI " + $m)
            $yeni = @($S | Where-Object { $P -notcontains $_ })
        }
    }
    if ($yeni.Count) {
        $ay = Join-Path $D ($simdi.ToString('yyyy-MM') + '.txt'); $saat = $simdi.ToString('HH:mm:ss')
        $yeni | ForEach-Object { $g = if ($_.Substring(0, 8) -gt $saat) { $simdi.AddDays(-1) } else { $simdi }; $g.ToString('yyyy-MM-dd') + ' ' + $_ } | Out-File $ay -Append -Encoding utf8
    }
    [IO.File]::WriteAllLines($onc, [string[]]$S, (New-Object Text.UTF8Encoding $false))
}
function Nabiz {
    $pc = [bool](Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^pncserver' })
    ("{0:yyyy-MM-dd HH:mm};{1};{2}" -f (Get-Date), [int]$pc, [int](Internet-Var)) | Out-File (Join-Path $VERI 'saglik.csv') -Append -Encoding ascii
}
function Gun-Sonu-Hazir($tarih) {   # Z girildi VE nakit sayıldı mı? Sayım, Z girişine 2 saatten yakın olmalı (gün içindeki ara sayım sayılmaz)
    $z = Z-Gun $tarih; if (-not $z) { return $false }
    $zz = [datetime]::ParseExact($z.kayit_zamani, 'yyyy-MM-dd HH:mm:ss', $null)
    foreach ($s in @(Csv-Oku 'sayim.csv' | Where-Object { $_.gun -eq $tarih })) { if ($s.PSObject.Properties['not_'] -and $s.not_ -eq 'gün sonu') { return $true }; if ([math]::Abs(([datetime]::ParseExact($s.zaman, 'yyyy-MM-dd HH:mm:ss', $null) - $zz).TotalHours) -le 2) { return $true } }
    return $false
}
function Istekleri-Isle {   # "Rapor İste" ekranı ve Z formu veri\istek\ altına dosya bırakır; nabız (5 dk) bunları gönderir
    $d = Join-Path $VERI 'istek'; if (-not (Test-Path $d)) { return }
    $dosyalar = @(Get-ChildItem $d -Filter *.txt | Sort-Object Name); if (-not $dosyalar.Count) { return }
    $script:Kilit = New-Object Threading.Mutex($false, 'Global\UgurluKafeSaatlik'); $al = $false
    try { $al = $script:Kilit.WaitOne(0) } catch [Threading.AbandonedMutexException] { $al = $true }
    if (-not $al) { $script:Kilit = $null; return }   # saatlik çalışıyor: sonraki nabızda
    try {
        $yapilan = @{}
        foreach ($x in $dosyalar) {
            $p = @(((Get-Content $x.FullName -Raw -Encoding UTF8) -replace '^\uFEFF', '').Trim() -split '\|')
            Remove-Item $x.FullName -Force   # önce sil: hata verse de her 5 dakikada tekrar gönderilmesin
            $anahtar = $p[0] + '|' + $p[1]; if ($yapilan[$anahtar]) { continue }; $yapilan[$anahtar] = 1
            try {
                if ($p[0] -eq 'gun' -and $p[1] -match '^\d{4}-\d\d-\d\d$') {
                    $z = ($p.Count -gt 2 -and $p[2] -in 'z', 'sayim')   # kasadan gelen istek: Z + sayım ikisi de girilince gönder
                    if ($z -and -not (Gun-Sonu-Hazir $p[1])) { Log ("istek: " + $p[1] + " için Z ve gün sonu sayımı birlikte yok, rapor beklemede (" + $p[2] + " girildi)"); continue }
                    if ($z) { try { Bulut-Yedek $p[1] } catch { Log ("bulut yedeği: " + $_.Exception.Message) } }
                    Gunluk-Rapor $p[1]
                    if ($z -and $p[1] -gt [string](Durum 'gunluk')) { Durum 'gunluk' $p[1] }   # 09:00 raporu aynı günü tekrar göndermesin
                    Log ("istek: günlük rapor " + $p[1] + $(if ($z) { ' (Z ve sayım girildi)' } else { '' }))
                } elseif ($p[0] -eq 'cevap') {    # kasadaki soru penceresinin cevabı: teknik alıcıya
                    $a1 = Ayar; $tek = if ($a1.teknik_alici) { $a1.teknik_alici } else { @($a1.alicilar)[0] }
                    Eposta @($tek) ($a1.kafe + ' · soruya cevap: ' + $p[1]) ('<p>' + [Net.WebUtility]::HtmlEncode(($p[2..($p.Count - 1)] -join ' | ')) + '</p>'); Log ('cevap: ' + ($p -join ' | '))
                } elseif ($p[0] -eq 'ay' -and $p[1] -match '^\d{4}-\d\d$') { Aylik-Rapor $p[1]; Log ("istek: aylık rapor " + $p[1]) }
            } catch { Log ("istek " + $x.Name + ": " + $_.Exception.Message) }
        }
    } finally { VSS-Birak; try { $script:Kilit.ReleaseMutex() } catch { }; $script:Kilit = $null }
}
function Nabiz-Gorevi {     # yoksa kur (Deep Freeze çözülmüşken kurulur; güncellemeyle gelen kurulumlarda da kendini ekler)
    # schtasks /Query görev yokken stderr'e yazar; ErrorActionPreference=Stop ile bu hata sayılıyordu → Get-ScheduledTask
    if (-not (Get-ScheduledTask -TaskPath '\UgurluKafe\' -TaskName 'Nabiz' -ErrorAction SilentlyContinue)) {
        $k = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$KOK\ajan.ps1`" nabiz"
        schtasks /Create /TN 'UgurluKafe\Nabiz' /SC MINUTE /MO 5 /RU SYSTEM /TR $k /F | Out-Null
        Log 'nabız görevi kuruldu'
    }
}
function Hatirlat-Gorevi {   # Z hatırlatması: oturumdaki kullanıcının masaüstünde açılmalı → Kullanıcılar grubuyla çalışan görev
    if (Get-ScheduledTask -TaskPath '\UgurluKafe\' -TaskName 'Hatirlat' -ErrorAction SilentlyContinue) { return }
    $act = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ("`"$KOK\gizli.vbs`" `"$KOK\kasa.ps1`" hatirlat")
    $trg = New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes 15) -RepetitionDuration (New-TimeSpan -Days 3650)
    $pr = New-ScheduledTaskPrincipal -GroupId 'S-1-5-32-545' -RunLevel Limited
    $st = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 8)
    Register-ScheduledTask -TaskPath '\UgurluKafe\' -TaskName 'Hatirlat' -Action $act -Trigger $trg -Principal $pr -Settings $st -Force | Out-Null
    Log 'hatırlatma görevi kuruldu'
}
function Kisayol($ad, $betik, $arg, $simge) {
    $p = "$env:PUBLIC\Desktop\$ad.lnk"
    $ws = New-Object -ComObject WScript.Shell; $k = $ws.CreateShortcut($p)
    $istenen = "`"$KOK\gizli.vbs`" `"$KOK\$betik`" $arg".Trim()
    if ((Test-Path $p) -and $k.Arguments -eq $istenen) { return }
    $k.TargetPath = "$env:SystemRoot\System32\wscript.exe"; $k.Arguments = $istenen; $k.WorkingDirectory = $KOK
    $k.IconLocation = "$env:SystemRoot\System32\imageres.dll,$simge"; $k.Save()
}
function Ek-Kurulum {       # kurulumda ve her saat: eksik görev / kısayol / başlatıcı varsa tamamla (güncellemeyle gelen özellikler kendini kurar)
    $vbs = Join-Path $KOK 'gizli.vbs'
    if (-not (Test-Path $vbs)) {
        @'
' Uğurlu Kafe: PowerShell betiğini pencere açmadan çalıştırır. Kullanım: gizli.vbs betik.ps1 [arg...]
Set a = WScript.Arguments
c = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File """ & a(0) & """"
For i = 1 To a.Count - 1 : c = c & " " & a(i) : Next
CreateObject("WScript.Shell").Run c, 0, False
'@ | Out-File $vbs -Encoding ascii
    }
    foreach ($is in @(
        { Nabiz-Gorevi }, { Hatirlat-Gorevi },
        { Kisayol 'Z Raporu Gir' 'zform.ps1' '' 76 }, { Kisayol 'Kasa Sayımı' 'kasa.ps1' 'sayim' 15 }, { Kisayol 'Kasadan Para Çıkışı' 'kasa.ps1' 'masraf' 81 }, { Kisayol 'Rapor İste' 'raporiste.ps1' '' 114 })) {
        try { & $is } catch { Log ("ek kurulum: " + $_.Exception.Message) }
    }
}
function Diskler {
    Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object {
        [pscustomobject]@{ ad = $_.DeviceID; bos_gb = [math]::Round($_.FreeSpace / 1GB, 1); oran = [math]::Round(100 * $_.FreeSpace / [math]::Max($_.Size, 1)) }
    }
}
function Sure($dk) { if ($dk -ge 60) { '{0} sa {1} dk' -f [math]::Floor($dk / 60), ($dk % 60) } else { "$dk dk" } }
function Saglik-Gun($tarih) {
    $s = [pscustomobject]@{ olcum = 0; ilk = $null; son = $null; pancafe_kapali = 0; internet_yok = 0; kapanma = @(); acilis = @() }
    $p = Join-Path $VERI 'saglik.csv'
    if (Test-Path $p) {
        $l = @(Get-Content $p | Where-Object { $_ -like "$tarih *" } | Sort-Object)
        $s.olcum = $l.Count
        if ($l.Count) { $s.ilk = $l[0].Substring(11, 5); $s.son = $l[-1].Substring(11, 5) }
        foreach ($x in $l) { $f = $x -split ';'; if ($f[1] -eq '0') { $s.pancafe_kapali += 5 }; if ($f[2] -eq '0') { $s.internet_yok += 5 } }
    }
    try {
        $bas = [datetime]::ParseExact($tarih, 'yyyy-MM-dd', $null)
        Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 41, 6008, 6005; StartTime = $bas; EndTime = $bas.AddDays(1) } -ErrorAction Stop | Sort-Object TimeCreated | ForEach-Object {
            if ($_.Id -eq 6005) { $s.acilis += $_.TimeCreated.ToString('HH:mm') } else { $s.kapanma += $_.TimeCreated.ToString('HH:mm') }
        }
    } catch {}
    $s.kapanma = @($s.kapanma | Select-Object -Unique)
    return $s
}
function Saglik-Html($tarih) {
    $s = Saglik-Gun $tarih; $u = @()
    $h = "<div style='margin:8px 12px 0;font-weight:bold;color:#1e73be'>Bilgisayar</div><table style='margin:2px 12px;border-collapse:collapse'>"
    if ($s.olcum) {
        $h += Satir 'Açık olduğu saatler' ($s.ilk + ' – ' + $s.son)
        $h += Satir 'PanCafe kapalı kaldı' $(if ($s.pancafe_kapali) { Sure $s.pancafe_kapali } else { 'hiç' }) $(if ($s.pancafe_kapali -ge 30) { '#c0392b' } else { '#222' })
        $h += Satir 'İnternet kesintisi' $(if ($s.internet_yok) { Sure $s.internet_yok } else { 'yok' }) $(if ($s.internet_yok -ge 30) { '#c0392b' } else { '#222' })
    } else { $h += Satir 'Ölçüm' 'yok (bilgisayar kapalıydı ya da ajan çalışmadı)' '#c0392b' }
    if ($s.acilis.Count) { $h += Satir 'Açılış' ($s.acilis -join ', ') }
    if ($s.kapanma.Count) { $u += ('Beklenmedik kapanma (elektrik / tuşla kapatma): ' + ($s.kapanma -join ', ')) }
    foreach ($d in Diskler) {
        $kritik = $d.oran -lt 10 -or $d.bos_gb -lt 5
        $h += Satir ("Disk " + $d.ad + " boş") (([decimal]$d.bos_gb).ToString('N1', [Globalization.CultureInfo]::GetCultureInfo('tr-TR')) + " GB (%" + $d.oran + ")") $(if ($kritik) { '#c0392b' } else { '#222' })
        if ($kritik) { $u += ("Disk " + $d.ad + " dolmak üzere.") }
    }
    $by = Durum 'bulut'
    $h += Satir 'Son bulut yedeği' $(if ($by) { $by } else { 'henüz yok' })
    $h += '</table>'
    if ($u.Count) { $h += "<div style='margin:4px 12px;color:#c0392b'>" + (($u | ForEach-Object { '⚠ ' + [Net.WebUtility]::HtmlEncode($_) }) -join '<br>') + '</div>' }
    return $h
}

# ---------- bulut yedeği (günlük; rapor gönderen Gmail'e kendine, zip) ----------
$PARCA = 18MB      # Gmail eki sınırı 25 MB; base64 şişmesi payı
function Bulut-Yedek($tarih) {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $k = PanCafe-Klasor
    if (-not $k) { Log 'bulut yedeği: PanCafe klasörü yok'; return }
    $gecici = Join-Path $VERI 'bulut'; Remove-Item $gecici -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory $gecici | Out-Null
    $zip = Join-Path $gecici ("pancafe-yedek-$tarih.zip")
    $z = [IO.Compression.ZipFile]::Open($zip, 'Create'); $adet = 0
    try {
        Veri-Dosyalari $k | ForEach-Object {
            try {
                $fs = Dosya-Ac $_.FullName
                try { $e = $z.CreateEntry($_.FullName.Substring($k.Length).TrimStart('\'), 'Optimal'); $es = $e.Open(); try { $fs.CopyTo($es) } finally { $es.Close() } } finally { $fs.Close() }
                $adet++
            } catch { Log ("bulut yedeği atlandı: " + $_.FullName) }
        }
        # Z kayıtları da yedeğe
        foreach ($ad in 'z.csv', 'sayim.csv', 'masraf.csv') { $zc = Join-Path $VERI $ad; if (Test-Path $zc) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $zc, ('_ugurlu\' + $ad)) } }
    } finally { $z.Dispose() }
    $boy = (Get-Item $zip).Length
    $parcalar = @()
    if ($boy -le $PARCA) { $parcalar = @($zip) } else {
        $in = [IO.File]::OpenRead($zip); $buf = New-Object byte[] $PARCA; $i = 0
        try { while (($n = $in.Read($buf, 0, $PARCA)) -gt 0) { $i++; $pp = "$zip.{0:000}" -f $i; $o = [IO.File]::Create($pp); $o.Write($buf, 0, $n); $o.Close(); $parcalar += $pp } } finally { $in.Close() }
    }
    $a = Ayar; $j = 0
    foreach ($pp in $parcalar) {
        $j++
        $not = if ($parcalar.Count -gt 1) { "<p>Parçalı yedek. Geri açmak için bütün parçaları indirip komut isteminde: <code>copy /b pancafe-yedek-$tarih.zip.001+pancafe-yedek-$tarih.zip.002 ... pancafe-yedek-$tarih.zip</code></p>" } else { '' }
        Eposta $a.smtp.kullanici ($a.kafe + " · yedek $tarih ($j/" + $parcalar.Count + ")") ("<p style='font-family:Segoe UI'>PanCafe veri yedeği, $adet dosya, " + [math]::Round($boy / 1MB, 1) + " MB.</p>$not") @($pp)
    }
    Remove-Item $gecici -Recurse -Force -ErrorAction SilentlyContinue
    Durum 'bulut' ("$tarih · " + [math]::Round($boy / 1MB, 1) + ' MB')
}

# ---------- kendini güncelleme ----------
function Guncelle {
    $url = (Ayar).guncelleme_url
    if (-not $url) { return }
    $url = $url.TrimEnd('/'); $q = if ($url -like 'http*') { '?t=' + [DateTime]::UtcNow.Ticks } else { '' }
    $wc = New-Object Net.WebClient; $wc.Encoding = [Text.Encoding]::UTF8
    $ham = $wc.DownloadData("$url/guncelleme.json" + $q)
    $imza = [Convert]::FromBase64String(($wc.DownloadString("$url/guncelleme.json.sig" + $q)).Trim())
    $rsa = New-Object Security.Cryptography.RSACryptoServiceProvider; $rsa.FromXmlString($ACIK_ANAHTAR)
    if (-not $rsa.VerifyData($ham, 'SHA256', $imza)) { Log 'GÜNCELLEME REDDEDİLDİ: imza tutmuyor'; return }
    $g = [Text.Encoding]::UTF8.GetString($ham) | ConvertFrom-Json
    if ([int]$g.surum -le (Surum)) { return }
    $sha = [Security.Cryptography.SHA256]::Create(); $gecici = Join-Path $VERI 'guncelleme'
    Remove-Item $gecici -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory $gecici | Out-Null
    foreach ($d in $g.dosyalar) {
        if ($d.ad -notmatch '^[A-Za-z0-9_\-]+\.(ps1|json|cmd)$') { Log ("GÜNCELLEME REDDEDİLDİ: geçersiz dosya adı " + $d.ad); return }
        $b = $wc.DownloadData("$url/" + $d.ad + $q)
        if (([BitConverter]::ToString($sha.ComputeHash($b))).Replace('-', '') -ne $d.sha256.ToUpper()) { Log ("GÜNCELLEME REDDEDİLDİ: özet tutmuyor " + $d.ad); return }
        [IO.File]::WriteAllBytes((Join-Path $gecici $d.ad), $b)
    }
    foreach ($d in $g.dosyalar) {
        if ($d.ad -eq 'ayar.json') { continue }                  # ayar yerinde kalır
        Copy-Item (Join-Path $gecici $d.ad) (Join-Path $KOK $d.ad) -Force
    }
    [string]$g.surum | Out-File $SURUM_DOSYA -Encoding ascii
    Log ("güncellendi: sürüm " + $g.surum)
    return $true
}
# ---------- hızlı bakış (nabız, 5 dakikada bir): yeni sürüm ya da "şimdi çalış" imi varsa saatlik işi hemen başlat ----------
# guncelleme.json imzalıdır; imza tutmazsa hiçbir şey yapılmaz. Dışarıdan komut alınmaz, yalnız saatlik iş erken başlar.
function Yeni-Calisma {
    Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$KOK\ajan.ps1`"", 'saatlik')
}
function Hizli-Bak {
    $url = (Ayar).guncelleme_url; if (-not $url) { return }
    $url = $url.TrimEnd('/'); $q = if ($url -like 'http*') { '?t=' + [DateTime]::UtcNow.Ticks } else { '' }
    $wc = New-Object Net.WebClient
    $ham = $wc.DownloadData("$url/guncelleme.json" + $q)
    $imza = [Convert]::FromBase64String(($wc.DownloadString("$url/guncelleme.json.sig" + $q)).Trim())
    $rsa = New-Object Security.Cryptography.RSACryptoServiceProvider; $rsa.FromXmlString($ACIK_ANAHTAR)
    if (-not $rsa.VerifyData($ham, 'SHA256', $imza)) { return }
    $g = [Text.Encoding]::UTF8.GetString($ham) | ConvertFrom-Json
    $tetik = if ($g.tetik) { [string]$g.tetik } else { '' }
    $yeniTetik = $tetik -and $tetik -ne (Durum 'tetik')
    if ($yeniTetik) { Durum 'tetik' $tetik }
    if ([int]$g.surum -gt (Surum) -or $yeniTetik) { Log ("hızlı bakış: " + $(if ($yeniTetik) { 'şimdi çalış imi' } else { 'yeni sürüm ' + $g.surum }) + " → saatlik iş başlatıldı"); Yeni-Calisma }
}

# ---------- raporlar ----------
$STIL = 'font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222'
function Satir($ad, $deger, $renk = '#222', $kalin = $false) {
    $w = if ($kalin) { 'font-weight:bold;' } else { '' }
    "<tr><td style='padding:3px 16px 3px 0;color:#555'>$ad</td><td style='padding:3px 0;text-align:right;$w color:$renk'>$deger</td></tr>"
}
function Gun-Ozeti($tarih) {
    $z = Z-Gun $tarih
    $pc = $null; try { $pc = PanCafe-Gun $tarih } catch { Log ("PanCafe okunamadı: " + $_.Exception.Message) }
    $sil = @(); try { $sil = @(PanCafe-Silinenler $tarih) } catch { Log ("silme kontrolü: " + $_.Exception.Message) }
    $iade = @(); try { $iade = @(PanCafe-StokIade $tarih) } catch { Log ("stok iadesi: " + $_.Exception.Message) }
    [pscustomobject]@{ tarih = $tarih; z = $z; pc = $pc; silinen = $sil; iade = $iade }
}
function Fark-Metin($f) { if ([math]::Abs($f) -le 1) { '0 ₺ tamam' } elseif ($f -gt 0) { (TL $f) + ' fazla' } else { (TL (-$f)) + ' eksik' } }
function Fark-Renk($f) { if ($f -lt -1) { '#c0392b' } elseif ($f -gt 1) { '#c77700' } else { '#2e9e5b' } }
function Vardiya-Html($tarih, $k, $pc, $z) {   # ara sayımlarla gün vardiyalara bölünür; her vardiyanın açığı / fazlası ayrı
    if (-not $pc -or -not $z -or @($k.sayim).Count -lt 2) { return '' }
    $ss = @($k.sayim | Sort-Object zaman); $gunSonu = ([datetime]$tarih).AddDays(1); $PCT = [decimal]$pc.toplam; $KART = [decimal]$z.kart
    $satir = @(); $onceki = [decimal]0
    foreach ($s in $ss) {
        $t = [datetime]::ParseExact($s.zaman, 'yyyy-MM-dd HH:mm:ss', $null); $sonMu = ($s -eq $ss[-1]) -or $t -ge $gunSonu
        $pi = if ($sonMu) { $PCT } else { PanCafe-Gelir $tarih $s.zaman }; if ($null -eq $pi) { return '' }
        $ki = if ($PCT -gt 0) { [math]::Round($KART * $pi / $PCT, 0) } else { 0 }     # kart payı: gün sonu oranıyla (yaklaşık)
        $mi = [decimal]0; foreach ($m in $k.masraf) { if ($sonMu -or $m.zaman -le $s.zaman) { $mi += [decimal]$m.tutar } }
        $fi = [decimal]$s.nakit + $mi - $k.devir - ($pi - $ki)
        $satir += [pscustomobject]@{ kim = $s.kasiyer; saat = $t.ToString('HH:mm'); sayim = $s.nakit; olmali = ($pi - $ki - $mi + $k.devir); fark = ($fi - $onceki); son = $sonMu }
        $onceki = $fi; if ($sonMu) { break }
    }
    $td = "<td style='padding:2px 10px;text-align:right'>"
    $h = "<div style='margin:8px 12px 0;font-weight:bold;color:#1e73be'>Vardiyalar</div><table style='margin:2px 12px;border-collapse:collapse;font-size:13px'>"
    $h += "<tr style='color:#666'><td style='padding:2px 10px 2px 0'>Sayım</td><td style='padding:2px 10px'>Sayan</td>" + $td + "Sayılan</td>" + $td + "Olmalı</td>" + $td + "Bu vardiyanın farkı</td></tr>"
    foreach ($r in $satir) {
        $renk = Fark-Renk $r.fark
        $h += "<tr><td style='padding:2px 10px 2px 0'>" + $r.saat + $(if ($r.son) { ' (gün sonu)' } else { '' }) + "</td><td style='padding:2px 10px'>" + [Net.WebUtility]::HtmlEncode($r.kim) + "</td>" + $td + (TL $r.sayim) + "</td>" + $td + (TL $r.olmali) + "</td><td style='padding:2px 10px;text-align:right;font-weight:bold;color:$renk'>" + (Fark-Metin $r.fark) + "</td></tr>"
    }
    $h += "</table><div style='margin:2px 12px;color:#555;font-size:12px'>Her satır, o sayıma kadar olan vardiyanın farkıdır. Ara sayımda kredi kartı payı gün sonu oranıyla tahmin edildi, bu yüzden ara rakamlar yaklaşıktır. Vardiyaların toplamı günün kasa farkına eşittir.</div>"
    return $h
}
function Gun-Html($o) {
    $z = $o.z; $pc = $o.pc; $t = [datetime]::ParseExact($o.tarih, 'yyyy-MM-dd', $null)
    $h = "<div style='$STIL'><div style='background:#1e73be;color:#fff;padding:8px 12px;font-size:16px;font-weight:bold'>" +
         (Ayar).kafe + " · " + $t.ToString('dd.MM.yyyy dddd', [Globalization.CultureInfo]::GetCultureInfo('tr-TR')) + "</div><table style='margin:8px 12px;border-collapse:collapse'>"
    if ($pc) {
        $h += Satir 'PanCafe toplam' (TL $pc.toplam) '#222' $true
        $h += Satir '&nbsp;&nbsp;bilgisayar / sipariş' ((TL $pc.bilgisayar) + ' / ' + (TL $pc.siparis))
        if ($null -ne $pc.iskonto) { $h += Satir '&nbsp;&nbsp;indirim' (TL $pc.iskonto) }
    } else { $h += Satir 'PanCafe toplam' 'henüz okunmuyor' '#999' }
    if ($z) {
        $h += Satir 'Z kredi kartı' (TL $z.kart) '#222' $true
        $zk = if ($z.PSObject.Properties['kasiyer']) { $z.kasiyer } else { '' }
        if ($z.z_no -or $zk) { $h += Satir '&nbsp;&nbsp;Z no · giren' ($z.z_no + ' · ' + [Net.WebUtility]::HtmlEncode($zk)) }
    } else { $h += Satir 'Z (kredi kartı)' 'GİRİLMEDİ' '#c0392b' $true }
    if ($pc -and $z) {
        $h += "<tr><td colspan=2><hr style='border:0;border-top:1px solid #ddd'></td></tr>"
        $k0 = Kasa-Gun $o.tarih
        if ($k0.devir) { $h += Satir 'Devir (önceki gün sonu sayımı)' (TL $k0.devir) }
        $h += Satir $(if ($k0.msTop) { 'Kasada nakit olmalı (devir + PanCafe − Z kredi kartı − çıkışlar)' } else { 'Kasada nakit olmalı (PanCafe − Z kredi kartı)' }) (TL ([decimal]$pc.toplam - [decimal]$z.kart - $k0.msTop + $k0.devir)) '#1e73be' $true
    }
    $h += '</table>'
    $uyari = @()
    # --- kasa: sayım + para çıkışı ---
    $k = Kasa-Gun $o.tarih
    if ($k.masraf.Count -or $k.sayim.Count) {
        $h += "<div style='margin:8px 12px 0;font-weight:bold;color:#1e73be'>Kasa</div><table style='margin:2px 12px;border-collapse:collapse'>"
        foreach ($m in $k.masraf) { $h += Satir ('Çıkış · ' + [Net.WebUtility]::HtmlEncode($m.tur + $(if ($m.aciklama) { ' (' + $m.aciklama + ')' } else { '' }))) ((TL $m.tutar) + ' · ' + [Net.WebUtility]::HtmlEncode($m.kasiyer) + ' ' + $m.zaman.Substring(11, 5)) }
        if ($k.masraf.Count) { $h += Satir 'Kasadan çıkan toplam' (TL $k.msTop) '#222' $true }
        foreach ($s in ($k.sayim | Sort-Object zaman)) { $h += Satir $(if ($s -eq $k.son) { 'Sayım (gün sonu)' } else { 'Sayım' }) ((TL $s.nakit) + ' · ' + [Net.WebUtility]::HtmlEncode($s.kasiyer) + ' ' + $s.zaman.Substring(11, 5)) }
        if ($k.son -and $z -and $z.nakit) {
            $fn = [decimal]$k.son.nakit + $k.msTop - $k.devir - [decimal]$z.nakit
            $h += Satir 'Sayıma göre fişsiz nakit' (TL $fn) $(if ($fn -gt 1) { '#c0392b' } else { '#2e9e5b' }) $true
        }
        if ($k.son -and $z -and $pc) {
            $fark = [decimal]$k.son.nakit + $k.msTop - $k.devir - ([decimal]$pc.toplam - [decimal]$z.kart)
            $h += Satir 'Kasa farkı (sayım − olması gereken)' (Fark-Metin $fark) (Fark-Renk $fark) $true
            if ($fark -lt -1) { $uyari += ('Kasa AÇIĞI: ' + (TL (-$fark)) + ' (son sayım ' + $k.son.kasiyer + ').') }
        }
        $h += '</table>'
        try { $h += Vardiya-Html $o.tarih $k $pc $z } catch { Log ("vardiya bölümü: " + $_.Exception.Message) }
    }
    if ($o.iade.Count) {
        $h += "<div style='margin:8px 12px 0;font-weight:bold;color:#c0392b'>Stok iadeleri (PanCafe'de stoktan düşülen ürünler)</div><table style='margin:2px 12px;border-collapse:collapse'>"
        foreach ($s in $o.iade) { $h += Satir ([Net.WebUtility]::HtmlEncode($s.urun) + $(if ($s.adet) { ' × ' + $s.adet } else { '' })) ($s.saat + ' · ' + [Net.WebUtility]::HtmlEncode($s.kasiyer)) }
        $h += "</table><div style='margin:2px 12px;color:#555;font-size:12px'>Satılıp parası girilmeyen ürün de bu yolla stoktan düşülebilir. Her biri için neden yapıldığını kasiyere sorun.</div>"
        $uyari += ([string]$o.iade.Count + ' stok iadesi yapılmış: nedeni sorulmalı.')
    }
    if (-not $k.sayim.Count) { $uyari += 'Kasa sayımı girilmedi.' }
    if (-not $z) { $uyari += 'Z raporu girilmedi.' }
    elseif ([int]$z.duzeltme -gt 0) {
        $dg = @(); $i0 = $z.ilk
        if ($i0) {
            if ([decimal]$i0.kart -ne [decimal]$z.kart) { $dg += ('kart ' + (TL $i0.kart) + ' → ' + (TL $z.kart)) }
            if ($i0.z_no -ne $z.z_no) { $dg += ('Z no ' + $(if ($i0.z_no) { $i0.z_no } else { 'boş' }) + ' → ' + $(if ($z.z_no) { $z.z_no } else { 'boş' })) }
            $ik = if ($i0.PSObject.Properties['kasiyer']) { $i0.kasiyer } else { '' }; $sk = if ($z.PSObject.Properties['kasiyer']) { $z.kasiyer } else { '' }
            if ($ik -ne $sk) { $dg += ('kasiyer ' + $(if ($ik) { $ik } else { 'boş' }) + ' → ' + $(if ($sk) { $sk } else { 'boş' })) }
        }
        $ilkZ = if ($i0) { ', ilk giriş ' + $i0.kayit_zamani.Substring(11, 5) } else { '' }
        $uyari += ("Z raporu {0} kez düzeltilmiş: {1} (son giriş {2}{3}, {4})." -f $z.duzeltme, $(if ($dg.Count) { $dg -join ', ' } else { 'değer aynı' }), $z.kayit_zamani.Substring(11, 5), $ilkZ, $z.kullanici)
    }
    if ($z -and $z.internet -and $z.gida -and [math]::Abs([decimal]$z.internet + [decimal]$z.gida - [decimal]$z.toplam) -gt 1) { $uyari += 'Z: internet + gıda, toplamı tutmuyor.' }
    if ($z -and $z.toplam -and [math]::Abs([decimal]$z.kart + [decimal]$z.nakit - [decimal]$z.toplam) -gt 1) { $uyari += 'Z: kart + nakit, toplamı tutmuyor.' }
    foreach ($s in $o.silinen) { $uyari += ('Silinen / değiştirilen kayıt: ' + $s) }
    $kucul = Join-Path $VERI 'kuculme.txt'
    if (Test-Path $kucul) { Get-Content $kucul -Encoding UTF8 | Where-Object { $_ -like ($o.tarih + '*') } | ForEach-Object { $uyari += ('PanCafe veri dosyası küçüldü (silme olabilir): ' + ($_ -split ';', 2)[1]) } }
    $olayU = Join-Path $VERI 'olay\uyari.txt'
    if (Test-Path $olayU) { Get-Content $olayU -Encoding UTF8 | Where-Object { $_ -like ($o.tarih + '*') } | ForEach-Object { $uyari += ($_ -split ';', 2)[1] } }
    if (-not $pc) { $uyari += 'PanCafe rakamları ve silme kontrolü, PanCafe veri biçimi çözülünce otomatik başlayacak. Veri kopyaları şimdiden saatlik alınıyor.' }
    if ($uyari.Count) { $h += "<div style='margin:4px 12px;color:#c0392b'>" + (($uyari | ForEach-Object { '⚠ ' + [Net.WebUtility]::HtmlEncode($_) }) -join '<br>') + '</div>' }
    try { $h += Saglik-Html $o.tarih } catch { Log ("sağlık bölümü: " + $_.Exception.Message) }
    $h += "<div style='margin:10px 12px;color:#999;font-size:11px'>Ajan sürüm " + (Surum) + " · " + $env:COMPUTERNAME + "</div></div>"
    return $h
}
function Gunluk-Rapor($tarih) {
    $o = Gun-Ozeti $tarih; $a = Ayar
    $fis = ($(if (-not $o.z) { ' · Z GİRİLMEDİ' } else { '' }) + $(if ($o.iade.Count) { ' · ' + $o.iade.Count + ' STOK İADESİ' } else { '' }))
    Eposta $a.alicilar ($a.kafe + ' · ' + ([datetime]$tarih).ToString('dd.MM.yyyy') + ' günlük rapor' + $fis) (Gun-Html $o)
}
function Aylik-Rapor($ay, [switch]$Html, [string]$Bilgi = '', [switch]$SistemYok) {   # $ay = 'YYYY-MM'. Tek A4 sayfa; e-postada da çalışır (yalnız satır içi stil, SVG yok)
    $a = Ayar; $bas = [datetime]::ParseExact($ay + '-01', 'yyyy-MM-dd', $null); $tr = [Globalization.CultureInfo]::GetCultureInfo('tr-TR')
    # renkler (dataviz varsayılan paleti: kategorik 1-2 + durum renkleri; metin hep metin renginde)
    $TON = '#9dc8f7', '#6aabf1', '#338ced', '#2370cd', '#0f4a96'; $TX = '#191919'; $T2 = '#666666'; $GRI = '#e6e8eb'; $KRT = '#dc3c3d'; $UYR = '#c77700'
    $gun = @(); $tp = 0; $tk = 0; $tf = 0; $zYok = 0; $sYok = 0; $topSil = 0; $topIade = 0; $acikGun = 0; $iadeUrun = @{}; $max = 1; $min = $null; $det = @()
    for ($g = $bas; $g -lt $bas.AddMonths(1) -and $g -lt (Get-Date).Date; $g = $g.AddDays(1)) {
        $gs = $g.ToString('yyyy-MM-dd'); $o = Gun-Ozeti $gs; $k = Kasa-Gun $gs
        $pt = if ($o.pc) { [decimal]$o.pc.toplam } else { $null }; $kart = if ($o.z) { [decimal]$o.z.kart } else { $null }
        if ($null -ne $pt) { $tp += $pt; if ($pt -gt $max) { $max = $pt }; if ($null -eq $min -or $pt -lt $min) { $min = $pt } }; if ($null -ne $kart) { $tk += $kart } else { $zYok++ }; if (-not $k.son) { $sYok++ }
        $fark = $null; if ($k.son -and $null -ne $kart -and $null -ne $pt) { $fark = [decimal]$k.son.nakit + $k.msTop - $k.devir - ($pt - $kart); $tf += $fark; if ($fark -lt -1) { $acikGun++ } }
        $silAdet = 0; foreach ($s in $o.silinen) { if ($s -match '^(\d+) ') { $silAdet += [int]$Matches[1] } else { $silAdet++ } }
        $topSil += $silAdet; $topIade += $o.iade.Count
        foreach ($s in $o.iade) { $iadeUrun[$s.urun] = 1 + [int]$iadeUrun[$s.urun]; $det += [pscustomobject]@{ g = $g; tur = 'Stok iadesi'; saat = $s.saat; metin = $s.urun + $(if ($s.adet) { ' × ' + $s.adet } else { '' }) + ' · ' + $s.saat + ' · ' + $s.kasiyer } }
        foreach ($s in $o.silinen) { $det += [pscustomobject]@{ g = $g; tur = 'Silinen'; metin = ($s -replace ' \(', ' · ' -replace ' kaydından hemen sonra, kayıt no ', ' sonrası · no ' -replace '\)$', ''); saat = $(if ($s -match '(\d\d:\d\d)') { $Matches[1] } else { '' }) } }
        $gun += [pscustomobject]@{ g = $g; pt = $pt; kart = $kart; fark = $fark; sil = $silAdet; iade = $o.iade.Count; z = [bool]$o.z; sayim = [bool]$k.son }
    }
    $E = { param($s) [Net.WebUtility]::HtmlEncode([string]$s) }
    function Kutu($etiket, $deger, $alt = '', $buyuk = $false) {
        "<td style='padding:6px 10px;background:#f6f7f9;border-radius:6px;vertical-align:top'><div style='font-size:11px;color:$T2'>$etiket</div><div style='font-size:" + $(if ($buyuk) { '22px' } else { '17px' }) + ";font-weight:600;color:$TX;font-variant-numeric:tabular-nums;white-space:nowrap'>$deger</div>" + $(if ($alt) { "<div style='font-size:10px;color:$T2'>$alt</div>" } else { '' }) + "</td><td style='width:6px'></td>"
    }
    $nakitOl = if ($zYok -lt $gun.Count) { TL ($tp - $tk) } else { '—' }
    $farkMetin = if ($sYok -lt $gun.Count -and $zYok -lt $gun.Count) { $(if ($tf -lt -1) { "<span style='color:$KRT'>▼ " + (TL (-$tf)) + " açık</span>" } elseif ($tf -gt 1) { "<span style='color:$UYR'>▲ " + (TL $tf) + " fazla</span>" } else { "<span style='color:#0a8a1e'>✓ 0</span>" }) } else { '—' }
    $h = "<div style='font-family:Segoe UI,Arial,sans-serif;color:$TX;max-width:720px'>"
    $h += "<div style='background:#1e73be;color:#fff;padding:7px 12px;font-size:15px;font-weight:600'>" + (& $E $a.kafe) + " · " + $bas.ToString('MMMM yyyy', $tr) + " aylık rapor</div>"
    if ($Bilgi) { $h += "<div style='margin:6px 0 0;padding:5px 10px;background:#fff6e5;color:#8a5a00;font-size:11px'>" + (& $E $Bilgi) + "</div>" }
    $h += "<table style='border-collapse:separate;margin:8px 0 4px'><tr>" +
          (Kutu 'PanCafe toplam' (TL $tp) ([string]$gun.Count + ' gün · günlük ort. ' + (TL ([math]::Round($tp / [math]::Max(1, @($gun | Where-Object { $null -ne $_.pt }).Count))))) $true) +
          (Kutu 'Kredi kartı' $(if ($zYok -lt $gun.Count) { TL $tk } else { "<span style='font-size:12px;font-weight:400;color:$T2'>bankadan eklenecek</span>" }) $(if ($zYok -lt $gun.Count -and $tp) { '%' + [math]::Round(100 * $tk / $tp) + ' kart' } else { '' })) +
          (Kutu 'Nakit olmalı' $nakitOl 'PanCafe − kart') +
          (Kutu 'Kasa farkı' $farkMetin $(if ($acikGun) { "$acikGun gün açık" } else { '' })) + "</tr></table>"
    $kontrol = @()
    if (-not $SistemYok) { $kontrol += "Z girilmeyen gün <b>$zYok</b>"; $kontrol += "Sayım girilmeyen gün <b>$sYok</b>" }
    $kontrol += "Silinen PanCafe kaydı <b>$topSil</b>"
    $kontrol += "Stok iadesi <b>$topIade</b>" + $(if ($iadeUrun.Count) { ' (' + ((($iadeUrun.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 4) | ForEach-Object { (& $E $_.Key) + ' ' + $_.Value }) -join ', ') + ')' } else { '' })
    $h += "<div style='font-size:11px;color:$T2;margin:2px 0 6px'>" + ($kontrol -join ' &nbsp;·&nbsp; ') + "</div>"
    # gün gün: yığılmış çubuk (nakit + kart = PanCafe), değerler yanında
    $W = 210
    $h += "<div style='font-size:10px;color:$T2;margin:0 0 2px'>Çubuk boyu ve rengi günün PanCafe cirosu: " + ((0..4 | ForEach-Object { "<span style='display:inline-block;width:14px;height:9px;background:$($TON[$_]);vertical-align:middle'></span>" }) -join '') + " &nbsp;açık = düşük (" + (TL $min) + "), koyu = yüksek (" + (TL $max) + ")</div>"
    $h += "<table style='border-collapse:collapse;font-size:11px;font-variant-numeric:tabular-nums'><tr style='color:$T2;text-align:right'><td style='text-align:left;padding:2px 6px 2px 0'>Gün</td><td></td><td style='padding:2px 6px'>PanCafe</td><td style='padding:2px 6px'>Kart</td><td style='padding:2px 6px'>Nakit olmalı</td><td style='padding:2px 6px'>Kasa farkı</td><td style='text-align:left;padding:2px 6px'>Not</td></tr>"
    foreach ($r in $gun) {
        $hs = $r.g.DayOfWeek -in 'Saturday', 'Sunday'; $bg = if ($hs) { 'background:#f6f7f9;' } else { '' }
        $bar = ''
        if ($null -ne $r.pt -and $r.pt -gt 0) {
            $wt = [math]::Max(2, [math]::Round($W * $r.pt / $max))
            $adim = if ($max -gt $min) { [math]::Min(4, [math]::Floor(5 * ($r.pt - $min) / ($max - $min + 0.01))) } else { 2 }
            $bar = "<span style='display:inline-block;height:9px;width:${wt}px;background:$($TON[$adim]);border-radius:0 3px 3px 0;vertical-align:middle'></span>"
        }
        $fr = if ($null -eq $r.fark) { "<span style='color:#b0b4ba'>—</span>" } elseif ([math]::Abs($r.fark) -le 1) { "<span style='color:#0a8a1e'>✓</span>" } elseif ($r.fark -lt 0) { "<span style='color:$KRT'>▼ " + (TL (-$r.fark)) + "</span>" } else { "<span style='color:$UYR'>▲ " + (TL $r.fark) + "</span>" }
        $not = @(); if (-not $SistemYok) { if (-not $r.z) { $not += 'Z yok' }; if (-not $r.sayim) { $not += 'sayım yok' } }
        if ($r.sil) { $not += ([string]$r.sil + ' silinen') }; if ($r.iade) { $not += ([string]$r.iade + ' iade') }
        $h += "<tr style='$bg'><td style='padding:1px 6px 1px 4px;white-space:nowrap'>" + $r.g.ToString('dd.MM ddd', $tr) + "</td><td style='width:${W}px;padding:1px 4px'>$bar</td><td style='text-align:right;padding:1px 6px'>" + (TL $r.pt) + "</td><td style='text-align:right;padding:1px 6px;color:$T2'>" + $(if ($null -ne $r.kart) { TL $r.kart } else { '—' }) + "</td><td style='text-align:right;padding:1px 6px'>" + $(if ($null -ne $r.pt -and $null -ne $r.kart) { TL ($r.pt - $r.kart) } else { "<span style='color:#b0b4ba'>—</span>" }) + "</td><td style='text-align:right;padding:1px 6px;white-space:nowrap'>$fr</td><td style='padding:1px 6px;color:$KRT;white-space:nowrap'>" + ($not -join ' · ') + "</td></tr>"
    }
    $h += "<tr style='font-weight:600;border-top:2px solid #1e73be'><td style='padding:3px 6px 3px 4px'>Toplam</td><td></td><td style='text-align:right;padding:3px 6px'>" + (TL $tp) + "</td><td style='text-align:right;padding:3px 6px'>" + $(if ($zYok -lt $gun.Count) { TL $tk } else { '—' }) + "</td><td style='text-align:right;padding:3px 6px'>$nakitOl</td><td style='text-align:right;padding:3px 6px'>" + $(if ($sYok -lt $gun.Count -and $zYok -lt $gun.Count) { TL $tf } else { '—' }) + "</td><td></td></tr></table>"
    # kasadan çıkan para: tek satır
    $ms = @(Csv-Oku 'masraf.csv' | Where-Object { $_.gun -like "$ay-*" })
    if ($ms.Count) { $mt = 0; $parca = foreach ($gr in ($ms | Group-Object tur | Sort-Object { ($_.Group | Measure-Object { [decimal]$_.tutar } -Sum).Sum } -Descending)) { $x = 0; foreach ($m in $gr.Group) { $x += [decimal]$m.tutar }; $mt += $x; (& $E $gr.Name) + ' ' + (TL $x) }
        $h += "<div style='font-size:11px;margin:6px 0 0'><b>Kasadan çıkan para:</b> " + ($parca -join ' · ') + " · <b>toplam " + (TL $mt) + "</b></div>" }
    # silinen kayıtlar ve stok iadeleri: iki sütun, küçük
    if ($det.Count) {
        $det = @($det | Sort-Object g, saat); $yari = [math]::Ceiling($det.Count / 2)
        $sutun = { param($l) ($l | ForEach-Object { "<div style='white-space:nowrap;overflow:hidden;text-overflow:ellipsis'>" + $_.g.ToString('dd.MM', $tr) + " <span style='color:" + $(if ($_.tur -eq 'Silinen') { $KRT } else { $UYR }) + "'>" + $_.tur + "</span> " + (& $E $_.metin) + "</div>" }) -join '' }
        $h += "<div style='font-size:11px;font-weight:600;margin:8px 0 2px'>Silinen kayıtlar ve stok iadeleri</div><table style='font-size:9.5px;color:$TX;border-collapse:collapse;table-layout:fixed;width:720px'><tr><td style='vertical-align:top;width:360px;padding-right:8px'>" + (& $sutun $det[0..($yari - 1)]) + "</td><td style='vertical-align:top;width:360px'>" + $(if ($det.Count -gt 1) { & $sutun $det[$yari..($det.Count - 1)] } else { '' }) + "</td></tr></table>"
    }
    $h += "<div style='margin:6px 0 0;color:#999;font-size:9px'>Kasa farkı = gün sonu sayımı + kasadan çıkan − (PanCafe − kart). ▼ açık, ▲ fazla. Ajan sürüm " + (Surum) + " · " + $env:COMPUTERNAME + "</div></div>"
    if ($Html) { return $h }
    $olayAy = Join-Path $VERI ('olay\' + $ay + '.txt'); $ekA = @(if (Test-Path $olayAy) { $olayAy })
    Eposta $a.alicilar ($a.kafe + ' · ' + $bas.ToString('MMMM yyyy', $tr) + ' aylık rapor') $h $ekA
}

# ---------- keşif ----------
# Firebird: PanCafe veritabanının YALNIZ yapısı (tablo / sütun adları, satır sayıları), salt okunur işlemle. Müşteri verisi okunmaz.
function FB-Isql {
    foreach ($rk in 'HKLM:\SOFTWARE\WOW6432Node\Firebird Project\Firebird Server\Instances', 'HKLM:\SOFTWARE\Firebird Project\Firebird Server\Instances') {
        $kok = (Get-ItemProperty $rk -ErrorAction SilentlyContinue).DefaultInstance
        if ($kok -and (Test-Path (Join-Path $kok 'bin\isql.exe'))) { return (Join-Path $kok 'bin\isql.exe') }
    }
    foreach ($y in "${env:ProgramFiles(x86)}\Firebird\Firebird_2_5\bin\isql.exe", "$env:ProgramFiles\Firebird\Firebird_2_5\bin\isql.exe") { if (Test-Path $y) { return $y } }
    $null
}
function FB-Sorgu($sql, $sure = 120) {
    $isql = FB-Isql; if (-not $isql) { throw 'isql.exe bulunamadı' }
    $db = Kilitli-Kopya (Join-Path (PanCafe-Klasor) 'Data\USDB.DAT')
    $a = Ayar; $kul = if ($a.fb_kullanici) { $a.fb_kullanici } else { 'SYSDBA' }; $sif = if ($a.fb_sifre) { $a.fb_sifre } else { 'masterkey' }
    $g = Join-Path $VERI 'fb'; New-Item -ItemType Directory -Force $g | Out-Null
    $gir = Join-Path $g 'sorgu.sql'; $cik = Join-Path $g 'cikti.txt'; Remove-Item $cik -ErrorAction SilentlyContinue
    ("SET TRANSACTION READ ONLY ISOLATION LEVEL READ COMMITTED;`r`n" + $sql + "`r`nCOMMIT;`r`n") | Out-File $gir -Encoding ascii
    $pi = New-Object Diagnostics.ProcessStartInfo $isql
    $pi.Arguments = ('-q -u {0} -p {1} -i "{2}" -o "{3}" "localhost:{4}"' -f $kul, $sif, $gir, $cik, $db)
    $pi.UseShellExecute = $false; $pi.CreateNoWindow = $true; $pi.RedirectStandardError = $true
    $pr = [Diagnostics.Process]::Start($pi); $hata = $pr.StandardError.ReadToEnd()
    if (-not $pr.WaitForExit($sure * 1000)) { $pr.Kill(); throw 'isql zaman aşımı' }
    $o = if (Test-Path $cik) { Get-Content $cik -Raw -Encoding UTF8 } else { '' }   # PanCafe metinleri UTF-8 geliyor
    $hata = ($hata -split "`r?`n" | Where-Object { $_ -and $_ -notmatch 'Rolling back work' }) -join ' '   # boş sonuç hata değil
    if ($hata -and -not $o) { throw ('isql: ' + $hata.Trim()) }
    return ($o + $(if ($hata) { "`r`n[isql uyarı] " + $hata.Trim() } else { '' }))
}
function FB-Kesif {
    $c = New-Object Text.StringBuilder; function K($m) { [void]$c.AppendLine($m) }
    K ("Firebird yapı keşfi · " + (Get-Date -Format s) + " · " + $env:COMPUTERNAME)
    K ("isql: " + (FB-Isql)); K ("veritabanı: " + (Join-Path (PanCafe-Klasor) 'Data\USDB.DAT') + " (anlık kopyadan okunur)")
    K "`n== Kökteki küçük dosyalar (ayar dosyası olabilir; içerik yok) =="
    Get-ChildItem (PanCafe-Klasor) -File | Where-Object { $_.Length -lt 2MB } | ForEach-Object { K ("  {0,10:N0}  {1}" -f $_.Length, $_.Name) }
    try {
        $tablolar = FB-Sorgu "SELECT TRIM(RDB`$RELATION_NAME) FROM RDB`$RELATIONS WHERE COALESCE(RDB`$SYSTEM_FLAG,0)=0 AND RDB`$VIEW_BLR IS NULL ORDER BY 1;"
        $adlar = @($tablolar -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -cmatch '^[A-Z0-9_$]+$' -and $_ -cnotmatch '^(TRIM|=+)$' })
        K ("`n== Tablolar (" + $adlar.Count + ") ve satır sayıları ==")
        if ($adlar.Count) { K (FB-Sorgu (($adlar | ForEach-Object { "SELECT '$_' AS TABLO, COUNT(*) AS SATIR FROM `"$_`";" }) -join "`r`n") 600) }
        K "`n== Sütunlar =="
        K (FB-Sorgu "SELECT TRIM(f.RDB`$RELATION_NAME) AS TABLO, TRIM(f.RDB`$FIELD_NAME) AS SUTUN, t.RDB`$FIELD_TYPE AS TUR FROM RDB`$RELATION_FIELDS f JOIN RDB`$FIELDS t ON t.RDB`$FIELD_NAME=f.RDB`$FIELD_SOURCE JOIN RDB`$RELATIONS r ON r.RDB`$RELATION_NAME=f.RDB`$RELATION_NAME WHERE COALESCE(r.RDB`$SYSTEM_FLAG,0)=0 ORDER BY f.RDB`$RELATION_NAME, f.RDB`$FIELD_POSITION;")
        K "`n== Tetikleyiciler ve sayaçlar =="
        K (FB-Sorgu "SELECT TRIM(RDB`$TRIGGER_NAME), TRIM(RDB`$RELATION_NAME), RDB`$TRIGGER_TYPE FROM RDB`$TRIGGERS WHERE COALESCE(RDB`$SYSTEM_FLAG,0)=0; SELECT TRIM(RDB`$GENERATOR_NAME) FROM RDB`$GENERATORS WHERE COALESCE(RDB`$SYSTEM_FLAG,0)=0;")
        $sonuc = 'bağlandı'
    } catch { K ("`nBAĞLANAMADI: " + $_.Exception.Message); K "Kilitli dosya / anlık kopya hatası olabilir; ya da varsayılan kullanıcı/şifre (SYSDBA) değiştirilmiş olabilir (ayar.json fb_kullanici / fb_sifre)."; $sonuc = 'bağlanamadı' }
    $dosya = Join-Path $VERI ("fb-kesif-" + (Get-Date -Format 'yyyyMMdd-HHmm') + ".txt"); [IO.File]::WriteAllText($dosya, $c.ToString(), [Text.Encoding]::UTF8)
    Eposta (Ayar).teknik_alici ((Ayar).kafe + ' · Firebird yapı keşfi (' + $sonuc + ')') "<p>Ekte PanCafe veritabanının yapısı var (tablo/sütun adları, satır sayıları; müşteri verisi yok).</p>" @($dosya)
    return $sonuc
}
function FB-Ornek {          # bir kez: son 10 günün TOPLAMLARI (isim / üye / şifre yok) → PanCafe-Gun formülünü kurmak için
    $bas = (Get-Date).Date.AddDays(-10).ToString('yyyy-MM-dd')
    $c = New-Object Text.StringBuilder; function K($m) { [void]$c.AppendLine($m) }
    K ("PanCafe veri örneği · " + (Get-Date -Format s) + " · " + $env:COMPUTERNAME + " · başlangıç $bas")
    $p = @(
        @('KASAHAR günlük: işlem türü / gelir-gider / ödeme türü', "SELECT CAST(TARIH AS DATE) AS GUN, ISLEM, GELIRGIDER, PAYMENTTYPE, COUNT(*) AS ADET, SUM(PRICE) AS TUTAR FROM KASAHAR WHERE TARIH >= '$bas' GROUP BY 1,2,3,4 ORDER BY 1,2,3,4;"),
        @('KASAHAR işlem türleri (bütün zamanlar)', "SELECT ISLEM, GELIRGIDER, COUNT(*) AS ADET, MIN(PRICE), MAX(PRICE), MIN(TARIH), MAX(TARIH) FROM KASAHAR GROUP BY 1,2 ORDER BY 1,2;"),
        @('KASAHAR not örnekleri (işlem türü başına, kısaltılmış)', "SELECT ISLEM, SUBSTRING(NOTE FROM 1 FOR 45) AS NOT_ORNEK, COUNT(*) FROM KASAHAR WHERE TARIH >= '$bas' GROUP BY 1,2 ORDER BY 1, 3 DESC;"),
        @('KASAHAR kasiyer adı sayısı (ad yok)', "SELECT COUNT(DISTINCT ADMINNAME) FROM KASAHAR WHERE TARIH >= '$bas';"),
        @('SESSIONS günlük (bitişe göre)', "SELECT CAST(ENDPOINT AS DATE) AS GUN, PAYMENTTYPE, TERMINALTYPE, COUNT(*) AS ADET, SUM(USINGPRICE) AS SURE, SUM(ORDERPRICE) AS SIPARIS, SUM(DISCOUNTPRICE) AS ISKONTO, SUM(TOTALPRICE) AS TOPLAM FROM SESSIONS WHERE ENDPOINT >= '$bas' GROUP BY 1,2,3 ORDER BY 1,2,3;"),
        @('STOKHAR günlük', "SELECT CAST(TARIH AS DATE) AS GUN, GIRDICIKTI, STYPE, COUNT(*) AS ADET, SUM(SCOUNT) AS MIKTAR, SUM(TOTPRICE) AS TUTAR FROM STOKHAR WHERE TARIH >= '$bas' GROUP BY 1,2,3 ORDER BY 1,2,3;"),
        @('STOKHAR not örnekleri', "SELECT GIRDICIKTI, SUBSTRING(NOTE FROM 1 FOR 45), COUNT(*) FROM STOKHAR WHERE TARIH >= '$bas' GROUP BY 1,2 ORDER BY 1, 3 DESC;"),
        @('Açık kafeterya / masa', "SELECT COUNT(*), SUM(PRICE*STK_COUNT) FROM KAFETERYA; SELECT TERMINALSTATUS, COUNT(*), SUM(ORDERAMOUNT) FROM TERMINALS GROUP BY 1;"),
        @('Sayaçlar (silinen kayıt için: sayaç − en büyük ID)', "SELECT 'KASAHAR', GEN_ID(GEN_KASAHAR_ID,0), MAX(ID), COUNT(*) FROM KASAHAR; SELECT 'SESSIONS', GEN_ID(GEN_SESSIONS_ID,0), MAX(ID), COUNT(*) FROM SESSIONS; SELECT 'STOKHAR', GEN_ID(GEN_STOKHAR_ID,0), MAX(ID), COUNT(*) FROM STOKHAR;"),
        @('KASAHAR ID boşlukları (son 10 gün; boşluk = silinmiş kayıt olabilir)', "SELECT a.ID + 1 AS EKSIK_ID, a.TARIH AS ONCEKI_KAYIT FROM KASAHAR a WHERE a.TARIH >= '$bas' AND a.ID < (SELECT MAX(ID) FROM KASAHAR) AND NOT EXISTS (SELECT 1 FROM KASAHAR b WHERE b.ID = a.ID + 1) ORDER BY 1;"),
        @('SESSIONS ID boşlukları (son 10 gün)', "SELECT a.ID + 1 AS EKSIK_ID, a.ENDPOINT FROM SESSIONS a WHERE a.ENDPOINT >= '$bas' AND a.ID < (SELECT MAX(ID) FROM SESSIONS) AND NOT EXISTS (SELECT 1 FROM SESSIONS b WHERE b.ID = a.ID + 1) ORDER BY 1;"),
        @('VARIABLES adları ve açıklamaları (değerler yok)', "SELECT VNAME, SUBSTRING(VNOTE FROM 1 FOR 60) FROM VARIABLES ORDER BY 1;")
    )
    foreach ($s in $p) { K ("`n== " + $s[0] + " =="); try { K (FB-Sorgu $s[1] 300) } catch { K ("HATA: " + $_.Exception.Message) } }
    $dosya = Join-Path $VERI ("fb-ornek-" + (Get-Date -Format 'yyyyMMdd-HHmm') + ".txt"); [IO.File]::WriteAllText($dosya, $c.ToString(), [Text.Encoding]::UTF8)
    $a = Ayar; $tek = if ($a.teknik_alici) { $a.teknik_alici } else { @($a.alicilar)[0] }
    Eposta @($tek) ($a.kafe + ' · PanCafe veri örneği') "<p>Son 10 günün toplamları ekte (kişi / üye bilgisi yok).</p>" @($dosya)
}
function Madenci-Kontrol {   # bir kez, salt okunur: PanCafe kripto madenciliği hangi bilgisayarlarda açık (cüzdan adresi / şifre gönderilmez)
    $c = New-Object Text.StringBuilder; function K($m) { [void]$c.AppendLine($m) }
    K ("PanCafe madencilik kontrolü · " + (Get-Date -Format s) + " · " + $env:COMPUTERNAME)
    $p = @(
        @('Madencilik profili atanmış bilgisayarlar', "SELECT NAME, MINERPROFILEID, TERMINALSTATUS FROM TERMINALS WHERE COALESCE(MINERPROFILEID, 0) > 0 ORDER BY NAME;"),
        @('Bütün bilgisayarlarda profil dağılımı', "SELECT COALESCE(MINERPROFILEID, 0) AS PROFIL, COUNT(*) FROM TERMINALS GROUP BY 1;"),
        @('Profiller (havuz adresi; işçi adı / şifre yok)', "SELECT p.ID, SUBSTRING(p.NAME FROM 1 FOR 30), SUBSTRING(c.SHORTNAME FROM 1 FOR 10), SUBSTRING(p.POOL FROM 1 FOR 60), p.WALLETID, p.MINERID, p.GPUTYPE, p.OCMODE FROM MINERPROFILES p LEFT JOIN MINERCOINS c ON c.ID = p.COINID ORDER BY p.ID;"),
        @('Cüzdanlar (yalnız ad, coin, adres uzunluğu)', "SELECT w.ID, SUBSTRING(w.NAME FROM 1 FOR 30), SUBSTRING(c.SHORTNAME FROM 1 FOR 10), CHAR_LENGTH(COALESCE(w.ADDRESS, '')) FROM MINERWALLETS w LEFT JOIN MINERCOINS c ON c.ID = w.COINID ORDER BY w.ID;"),
        @('Madencilik ayarları (VARIABLES)', "SELECT SUBSTRING(VNAME FROM 1 FOR 40), SUBSTRING(VVALUE FROM 1 FOR 40) FROM VARIABLES WHERE (UPPER(VNAME) CONTAINING 'MINER' OR UPPER(VNAME) CONTAINING 'MINING' OR UPPER(VNAME) CONTAINING 'COIN') AND NOT (UPPER(VNAME) CONTAINING 'PASS' OR UPPER(VNAME) CONTAINING 'KEY' OR UPPER(VNAME) CONTAINING 'WALLET' OR UPPER(VNAME) CONTAINING 'ADDR') ORDER BY 1;")
    )
    foreach ($s in $p) { K ("`n== " + $s[0] + " =="); try { K (FB-Sorgu $s[1] 120) } catch { K ("HATA: " + $_.Exception.Message) } }
    K "`n== Bu bilgisayarda (MASTER) çalışan madenci programı =="
    $m = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '(?i)miner|xmrig|t-rex|trex|nbminer|gminer|phoenix|teamred|nanominer|ethminer|bminer' })
    if ($m.Count) { $m | ForEach-Object { K ("{0} pid={1} {2}" -f $_.ProcessName, $_.Id, $_.Path) } } else { K 'yok' }
    K "`n== PanCafe klasöründe madencilikle ilgili klasör / dosya =="
    $k = PanCafe-Klasor
    if ($k) { $d = @(Get-ChildItem $k -Recurse -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)miner|mining|xmrig' } | Select-Object -First 30); if ($d.Count) { $d | ForEach-Object { K ("{0,12:N0}  {1:yyyy-MM-dd}  {2}" -f $(if ($_.PSIsContainer) { 0 } else { $_.Length }), $_.LastWriteTime, $_.FullName.Substring($k.Length)) } } else { K 'yok' } }
    $dosya = Join-Path $VERI ("madenci-" + (Get-Date -Format 'yyyyMMdd-HHmm') + ".txt"); [IO.File]::WriteAllText($dosya, $c.ToString(), [Text.Encoding]::UTF8)
    $a = Ayar; $tek = if ($a.teknik_alici) { $a.teknik_alici } else { @($a.alicilar)[0] }
    Eposta @($tek) ($a.kafe + ' · PanCafe madencilik kontrolü') "<p>PanCafe'de kripto madenciliğinin hangi bilgisayarlarda açık olduğu ekte (salt okunur; cüzdan adresi ve şifre yok).</p>" @($dosya)
}
function Kusurat-Kontrol {   # bir kez, salt okunur: 5'in katı olmayan (küsuratlı) tutarlar nereden geliyor (üye adı gönderilmez)
    $c = New-Object Text.StringBuilder; function K($m) { [void]$c.AppendLine($m) }
    K ("PanCafe küsuratlı tutar kontrolü · " + (Get-Date -Format s) + " · " + $env:COMPUTERNAME)
    $b = (Get-Date).Date.AddDays(-7).ToString('yyyy-MM-dd'); $g13 = '2026-12-13'; $g14 = '2026-12-14'
    $p = @(
        @("Son 7 gün: işlem türüne göre küsuratlı (5'in katı olmayan) gelir kayıtları", "SELECT ISLEM, COUNT(*), SUM(PRICE), MIN(PRICE), MAX(PRICE) FROM KASAHAR WHERE GELIRGIDER <> 1 AND TARIH >= '$b' AND MOD(CAST(PRICE * 100 AS BIGINT), 500) <> 0 GROUP BY 1;"),
        @("Son 7 gün: işlem türüne göre bütün gelir kayıtları", "SELECT ISLEM, COUNT(*), SUM(PRICE) FROM KASAHAR WHERE GELIRGIDER <> 1 AND TARIH >= '$b' GROUP BY 1;"),
        @("Son 7 gün: en sık küsuratlı tutarlar", "SELECT FIRST 40 ISLEM, PRICE, COUNT(*) FROM KASAHAR WHERE GELIRGIDER <> 1 AND TARIH >= '$b' AND MOD(CAST(PRICE * 100 AS BIGINT), 500) <> 0 GROUP BY 1, 2 ORDER BY 3 DESC;"),
        @("13.12: küsuratlı gelir kayıtları tek tek (saat, işlem, tutar, kasiyer, not)", "SELECT FIRST 200 CAST(TARIH AS TIME), ISLEM, PRICE, SUBSTRING(ADMINNAME FROM 1 FOR 20), SUBSTRING(NOTE FROM 1 FOR 50) FROM KASAHAR WHERE GELIRGIDER <> 1 AND TARIH >= '$g13' AND TARIH < '$g14' AND MOD(CAST(PRICE * 100 AS BIGINT), 500) <> 0 ORDER BY TARIH;"),
        @("13.12: küsuratlı bilgisayar oturumları (masa, tarife, başlangıç, bitiş, dakika, kullanım, sipariş, indirim, toplam)", "SELECT FIRST 200 SUBSTRING(TERMINALNAME FROM 1 FOR 12), TARIFEKIND, CAST(STARTPOINT AS TIME), CAST(ENDPOINT AS TIME), USINGMIN, USINGPRICE, ORDERPRICE, DISCOUNTPRICE, TOTALPRICE FROM SESSIONS WHERE ENDPOINT >= '$g13' AND ENDPOINT < '$g14' AND MOD(CAST(TOTALPRICE * 100 AS BIGINT), 500) <> 0 ORDER BY ENDPOINT;"),
        @("Ücret ayarları (VARIABLES: fiyat / ücret / tarife / yuvarlama)", "SELECT FIRST 60 SUBSTRING(VNAME FROM 1 FOR 40), SUBSTRING(VVALUE FROM 1 FOR 40) FROM VARIABLES WHERE (UPPER(VNAME) CONTAINING 'PRICE' OR UPPER(VNAME) CONTAINING 'UCRET' OR UPPER(VNAME) CONTAINING 'TARIF' OR UPPER(VNAME) CONTAINING 'ROUND' OR UPPER(VNAME) CONTAINING 'YUVARLA' OR UPPER(VNAME) CONTAINING 'MINUTE' OR UPPER(VNAME) CONTAINING 'DAKIKA') AND NOT (UPPER(VNAME) CONTAINING 'PASS' OR UPPER(VNAME) CONTAINING 'KEY') ORDER BY 1;"),
        @("Ücret tablosu olabilecek tablolar", "SELECT TRIM(RDB`$RELATION_NAME) FROM RDB`$RELATIONS WHERE RDB`$SYSTEM_FLAG = 0 AND (RDB`$RELATION_NAME CONTAINING 'PRICE' OR RDB`$RELATION_NAME CONTAINING 'TARIF' OR RDB`$RELATION_NAME CONTAINING 'UCRET' OR RDB`$RELATION_NAME CONTAINING 'GROUP');")
    )
    foreach ($s in $p) { K ("`n== " + $s[0] + " =="); try { K (FB-Sorgu $s[1] 120) } catch { K ("HATA: " + $_.Exception.Message) } }
    $dosya = Join-Path $VERI ("kusurat-" + (Get-Date -Format 'yyyyMMdd-HHmm') + ".txt"); [IO.File]::WriteAllText($dosya, $c.ToString(), [Text.Encoding]::UTF8)
    $a = Ayar; $tek = if ($a.teknik_alici) { $a.teknik_alici } else { @($a.alicilar)[0] }
    Eposta @($tek) ($a.kafe + ' · PanCafe küsuratlı tutar kontrolü') "<p>5'in katı olmayan tutarların hangi işlemden geldiği ekte (salt okunur; üye adı yok).</p>" @($dosya)
}
function Uzaktan-Duzelt-20261213 {   # bir kez (Emre isteği 2026-12-14): 13.12 Z kartı 11.130 (fişte GENEL TOPLAM 11.660 − nakit fast satış 530) + 1.500 yevmiye
    $g = '2026-12-13'; $z = Z-Gun $g; $an = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $kayit = [pscustomobject]@{ kayit_zamani = $an; tarih = $g; z_no = $(if ($z) { $z.z_no } else { '' }); internet = ''; gida = ''; toplam = ''; kart = '11130'
        nakit = ''; fis_adedi = ''; kasiyer = $(if ($z -and $z.PSObject.Properties['kasiyer']) { $z.kasiyer } else { '' }); kullanici = 'uzaktan (Emre)'; pc = $env:COMPUTERNAME }
    $kayit | Export-Csv (Join-Path $VERI 'z.csv') -Append -NoTypeInformation -Encoding UTF8
    [pscustomobject]@{ zaman = '2026-12-14 00:08:00'; gun = $g; tur = 'Personel avansı'; tutar = '1500'; aciklama = 'yevmiye, sonradan eklendi'; kasiyer = 'ali alpay'; kullanici = 'uzaktan (Emre)' } |
        Export-Csv (Join-Path $VERI 'masraf.csv') -Append -NoTypeInformation -Encoding UTF8
    $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null
    "gun|$g|uzaktan" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-duzelt.txt')) -Encoding utf8   # düzeltilmiş 13.12 raporu yeniden gitsin
    Log '13.12 uzaktan düzeltme: Z kart 11.130 + 1.500 yevmiye'
}
function Uzaktan-Duzelt-Yevmiye {   # bir kez (Emre 2026-12-14): personel 1.500 yevmiyeyi bugüne (14.12) girdiyse çift sayılmasın: o kayıt 13.12'ye alınır, uzaktan eklenen silinir
    $p = Join-Path $VERI 'masraf.csv'; if (-not (Test-Path $p)) { return }
    $l = @(Import-Csv $p -Encoding UTF8)
    $pers = @($l | Where-Object { $_.gun -eq '2026-12-14' -and [decimal]$_.tutar -eq 1500 -and $_.kullanici -notlike 'uzaktan*' })
    if ($pers.Count) {
        $pers[0].gun = '2026-12-13'; $pers[0].aciklama = (($pers[0].aciklama + ' · 13.12 yevmiyesi, güne göre taşındı').Trim(' ·'))
        $l = @($l | Where-Object { -not ($_.kullanici -like 'uzaktan*' -and $_.gun -eq '2026-12-13' -and [decimal]$_.tutar -eq 1500) })
        $l | Export-Csv $p -NoTypeInformation -Encoding UTF8
        Log ('yevmiye: personelin 14.12 kaydı (' + $pers[0].zaman + ', ' + $pers[0].kasiyer + ') 13.12''ye alındı, uzaktan eklenen silindi')
    } else { Log 'yevmiye: 14.12''de personel kaydı yok, uzaktan eklenen 1.500 kalıyor' }
    $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null
    "gun|2026-12-13|uzaktan" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-yevmiye.txt')) -Encoding utf8
}
function Uzaktan-Yevmiye-Sonra {   # bir kez (Emre 2026-12-14): ali alpay cevabı "sayımdan SONRA aldım" → 1.500 13.12'den çıkar, 14.12 çıkışı olur
    $p = Join-Path $VERI 'masraf.csv'; if (-not (Test-Path $p)) { return }
    $l = @(Import-Csv $p -Encoding UTF8); $n = 0
    foreach ($m in $l) { if ($m.gun -eq '2026-12-13' -and [decimal]$m.tutar -eq 1500) { $m.gun = '2026-12-14'; $m.aciklama = '13.12 gün sonu sayımından sonra alındı (ali alpay cevabı)'; $n++ } }
    if ($n) { $l | Export-Csv $p -NoTypeInformation -Encoding UTF8 }
    Log ("yevmiye sonra: $n kayıt 14.12'ye alındı")
    $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null
    "gun|2026-12-13|uzaktan" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-yevmiye2.txt')) -Encoding utf8
}
function Uzaktan-Devir-1412 {   # bir kez: devir düzeltmesiyle 14.12 raporunu yeniden gönder
    $ist = Join-Path $VERI 'istek'; New-Item -ItemType Directory -Force $ist | Out-Null
    "gun|2026-12-14|uzaktan" | Out-File (Join-Path $ist ((Get-Date -Format 'yyyyMMddHHmmss') + '-devir.txt')) -Encoding utf8
}
function Mesaj-Kucul-Kontrol {   # bir kez, salt okunur (Emre 2026-12-17): Data\messages.msg 15.12'de küçüldü → son 4 günün yedek sürümleri + küçülme kaydı teknik alıcıya
    $cik = Join-Path $VERI ('mesaj-kontrol-' + (Get-Date -Format 'yyyyMMdd-HHmm')); New-Item -ItemType Directory -Force $cik | Out-Null
    $c = New-Object Text.StringBuilder; function K($m) { [void]$c.AppendLine($m) }
    K ("messages.msg sürümleri · " + (Get-Date -Format s) + " · " + $env:COMPUTERNAME)
    $kucul = Join-Path $VERI 'kuculme.txt'; if (Test-Path $kucul) { K "`n== kuculme.txt =="; Get-Content $kucul -Encoding UTF8 | ForEach-Object { K $_ } }
    $sinir = (Get-Date).AddDays(-4).ToString('yyyyMMdd'); $ekler = @()
    K "`n== yedek sürümleri (klasör, boyut) =="
    Get-ChildItem (Join-Path $VERI 'yedek') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{8}-\d{2}$' -and $_.Name.Substring(0, 8) -ge $sinir } | Sort-Object Name | ForEach-Object {
        Get-ChildItem $_.FullName -Recurse -File -Filter 'messages.msg*.gz' -ErrorAction SilentlyContinue | ForEach-Object {
            $dk = $_.Directory.FullName.Substring((Join-Path $VERI 'yedek').Length).TrimStart('\').Split('\')[0]
            $hedef = Join-Path $cik ($dk + '-' + $_.BaseName)
            $gz = New-Object IO.Compression.GZipStream([IO.File]::OpenRead($_.FullName), [IO.Compression.CompressionMode]::Decompress)
            try { $o = [IO.File]::Create($hedef); try { $gz.CopyTo($o) } finally { $o.Close() } } finally { $gz.Close() }
            K ("{0}  {1:N0} bayt" -f $dk, (Get-Item $hedef).Length); $ekler += $hedef
        }
    }
    $k = PanCafe-Klasor
    if ($k) { $m = Get-ChildItem (Join-Path $k 'Data') -Recurse -File -Filter 'messages.msg' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($m) { $hedef = Join-Path $cik 'simdi-messages.msg'; $fs = Dosya-Ac $m.FullName; try { $o = [IO.File]::Create($hedef); try { $fs.CopyTo($o) } finally { $o.Close() } } finally { $fs.Close() }
            K ("şimdiki  {0:N0} bayt, son yazma {1:s}" -f (Get-Item $hedef).Length, $m.LastWriteTime); $ekler += $hedef } }
    $ozet = Join-Path $cik 'ozet.txt'; [IO.File]::WriteAllText($ozet, $c.ToString(), [Text.Encoding]::UTF8)
    $zip = $cik + '.zip'; Compress-Archive -Path (@($ozet) + $ekler) -DestinationPath $zip -Force
    $a = Ayar; $tek = if ($a.teknik_alici) { $a.teknik_alici } else { @($a.alicilar)[0] }
    Eposta @($tek) ($a.kafe + ' · messages.msg küçülme kontrolü') "<p>messages.msg yedek sürümleri ve küçülme kaydı ekte (salt okunur).</p>" @($zip)
}
function Kesif {
    $c = New-Object Text.StringBuilder
    function K($m) { [void]$c.AppendLine($m) }
    K ("Keşif · " + (Get-Date) + " · " + $env:COMPUTERNAME + " · " + [Environment]::OSVersion.VersionString + " · PS " + $PSVersionTable.PSVersion)
    $k = PanCafe-Klasor; K ("PanCafe klasörü: " + $k)
    K "`n== Süreçler =="
    Get-Process | Where-Object { $_.ProcessName -match 'pnc|pan' } | ForEach-Object { K ("{0} pid={1} {2}" -f $_.ProcessName, $_.Id, $_.Path) }
    if ($k) {
        K "`n== Dosyalar (en büyük 300) =="
        Get-ChildItem $k -Recurse -File -ErrorAction SilentlyContinue | Sort-Object Length -Descending | Select-Object -First 300 |
            ForEach-Object { K ("{0,12:N0}  {1:yyyy-MM-dd HH:mm}  {2}" -f $_.Length, $_.LastWriteTime, $_.FullName.Substring($k.Length)) }
        K "`n== Veri dosyası imzaları (ilk 32 bayt) =="
        Get-ChildItem $k -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.FullName -notmatch $ATLA } | Select-Object -First 80 | ForEach-Object {
            try { $fs = [IO.File]::Open($_.FullName, 'Open', 'Read', 'ReadWrite,Delete'); $b = New-Object byte[] 32; $n = $fs.Read($b, 0, 32); $fs.Close()
                  $asc = -join ($b[0..($n - 1)] | ForEach-Object { if ($_ -ge 32 -and $_ -lt 127) { [char]$_ } else { '.' } })
                  K ("{0}`n    {1}  {2}" -f $_.FullName.Substring($k.Length), (($b[0..($n - 1)] | ForEach-Object { $_.ToString('X2') }) -join ' '), $asc) } catch { K ($_.FullName + ' okunamadı') }
        }
        K "`n== Yapılandırma dosyaları (ini/xml/config/json, ilk 60 satır; şifre satırları gizli) =="
        Get-ChildItem $k -Recurse -File -Include *.ini, *.xml, *.config, *.json, *.cfg -ErrorAction SilentlyContinue | Where-Object { $_.Length -lt 200KB } | Select-Object -First 15 | ForEach-Object {
            K ("--- " + $_.FullName.Substring($k.Length))
            Get-Content $_.FullName -TotalCount 60 -ErrorAction SilentlyContinue | ForEach-Object { if ($_ -match '(?i)pass|şifre|sifre|pwd|key|token') { K '    [gizlendi]' } else { K ('    ' + $_) } }
        }
        K "`n== PanCafe sürecinin yüklediği kitaplıklar =="
        Get-Process | Where-Object { $_.ProcessName -match '^pnc' } | ForEach-Object { $p = $_; try { $p.Modules | Where-Object { $_.FileName -notmatch '\\Windows\\' } | ForEach-Object { K ($p.ProcessName + ': ' + $_.FileName) } } catch { K ($p.ProcessName + ': modüller okunamadı') } }
    }
    K "`n== Veritabanı servisleri =="
    Get-Service | Where-Object { $_.Name -match 'sql|firebird|mysql|maria|postgres|interbase' } | ForEach-Object { K ("{0} [{1}] {2}" -f $_.Name, $_.Status, $_.DisplayName) }
    K "`n== Kurulu programlar =="
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*' |
        ForEach-Object { Get-ItemProperty $_ -ErrorAction SilentlyContinue } | Where-Object { $_.DisplayName -match 'SQL|Firebird|MySQL|Pan|Access|ODBC|POS|Hugin|Beko|Ingenico|Pavo|Token|Profilo|Vera' } |
        ForEach-Object { K ("{0} {1}" -f $_.DisplayName, $_.DisplayVersion) }
    K "`n== Dinlenen bağlantı noktaları =="
    netstat -ano | Select-String 'LISTENING' | ForEach-Object { K $_.Line.Trim() }
    $dosya = Join-Path $VERI 'kesif.txt'; $c.ToString() | Out-File $dosya -Encoding utf8
    Eposta (Ayar).teknik_alici ((Ayar).kafe + ' · PanCafe keşif sonucu') "<p>Keşif dosyası ekte.</p>" @($dosya)
}

# ---------- akış ----------
try {
    switch ($Islem) {
        'sifre'  { $s = Read-Host 'E-posta uygulama şifresi'; Sifre-Kaydet $s.Replace(' ', ''); 'Kaydedildi.' }
        'kesif'  { Kesif }
        'rapor'  { Gunluk-Rapor $(if ($Arg) { $Arg } else { (Get-Date).AddDays(-1).ToString('yyyy-MM-dd') }) }
        'ay'     { Aylik-Rapor $(if ($Arg) { $Arg } else { (Get-Date).AddMonths(-1).ToString('yyyy-MM') }) }
        'nabiz'  { Nabiz; try { Olay-Topla } catch { Log ("olay: " + $_.Exception.Message) }; try { Istekleri-Isle } catch { Log ("istekler: " + $_.Exception.Message) }; try { Hizli-Bak } catch { } }
        'yedek'  { Bulut-Yedek $(if ($Arg) { $Arg } else { (Get-Date).ToString('yyyy-MM-dd') }) }
        'saatlik' {
            $script:Kilit = New-Object Threading.Mutex($false, 'Global\UgurluKafeSaatlik')
            try { if (-not $script:Kilit.WaitOne(0)) { return } } catch [Threading.AbandonedMutexException] { }
            $yeni = $false
            try { $yeni = [bool](Guncelle) } catch { Log ("güncelleme denetimi: " + $_.Exception.Message) }
            if ($yeni) { $script:Kilit.ReleaseMutex(); $script:Kilit = $null; Yeni-Calisma; return }   # yeni sürüm hemen kendi koduyla çalışsın
            Ek-Kurulum
            # yeni sürüm ilk kez çalışınca teknik alıcıya kısa "çalışıyor" e-postası (yalnız ona, rapor alıcılarına değil)
            if ((Durum 'bildirilen-surum') -ne [string](Surum)) {
                try {
                    $a0 = Ayar; $tek = if ($a0.teknik_alici) { $a0.teknik_alici } else { @($a0.alicilar)[0] }
                    $pcv = [bool](Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^pncserver' })
                    $fbd = if (Durum 'fbkesif2') { 'yapıldı ' + (Durum 'fbkesif2') } else { 'henüz yok (deneme ' + ('0' + (Durum 'fbkesif2-deneme')) + ')' }
                    $hata = if (Test-Path $GUNLUK) { @(Get-Content $GUNLUK -Tail 300 -Encoding UTF8 | Select-Object -Last 6) } else { @() }
                    $h0 = "<div style='font-family:Segoe UI,Arial;font-size:14px'><p>Ajan sürüm <b>" + (Surum) + "</b> " + $env:COMPUTERNAME + " bilgisayarında çalışıyor (" + (Get-Date -Format 'dd.MM.yyyy HH:mm') + ").</p><p>PanCafe sunucusu: " + $(if ($pcv) { 'açık' } else { 'KAPALI' }) + "<br>Firebird keşfi: $fbd<br>Klasör: $KOK</p>" +
                          $(if ($hata.Count) { "<p style='color:#555;font-size:12px'>Son günlük satırları:<br>" + (($hata | ForEach-Object { [Net.WebUtility]::HtmlEncode($_) }) -join '<br>') + "</p>" } else { '' }) + "</div>"
                    Eposta @($tek) ($a0.kafe + ' · sürüm ' + (Surum) + ' çalışıyor') $h0
                    Durum 'bildirilen-surum' ([string](Surum))
                } catch { Log ("sürüm bildirimi: " + $_.Exception.Message) }
            }
            try { Yedek-Al } catch { Log ("yedek: " + $_.Exception.Message) }
            $a = Ayar; $simdi = Get-Date
            if ((Durum 'fbkesif2') -eq '' -and (PanCafe-Klasor)) { try { $s = FB-Kesif; if ($s -eq 'bağlandı' -or (Durum 'fbkesif2-deneme') -eq '2') { Durum 'fbkesif2' ($simdi.ToString('s')) } else { Durum 'fbkesif2-deneme' ([string](1 + [int]('0' + (Durum 'fbkesif2-deneme')))) } } catch { Log ("fb keşif: " + $_.Exception.Message) } }
            if ((Durum 'fbkesif2') -ne '' -and (Durum 'fbornek') -eq '' -and (PanCafe-Klasor)) { try { FB-Ornek; Durum 'fbornek' ($simdi.ToString('s')) } catch { Log ("fb örnek: " + $_.Exception.Message) } }
            if ((Durum 'pcdeneme') -eq '' -and (PanCafe-Klasor)) {   # bir kez: PanCafe okuyucusunun son 3 günlük sonucu yalnız teknik alıcıya
                try {
                    $sat = foreach ($i in 3..1) { $g = $simdi.AddDays(-$i).ToString('yyyy-MM-dd'); $p = PanCafe-Gun $g; $sl = @(PanCafe-Silinenler $g)
                        "<tr><td>$g</td><td align=right>" + $(if ($p) { (TL $p.toplam) + "</td><td align=right>" + (TL $p.bilgisayar) + "</td><td align=right>" + (TL $p.siparis) + "</td><td align=right>" + (TL $p.diger) + "</td><td align=right>" + (TL $p.gider) } else { "—</td><td></td><td></td><td></td><td>" }) + "</td><td>" + (($sl | ForEach-Object { [Net.WebUtility]::HtmlEncode($_) }) -join '<br>') + "</td></tr>" }
                    $a1 = Ayar; $tek = if ($a1.teknik_alici) { $a1.teknik_alici } else { @($a1.alicilar)[0] }
                    Eposta @($tek) ($a1.kafe + ' · PanCafe okuma denemesi') ("<div style='$STIL'><p>PanCafe'den okunan son 3 gün (rapora bu rakamlar girecek):</p><table cellpadding=4 style='border-collapse:collapse'><tr><th>Gün</th><th>Toplam</th><th>Bilgisayar</th><th>Sipariş</th><th>Diğer</th><th>PanCafe gider</th><th>Silinen kayıt</th></tr>" + ($sat -join '') + "</table></div>")
                    Durum 'pcdeneme' ($simdi.ToString('s'))
                } catch { Log ("pancafe deneme: " + $_.Exception.Message) }
            }
            if ((Durum 'gecmis-2026-11') -eq '' -and (PanCafe-Klasor)) {   # bir kez: Kasım 2026 PanCafe gün gün (aylık rapor denemesi için, yalnız teknik alıcıya)
                try {
                    $satir = @(); for ($g = [datetime]'2026-11-01'; $g -lt [datetime]'2026-12-01'; $g = $g.AddDays(1)) {
                        $gs = $g.ToString('yyyy-MM-dd'); $p = PanCafe-Gun $gs; $sl = @(PanCafe-Silinenler $gs); $ia = @(PanCafe-StokIade $gs)
                        $satir += [pscustomobject]@{ gun = $gs; toplam = $(if ($p) { $p.toplam } else { '' }); bilgisayar = $(if ($p) { $p.bilgisayar } else { '' }); siparis = $(if ($p) { $p.siparis } else { '' }); diger = $(if ($p) { $p.diger } else { '' }); pancafe_gider = $(if ($p) { $p.gider } else { '' }); silinen = ($sl -join ' / '); stok_iadesi = (($ia | ForEach-Object { $_.urun + ' x' + $_.adet + ' ' + $_.saat + ' ' + $_.kasiyer }) -join ' / ') }
                    }
                    $csv = Join-Path $VERI 'pancafe-2026-11.csv'; $satir | Export-Csv $csv -NoTypeInformation -Encoding UTF8
                    $a1 = Ayar; $tek = if ($a1.teknik_alici) { $a1.teknik_alici } else { @($a1.alicilar)[0] }
                    Eposta @($tek) ($a1.kafe + ' · Kasım 2026 PanCafe gün gün') "<p>Kasım 2026 PanCafe rakamları ekte (gün gün toplam, silinen kayıt, stok iadesi).</p>" @($csv)
                    Durum 'gecmis-2026-11' ($simdi.ToString('s'))
                } catch { Log ("kasım: " + $_.Exception.Message) }
            }
            if ((Durum 'madenci') -eq '' -and (PanCafe-Klasor)) { try { Madenci-Kontrol; Durum 'madenci' ($simdi.ToString('s')) } catch { Log ("madenci: " + $_.Exception.Message) } }
            if ((Durum 'duzelt-20261213') -eq '') { try { Durum 'duzelt-20261213' ($simdi.ToString('s')); Uzaktan-Duzelt-20261213 } catch { Log ("uzaktan düzeltme: " + $_.Exception.Message) } }
            if ((Durum 'duzelt-20261213') -ne '' -and (Durum 'duzelt-yevmiye') -eq '') { try { Durum 'duzelt-yevmiye' ($simdi.ToString('s')); Uzaktan-Duzelt-Yevmiye } catch { Log ("yevmiye düzeltme: " + $_.Exception.Message) } }
            if ((Durum 'soru-yevmiye') -eq '') { try { Durum 'soru-yevmiye' ($simdi.ToString('s')); [IO.File]::WriteAllText((Join-Path $VERI 'soru.txt'), "yevmiye-1312`nali alpay`n13.12 gecesi (pazar gecesi) saat 00:09'da kasadan 1.500 TL yevmiye aldın.`nBu parayı hangi paradan aldın?`nGün sonu sayımından ÖNCE aldım (sayılan 11.050 TL'nin içinde değildi)`nGün sonu sayımından SONRA aldım (sayılan 11.050 TL'nin içindeydi)", (New-Object Text.UTF8Encoding $true)) } catch { Log ("soru: " + $_.Exception.Message) } }
            if ((Durum 'devir-1412') -eq '') { try { Durum 'devir-1412' ($simdi.ToString('s')); Uzaktan-Devir-1412 } catch { Log ("devir 1412: " + $_.Exception.Message) } }
            if ((Durum 'duzelt-yevmiye') -ne '' -and (Durum 'yevmiye-sonra') -eq '') { try { Durum 'yevmiye-sonra' ($simdi.ToString('s')); Uzaktan-Yevmiye-Sonra } catch { Log ("yevmiye sonra: " + $_.Exception.Message) } }
            if ((Durum 'kusurat') -eq '' -and (PanCafe-Klasor)) { try { Kusurat-Kontrol; Durum 'kusurat' ($simdi.ToString('s')) } catch { Log ("küsurat: " + $_.Exception.Message) } }
            if ((Durum 'mesaj-kucul') -eq '' -and (PanCafe-Klasor)) { try { Durum 'mesaj-kucul' ($simdi.ToString('s')); Mesaj-Kucul-Kontrol } catch { Log ("mesaj küçülme: " + $_.Exception.Message) } }
            if ((Durum 'kesif') -eq '') { try { Kesif; Durum 'kesif' ($simdi.ToString('s')) } catch { Log ("keşif: " + $_.Exception.Message) } }
            $dun = $simdi.AddDays(-1).ToString('yyyy-MM-dd')
            if ($simdi.Hour -ge [int]$a.rapor_saati -and (Durum 'gunluk') -ne $dun) {
                try { Bulut-Yedek $dun } catch { Log ("bulut yedeği: " + $_.Exception.Message) }   # önce yedek: rapor "son yedek" satırını güncel gösterir
                Gunluk-Rapor $dun; Durum 'gunluk' $dun
            }
            # disk dolmak üzereyse günde bir anında uyarı
            $dolu = @(Diskler | Where-Object { $_.oran -lt 10 -or $_.bos_gb -lt 5 })
            if ($dolu.Count -and (Durum 'disk-uyari') -ne $simdi.ToString('yyyy-MM-dd')) {
                Eposta $a.alicilar ($a.kafe + ' · UYARI disk dolmak üzere') ("<p style='font-family:Segoe UI'>" + (($dolu | ForEach-Object { "Disk " + $_.ad + ": " + ([decimal]$_.bos_gb).ToString('N1', [Globalization.CultureInfo]::GetCultureInfo('tr-TR')) + " GB boş (%" + $_.oran + ")" }) -join '<br>') + "</p>")
                Durum 'disk-uyari' ($simdi.ToString('yyyy-MM-dd'))
            }
            $gecenAy = $simdi.AddMonths(-1).ToString('yyyy-MM')
            if ($simdi.Hour -ge [int]$a.rapor_saati -and (Durum 'aylik') -ne $gecenAy) { Aylik-Rapor $gecenAy; Durum 'aylik' $gecenAy }
            Durum 'son-calisma' ($simdi.ToString('s'))
        }
    }
} catch { Log ("HATA [" + $Islem + "] " + $_.Exception.Message); throw } finally { VSS-Birak; if ($script:Kilit) { try { $script:Kilit.ReleaseMutex() } catch { } } }
