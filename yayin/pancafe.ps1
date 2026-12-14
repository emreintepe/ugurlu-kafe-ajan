# PanCafe okuyucu (Firebird USDB.DAT, anlık kopyadan, salt okunur). Keşif: kesif/sonuc/fb-ornek-20261213-1613.txt
# KASAHAR = PanCafe kasa hareketleri. GELIRGIDER 0 = gelir, 1 = gider. ISLEM 1 = bilgisayar (süre) ücreti, 2 = sipariş (kafeterya),
#   diğerleri (4 vb.) küçük gelirler, 5 = sıfır tutarlı kayıtlar (stok sayımı vb.), 6 = gider. PAYMENTTYPE 0 = nakit (kafede hep 0).
# Gün = takvim günü (Z gece 00:00 sonrası o güne kadar olanı kapatır).
# Silinen kayıt: PanCafe her kayda sırayla numara verir (GEN_*_ID). Numara boşluğu = o kayıt sonradan silinmiş.

function FB-Satirlar($sql) {   # isql çıktısından veri satırları (boşlukla ayrılmış alanlar; başlık / çizgi atlanır)
    $o = FB-Sorgu $sql
    $liste = New-Object System.Collections.Generic.List[object]   # tek satırda da satır dizisi kalsın (PowerShell tek öğeyi açar)
    foreach ($x in ($o -split "`r?`n")) { if ($x -match '^\s*-?\d') { $liste.Add([string[]](($x.Trim()) -split '\s+')) } }
    return , $liste.ToArray()
}
function Ondalik($s) { if ($s -eq '<null>' -or -not $s) { return [decimal]0 }; [decimal]::Parse($s, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture) }

function PanCafe-Gun($tarih) {
    if (-not (PanCafe-Klasor) -or -not (FB-Isql)) { return $null }
    $ert = ([datetime]::ParseExact($tarih, 'yyyy-MM-dd', $null)).AddDays(1).ToString('yyyy-MM-dd')
    $r = [ordered]@{ toplam = [decimal]0; bilgisayar = [decimal]0; siparis = [decimal]0; diger = [decimal]0; nakit = [decimal]0; kart = [decimal]0; gider = [decimal]0; iskonto = [decimal]0; adet = 0 }
    foreach ($s in (FB-Satirlar "SELECT ISLEM, GELIRGIDER, PAYMENTTYPE, COUNT(*), SUM(PRICE) FROM KASAHAR WHERE TARIH >= '$tarih' AND TARIH < '$ert' GROUP BY 1,2,3;")) {
        $islem = [int]$s[0]; $gg = [int]$s[1]; $odeme = [int]$s[2]; $adet = [int]$s[3]; $tutar = Ondalik $s[4]
        if ($gg -eq 1) { $r.gider += $tutar; continue }
        $r.toplam += $tutar; $r.adet += $adet
        if ($islem -eq 1) { $r.bilgisayar += $tutar } elseif ($islem -eq 2) { $r.siparis += $tutar } else { $r.diger += $tutar }
        if ($odeme -eq 0) { $r.nakit += $tutar } else { $r.kart += $tutar }
    }
    foreach ($s in (FB-Satirlar "SELECT COUNT(*), SUM(DISCOUNTPRICE) FROM SESSIONS WHERE ENDPOINT >= '$tarih' AND ENDPOINT < '$ert';")) { $r.iskonto = Ondalik $s[1] }
    if ($r.adet -eq 0) { return $null }     # o gün hiç kayıt yok (kapalı ya da veri okunamadı)
    return [pscustomobject]$r
}

function PanCafe-Gelir($tarih, $son) {   # günün 00:00'ından $son anına kadar PanCafe geliri (vardiya hesabı için); okunamazsa $null
    if (-not (PanCafe-Klasor) -or -not (FB-Isql)) { return $null }
    $t = 0; $var = $false
    foreach ($s in (FB-Satirlar "SELECT COUNT(*), SUM(PRICE) FROM KASAHAR WHERE GELIRGIDER <> 1 AND TARIH >= '$tarih' AND TARIH < '$son';")) { $var = $true; $t = Ondalik $s[1] }
    if (-not $var) { return $null }; return [decimal]$t
}

function PanCafe-Silinenler($tarih) {
    if (-not (PanCafe-Klasor) -or -not (FB-Isql)) { return @() }
    $ert = ([datetime]::ParseExact($tarih, 'yyyy-MM-dd', $null)).AddDays(1).ToString('yyyy-MM-dd')
    $sonuc = @()
    foreach ($tb in @(@('KASAHAR', 'TARIH', 'kasa hareketi'), @('SESSIONS', 'ENDPOINT', 'bilgisayar oturumu'), @('STOKHAR', 'TARIH', 'stok hareketi'))) {
        $tab = $tb[0]; $alan = $tb[1]; $ad = $tb[2]
        # o günün bir kaydından sonra numara boşluğu var mı (sonraki mevcut numaraya kadar kaç numara eksik)
        $sql = "SELECT a.ID, (SELECT MIN(b.ID) FROM $tab b WHERE b.ID > a.ID) - a.ID - 1, CAST(a.$alan AS TIME) FROM $tab a WHERE a.$alan >= '$tarih' AND a.$alan < '$ert' AND a.ID < (SELECT MAX(ID) FROM $tab) AND NOT EXISTS (SELECT 1 FROM $tab c WHERE c.ID = a.ID + 1);"
        foreach ($s in (FB-Satirlar $sql)) {
            $n = [int]$s[1]; $saat = ($s[2] -split '\.')[0]; if ($saat.Length -ge 5) { $saat = $saat.Substring(0, 5) }
            if ($n -gt 0) { $sonuc += ("{0} {1} silinmiş ({2} kaydından hemen sonra, kayıt no {3})" -f $n, $ad, $saat, ([int64]$s[0] + 1)) }
        }
    }
    return $sonuc
}

function PanCafe-StokIade($tarih) {   # o günün "Stok iadesi" kayıtları: stok elle düşülmüş (kasaya etkisi yok ama stok kaybını örtebilir)
    if (-not (PanCafe-Klasor) -or -not (FB-Isql)) { return @() }
    $ert = ([datetime]::ParseExact($tarih, 'yyyy-MM-dd', $null)).AddDays(1).ToString('yyyy-MM-dd')
    $sql = "SELECT CAST(k.TARIH AS TIME) || '|' || COALESCE(k.ADMINNAME, '') || '|' || COALESCE(k.NOTE, '') || '|' || COALESCE((SELECT FIRST 1 CAST(s.SCOUNT AS VARCHAR(12)) FROM STOKHAR s WHERE s.TARIH BETWEEN k.TARIH - 0.00005 AND k.TARIH + 0.00005 AND k.NOTE CONTAINING s.SNAME), '') FROM KASAHAR k WHERE k.ISLEM = 5 AND k.NOTE STARTING WITH 'Stok iade' AND k.TARIH >= '$tarih' AND k.TARIH < '$ert' ORDER BY k.TARIH;"
    $o = FB-Sorgu $sql
    $liste = @()
    foreach ($x in ($o -split "`r?`n")) {
        if ($x -notmatch '^\s*\d{1,2}:\d{2}.*\|') { continue }
        $p = $x.Trim() -split '\|', 4
        $urun = if ($p[2] -match '\((.*)\)') { $Matches[1] } else { $p[2] }
        $liste += [pscustomobject]@{ saat = $p[0].Substring(0, 5); kasiyer = $p[1].Trim(); urun = $urun.Trim(); adet = $p[3].Trim() }
    }
    return $liste
}