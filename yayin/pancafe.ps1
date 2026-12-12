# PanCafe okuyucu. Keşif sonucu gelince bu dosya güncellemeyle değişir.
# PanCafe-Gun: o günün özetini döndürür ya da $null (henüz okunmuyor).
#   [pscustomobject]@{ toplam; bilgisayar; siparis; nakit; kart; iskonto }
# PanCafe-Silinenler: o gün silinen / sonradan değiştirilen kayıtların kısa açıklamaları (dizi).
function PanCafe-Gun($tarih) { return $null }
function PanCafe-Silinenler($tarih) { return @() }
