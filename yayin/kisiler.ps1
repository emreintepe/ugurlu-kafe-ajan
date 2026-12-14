# Kasiyer listesi: veri\kasiyerler.txt (her satır bir kişi). Z ve kasa ekranları adı yalnız bu listeden seçtirir.
# Dosya yoksa ilk açılışta daha önce girilmiş adlardan kurulur; "alialpay" / "Ali Alpay" gibi yazım farkları tek ada iner.
# Listede olmayan kişi "+ Yeni kişi…" ile bir kez eklenir.
$global:YENI_KISI = '+ Yeni kişi…'
function Kisi-Anahtar($s) { (([string]$s).ToLower([Globalization.CultureInfo]::GetCultureInfo('tr-TR')) -replace '\s', '').Replace('ı', 'i') }
function Kisi-Bul($liste, $ad) { $k = Kisi-Anahtar $ad; foreach ($x in $liste) { if ((Kisi-Anahtar $x) -eq $k) { return $x } }; return $null }
function Kisi-Listesi($veri) {
    $p = Join-Path $veri 'kasiyerler.txt'
    if (Test-Path $p) { return @(Get-Content $p -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    $adlar = @(foreach ($ad in 'z.csv', 'sayim.csv', 'masraf.csv') { $c = Join-Path $veri $ad; if (Test-Path $c) { Import-Csv $c -Encoding UTF8 | ForEach-Object { if ($_.PSObject.Properties['kasiyer'] -and $_.kasiyer.Trim()) { $_.kasiyer.Trim() } } } })
    $tek = @{}
    foreach ($a in $adlar) {      # aynı kişinin yazımlarından boşluklu olanı tut ("ali alpay" > "alialpay")
        $k = Kisi-Anahtar $a; if (-not $tek.ContainsKey($k) -or ($a.Split(' ').Count -gt $tek[$k].Split(' ').Count)) { $tek[$k] = $a }
    }
    $l = @($tek.Values | Sort-Object)
    if ($l.Count) { try { New-Item -ItemType Directory -Force $veri | Out-Null; Set-Content $p $l -Encoding UTF8 } catch { } }
    return $l
}
function Kisi-Sor {               # yeni kişinin adı (iptal → '')
    $f = New-Object Windows.Forms.Form; $f.Text = 'Yeni kişi'; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.ClientSize = New-Object Drawing.Size(320, 120); $f.Font = New-Object Drawing.Font('Segoe UI', 11); $f.TopMost = $true
    $l = New-Object Windows.Forms.Label; $l.Text = 'Ad soyad:'; $l.Location = New-Object Drawing.Point(12, 16); $l.AutoSize = $true; $f.Controls.Add($l)
    $t = New-Object Windows.Forms.TextBox; $t.Location = New-Object Drawing.Point(100, 13); $t.Width = 205; $f.Controls.Add($t)
    $b = New-Object Windows.Forms.Button; $b.Text = 'Ekle'; $b.Location = New-Object Drawing.Point(100, 60); $b.Size = New-Object Drawing.Size(205, 40); $b.DialogResult = 'OK'; $f.Controls.Add($b)
    $f.AcceptButton = $b; $f.Add_Shown({ $t.Focus() })
    if ($f.ShowDialog() -eq 'OK') { return (($t.Text.Trim() -replace '\s+', ' ')) } else { return '' }
}
function Kisi-Kutusu($kutu, $veri, $varsayilan = '') {   # ComboBox'ı yalnız-listeden-seçilir yapar
    $kutu.DropDownStyle = 'DropDownList'; $kutu.Items.Clear()
    $l = @(Kisi-Listesi $veri); if ($l.Count) { [void]$kutu.Items.AddRange([object[]]$l) }; [void]$kutu.Items.Add($global:YENI_KISI)
    $v = if ($varsayilan) { Kisi-Bul $l $varsayilan } else { $null }; if ($v) { $kutu.SelectedItem = $v }
    $global:KISI_VERI = $veri    # Tag'e dokunma: ekranlar Enter sırası için kullanıyor
    $kutu.Add_SelectionChangeCommitted({ param($s, $e)
        if ([string]$s.SelectedItem -ne $global:YENI_KISI) { return }
        $ad = Kisi-Sor; $liste = @($s.Items | Where-Object { $_ -ne $global:YENI_KISI })
        if (-not $ad) { $s.SelectedIndex = -1; return }
        $var = Kisi-Bul $liste $ad
        if (-not $var) {
            try { Add-Content (Join-Path $global:KISI_VERI 'kasiyerler.txt') $ad -Encoding UTF8 } catch { }
            $s.Items.Insert($s.Items.Count - 1, $ad); $var = $ad
        }
        $s.SelectedItem = $var
    })
}
