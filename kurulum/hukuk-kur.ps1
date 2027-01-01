# Türk hukuku araçları (Gemini Antigravity ve ChatGPT masaüstü, Windows): kurulum ve onarım.
# Tekrar tekrar çalıştırılabilir; her seferinde araçları günceller ve ayarları yeniden yazar.
# Çalıştırma: powershell -ExecutionPolicy Bypass -File hukuk-kur.ps1 [gemini|chatgpt|hepsi]
# Seçim hatırlanır: seçenek verilmezse daha önce kurulan uygulamalar onarılır, ilk kurulumda Gemini kurulur.
param([string]$Uygulama = '')
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$env:PYTHONIOENCODING = 'utf-8'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

$EvDizin = $HOME
$EV = Join-Path $EvDizin '.hukuk-araclari'
$SECIM = Join-Path $EV 'uygulamalar'
$BECERILER = Join-Path $EV 'beceriler'
$BASLA = '<!-- hukuk-kurallari:basla -->'
$BITIR = '<!-- hukuk-kurallari:bitir -->'
$env:Path = (Join-Path $EvDizin '.local\bin') + ';' + $env:Path

function Hata($ileti) {
  Write-Host ''
  Write-Host "HATA: $ileti"
  Write-Host "Bu pencerenin ekran görüntüsünü Gökalp'e gönder."
  Read-Host 'Kapatmak için Enter' | Out-Null
  exit 1
}

# Dosyayı UTF-8 (BOM'suz) ve LF satır sonlarıyla yazar.
function Yaz($yol, $metin) {
  $klasor = Split-Path -Parent $yol
  if (-not (Test-Path $klasor)) { New-Item -ItemType Directory -Force -Path $klasor | Out-Null }
  $metin = $metin -replace "`r`n", "`n"
  [IO.File]::WriteAllText($yol, $metin, (New-Object Text.UTF8Encoding $false))
}

# Hangi uygulamalara kurulacak: verilen seçenek, daha önce kurulanlara eklenir.
if (@('', 'gemini', 'chatgpt', 'hepsi') -notcontains $Uygulama) { Hata "Bilinmeyen seçenek: $Uygulama (gemini, chatgpt ya da hepsi yaz)." }
$GEMINI = @('gemini', 'hepsi') -contains $Uygulama
$CHATGPT = @('chatgpt', 'hepsi') -contains $Uygulama
if (Test-Path $SECIM) {
  $onceki = @(Get-Content $SECIM)
  if ($onceki -contains 'gemini') { $GEMINI = $true }
  if ($onceki -contains 'chatgpt') { $CHATGPT = $true }
} elseif (Test-Path (Join-Path $EV 'docx_yaz.py')) {
  $GEMINI = $true   # seçim dosyasından önceki kurulumların hepsi Gemini'ydi
}
if (-not ($GEMINI -or $CHATGPT)) { $GEMINI = $true }
$kurulan = @()
if ($GEMINI) { $kurulan += 'gemini' }
if ($CHATGPT) { $kurulan += 'chatgpt' }
Yaz $SECIM (($kurulan -join "`n") + "`n")

Write-Host '1/5  uv kontrol ediliyor...'
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
  try { Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression }
  catch { Hata 'uv kurulamadı (internet bağlantısını kontrol et).' }
}
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) { Hata 'uv kuruldu ama bulunamadı.' }

Write-Host '2/5  Araçlar kuruluyor / güncelleniyor...'
# İçtihat aracı kendi kopyamızdan (fork) kurulur: emsal araması ve daire/tarih/sıralama süzgeçleri oradadır.
$ICTIHAT = 'turk-hukuku-ictihat-mcp @ https://github.com/gklpcsgn/turk-hukuku-ictihat-mcp/archive/refs/heads/main.zip'
uv tool install --force --reinstall --refresh $ICTIHAT
if ($LASTEXITCODE -ne 0) { Hata 'İçtihat aracı kurulamadı.' }
uv tool install --upgrade turk-hukuku-mevzuat-mcp
if ($LASTEXITCODE -ne 0) { Hata 'Mevzuat aracı kurulamadı.' }
$BIN = (uv tool dir --bin | Select-Object -First 1)
if (-not $BIN) { $BIN = Join-Path $EvDizin '.local\bin' }
$BIN = $BIN.Trim()
$ARAC1 = Join-Path $BIN 'turk-hukuku-ictihat.exe'
$ARAC2 = Join-Path $BIN 'turk-hukuku-mevzuat.exe'
if (-not (Test-Path $ARAC1)) { Hata "İçtihat aracı beklenen yerde değil: $BIN" }
if (-not (Test-Path $ARAC2)) { Hata "Mevzuat aracı beklenen yerde değil: $BIN" }

Write-Host '3/5  Kurallar, beceriler ve Word yazıcı yazılıyor...'
Yaz (Join-Path $EV 'docx_yaz.py') @'
"""Sade işaretli metni yalın bir Word (.docx) dosyasına yazar. Ek kitaplık gerektirmez.

Kullanım: python docx_yaz.py taslak.txt cikti.docx

İşaretler (satır başında):
  "# "   ortalanmış kalın satır (mahkeme adı)
  "## "  kalın başlık (KONU, AÇIKLAMALAR, SONUÇ VE İSTEM)
  "> "   alıntı (girintili, italik)
  "-> "  sağa yaslı satır (tarih, imza)
  diğer  iki yana yaslı paragraf; **kalın** satır içinde kullanılabilir
Tablo, dipnot, üstbilgi ve resim üretmez; bunlar UDF'ye çevrilirken bozulur.
"""
import re
import sys
import zipfile
from xml.sax.saxutils import escape

YAZI_TIPI = "Times New Roman"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

TURLER = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.wordprocessingml.document.main+xml"/></Types>')
ILISKILER = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
             'relationships/officeDocument" Target="word/document.xml"/></Relationships>')


def _parcalar(metin, kalin=False, italik=False):
    xml = []
    for i, parca in enumerate(re.split(r"\*\*(.+?)\*\*", metin)):
        if not parca:
            continue
        ozellik = f'<w:rFonts w:ascii="{YAZI_TIPI}" w:hAnsi="{YAZI_TIPI}" w:cs="{YAZI_TIPI}"/>'
        if kalin or i % 2 == 1:
            ozellik += "<w:b/>"
        if italik:
            ozellik += "<w:i/>"
        ozellik += '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        xml.append(f'<w:r><w:rPr>{ozellik}</w:rPr><w:t xml:space="preserve">{escape(parca)}</w:t></w:r>')
    return "".join(xml)


def _paragraf(satir):
    hiza, sonra, once, girinti, kalin, italik, metin = "both", 120, 0, 0, False, False, satir
    if satir.startswith("## "):
        hiza, once, kalin, metin = "left", 120, True, satir[3:]
    elif satir.startswith("# "):
        hiza, sonra, kalin, metin = "center", 240, True, satir[2:]
    elif satir.startswith("-> "):
        hiza, metin = "right", satir[3:]
    elif satir.startswith("> "):
        girinti, italik, metin = 567, True, satir[2:]
    bicim = (f'<w:spacing w:before="{once}" w:after="{sonra}" w:line="276" w:lineRule="auto"/>'
             f'<w:ind w:left="{girinti}"/><w:jc w:val="{hiza}"/>')
    return f"<w:p><w:pPr>{bicim}</w:pPr>{_parcalar(metin, kalin, italik)}</w:p>"


def cevir(girdi, cikti):
    with open(girdi, encoding="utf-8") as f:
        satirlar = [s.strip() for s in f.read().splitlines()]
    govde = "".join(_paragraf(s) for s in satirlar if s)
    sayfa = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
             '<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" '
             'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
    belge = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             f'<w:document xmlns:w="{W}"><w:body>{govde}{sayfa}</w:body></w:document>')
    with zipfile.ZipFile(cikti, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", TURLER)
        z.writestr("_rels/.rels", ILISKILER)
        z.writestr("word/document.xml", belge)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Kullanım: python docx_yaz.py taslak.txt cikti.docx")
    cevir(sys.argv[1], sys.argv[2])
    print(f"Yazıldı: {sys.argv[2]}")
'@

# Word yazıcı için kısa komut: içtihat aracıyla gelen Python'u kullanır, internet ve ek paket gerektirmez.
$PY = $null
$AracDizin = (uv tool dir | Select-Object -First 1)
if ($AracDizin) {
  $aday = Join-Path $AracDizin.Trim() 'turk-hukuku-ictihat-mcp\Scripts\python.exe'
  if (Test-Path $aday) { $PY = $aday }
}
if (-not $PY) {
  $bulunan = Get-Command python -ErrorAction SilentlyContinue
  if ($bulunan -and $bulunan.Source -notlike '*WindowsApps*') { $PY = $bulunan.Source }
}
if ($PY) {
  # Kullanıcı adında Türkçe harf olabilir: yol %USERPROFILE% ile yazılır, kod sayfası UTF-8 yapılır.
  if ($PY.StartsWith($EvDizin, [StringComparison]::OrdinalIgnoreCase)) { $PY = '%USERPROFILE%' + $PY.Substring($EvDizin.Length) }
  $cmd = "@echo off`r`nchcp 65001 >nul`r`nset PYTHONIOENCODING=utf-8`r`n`"$PY`" `"%~dp0docx_yaz.py`" %*`r`n"
  [IO.File]::WriteAllText((Join-Path $EV 'word-yaz.cmd'), $cmd, (New-Object Text.UTF8Encoding $false))
} else {
  Write-Host '     UYARI: Python bulunamadı; Word çıktısı çalışmayacak.'
}

$kurallar = @'
# Türk hukuku araştırma kuralları

## Araç kullanımı
- Yargı kararı gereken her soruda `ictihat_ara` ve `karar_getir` araçlarını kullan. Karar künyesini (daire, esas/karar no, tarih) yalnızca araç çıktısından al; hafızadan ya da web aramasından yazma.
- Kanun maddesi gereken her soruda `madde_getir` ile güncel metni getir; madde metnini hafızadan yazma. `kanun_metni_getir` aracını yalnızca kullanıcı kanunun tamamını isterse çağır.
- Bir usul kurumuna, dava türüne ya da süreye dayanmadan önce dayandığı maddeyi `madde_getir` ile getir ve yürürlükte olduğunu kontrol et. Madde mülga ya da değişmişse bunu söyle ve güncel düzenlemeye göre yaz.
- Aramayı en az iki farklı ifadeyle yap (eş anlamlılar, eski ve yeni terimler: "ihtiyaç" / "gereksinim"). Tam ifade için çift tırnak kullan. Adli yargıda Yargıtay kararları için mahkeme="yargitay", bölge adliye ve ilk derece kararları için mahkeme="emsal" kullan.
- `ictihat_ara` süzgeçleri: daire ("HGK", "CGK", "3. HD"), baslangic ve bitis (karar tarihi; "2021" ya da "2021-03-15"), sirala ("yeni": en yeni önce). Sıralama verilmezse sonuçlar tarih sırasıyla gelmez.
- `karar_getir` çağrısında, o kararı bulduğun aramadaki mahkeme değerini aynen ver.
- Bir soruda en çok 8 arama yap, en çok 12 kararın tam metnini getir. Bu sınır kapsamli-arastirma, atif-kontrol ve ceza-savunma becerilerinde geçerli değildir; orada becerinin kendi sınırları uygulanır.

## Kararlara dayanma
- Bir kararı özetlemeden ya da ondan sonuç çıkarmadan önce `karar_getir` ile tam metnini oku.
- Bir karara bağladığın her sonuç için karar metninden o sonucu taşıyan cümleyi tırnak içinde aynen aktar. Aktaramıyorsan o sonucu karara bağlama. Kendi örneğini ya da yorumunu ayrı cümlede, "Değerlendirmem:" diye başlatarak yaz.
- Bir kararı dayanak gösterirken, ilgili tespitin hükmün dayandığı asıl gerekçe mi yoksa yeri gelmişken yapılmış bir yan açıklama mı olduğunu belirt.
- Künyeyi şu biçimde yaz: "Yargıtay 3. HD, E. 2025/2741, K. 2025/5408, T. 18.11.2025". Kurullar için HGK, CGK, İBBGK, İDDK, VDDK kısaltmalarını kullan. Her kararın yanında araçtan gelen `kaynak` bağlantısını ver.
- Yargıtay ve Danıştay dairelerinin güncel iş bölümünü hafızadan yazma; yalnızca karar metninde yazanı aktar.
- Eski kararlarda içtihadın değişmiş olabileceğini not et. "Yerleşik içtihat" ifadesini yalnızca aynı yönde birden çok karar ya da İçtihadı Birleştirme / Genel Kurul kararı varsa kullan.

## Sonuç çıkmazsa ya da araç hata verirse
- Arama sonuç vermezse bunu açıkça söyle; karar uydurma. Sonuç çıkmaması karar olmadığını göstermez; yalnızca yayımlanmış kararlar taranabiliyor.
- Araç erişimin durdurulduğunu bildirirse (captcha, 403, 429) hemen yeniden deneme. Aracın bildirdiği süre kadar, süre bildirmediyse iki dakika bekle (terminalde bekleme komutuyla: macOS'ta `sleep 120`, Windows'ta `Start-Sleep 120`), sonra kaldığın aramadan devam et. Beklerken kullanıcıya bir cümleyle haber ver.
- Bekledikten sonra araç yine durursa bir daha deneme. Eksik kalan kısmı yazma ve yanıtın en başında hangi aramaların yapılamadığını açıkça söyle; kullanıcıya birkaç dakika sonra "aramayı tamamla" yazmasını öner.
- Hukuki sorularda web araması yapma. Kanun metni yalnızca `madde_getir`, yargı kararı yalnızca `ictihat_ara` ve `karar_getir` ile alınır; avukat siteleri, haber siteleri ve bloglardaki bilgiyi yanıta koyma. Araç çalışmadığında da bu geçerlidir: eksik kalan bölümü web'den ya da hafızadan tamamlama. Web aramasını yalnızca kullanıcı açıkça isterse yap ve o kısmı "web kaynağı, teyit edilmedi" diye işaretle.
'@

Yaz (Join-Path $BECERILER 'emsal-arastirma\SKILL.md') @'
---
name: emsal-arastirma
description: Türk hukukunda bir hukuki sorun için emsal yargı kararı araştırır; künyeli, resmî bağlantılı araştırma notu hazırlar. Kullanıcı şu ifadeleri kullandığında devreye girer - emsal karar, emsal araştır, içtihat araştırması, bu konuda karar bul, Yargıtay ne diyor, Danıştay, BAM, istinaf, AYM kararı. Yalnızca kanun maddesi metni sorulduğunda kullanma. Kullanıcı kapsamlı araştırma ya da tüm kararları isterse kapsamli-arastirma becerisini kullan.
---

# Emsal karar araştırması

Aşağıdaki adımları sırayla uygula. Genel kurallar (araç kullanımı, alıntı, künye biçimi, hata durumu) burada da geçerlidir.

## 1. Sorunu belirle
- Hukuki sorunu tek cümleyle yaz.
- İlgili kanun maddelerini `madde_getir` ile getir (kanun adını bilmiyorsan önce `mevzuat_ara`).
- Uyuşmazlığın hangi yargı koluna girdiğini belirle: adli yargı (`yargitay`; bölge adliye mahkemesi kararları için `emsal`), idari yargı (`idari`), anayasa yargısı (`anayasa`, `norm`).
- Yargı kolu ya da olayın belirleyici unsuru belli değilse aramadan önce tek bir soru sor; diğer durumlarda sormadan ara.

## 2. Ara
Her aramada adet=50 iste; sonuç listesi yalnızca künye içerir. Adli yargıda şu aramaları sırayla yap (ceza konusunda "HGK" yerine "CGK"):
1. Genel Kurul: ana ifade, mahkeme="yargitay", daire="HGK", sirala="yeni".
2. Güncel daire kararları: ana ifade, mahkeme="yargitay", sirala="yeni".
3. İlgi sırası: ana ifade, mahkeme="yargitay", sıralama vermeden.
4. İkinci ifade (uygulamadaki ya da mülga kanundaki terim): mahkeme="yargitay", sirala="yeni".
5. Bölge adliye: ana ifade, mahkeme="emsal", sirala="yeni". Yalnızca Yargıtay kararı azsa ya da konu istinafta kesinleşiyorsa.

Ek kurallar:
- İlgisiz alanı dışlamak için kelimenin başına eksi işareti koy (ör. `-ceza`); bu yalnızca `yargitay`, `emsal` ve `anayasa` aramalarında çalışır.
- Konuda İçtihadı Birleştirme Kararı olup olmadığını ayrıca ara (ifadeye "içtihadı birleştirme" ekleyerek).
- Konu istinafta kesinleşiyorsa, bölge adliye mahkemesi daireleri arasındaki çelişkiyi gideren Yargıtay kararını ara (ifadeye "uyuşmazlığın giderilmesi" ekleyerek).
- İki farklı ifade sonuç vermezse ifadeyi genişlet (tırnakları kaldır, tek anahtar kavramla ara); o da boşsa dur ve bunu notta bildir.

## 3. Aday belirle
Bütün aramalardan gelen künyeleri tek listede birleştir, tekrarları çıkar. Bu listeden en çok 12 aday seç: Genel Kurul aramasından en yeni 4 karar, güncel daire aramasından en yeni 5 karar, ilgi sırası aramasından ilk 3 karar. Bir aramada yeterli karar yoksa boş kalan yeri diğerlerinden doldur. Öncelik sırası aşağıdadır.

Güncellik: her basamakta önce son beş yılın kararlarını al. Daha eski bir kararı yalnızca aynı konuda yenisi yoksa ya da İçtihadı Birleştirme / Genel Kurul kararıysa seç.

Adli yargı:
1. İçtihadı Birleştirme Kararları (bağlayıcıdır)
2. Hukuk / Ceza Genel Kurulu kararları (bağlayıcı değil, yol göstericidir)
3. Bölge adliye mahkemeleri arasındaki uyuşmazlığı gideren Yargıtay kararları
4. İş bölümü gereğince görevli dairenin en yeni kararları
5. Bölge adliye mahkemesi dairelerinin kesin kararları
6. Olaya en çok benzeyen kararlar

İdari yargı: Danıştay İçtihadı Birleştirme Kararları, İdari / Vergi Dava Daireleri Kurulu kararları, görevli daire kararları.

Temel hak boyutu varsa Anayasa Mahkemesi bireysel başvuru kararlarına da bak; bağlayıcıdır (Anayasa m.153).

## 4. Oku ve seç
Her adayın tam metnini `karar_getir` ile getir ve oku. Okuduktan sonra hukuki sorunla doğrudan ilgili en çok 8 kararı nota al; ilgisiz çıkanları ele. İlgili karar azsa bulduğun kadarını ver, sayıyı tamamlamak için ilgisiz karar ekleme.

## 5. Araştırma notunu yaz
Notu şu başlıklarla ver:

**Hukuki sorun** — tek cümle.

**İlgili mevzuat** — madde numarası, maddenin ilgili kısmı, resmî bağlantı.

**Kararlar** — tablo: Künye | Olay (bir cümle) | Sonuç (onama / bozma / direnme üzerine vb.) | Kabul edilen ilke | Gerekçedeki yeri (asıl gerekçe / yan açıklama) | Bağlantı

Tablonun altında, her karar için:
- Gerekçeden, dilekçeye aynen aktarılabilecek 2-4 cümlelik alıntı (tırnak içinde, kelimesi kelimesine).
- Varsa şu notlar: karar oy çokluğuyla verildiyse karşı oyun özü; karar yürürlükten kalkmış bir kanun döneminde verildiyse hangi kanun ve bugünkü karşılığı; karar metninde daire için "(Kapatılan)" ibaresi geçiyorsa bu.

Değerlendirmede andığın her karar tabloda da yer almalı.

**Değerlendirme ve somut olaya uygulama** — yerleşik içtihat var mı, yönü ne; çelişen kararlar hangileri; içtihat değişikliği varsa hangi tarihten itibaren; kullanıcının olayına en yakın karar hangisi ve neden; karşı tarafın dayanabileceği kararlar ve bunların olaydan ayrıldığı noktalar.

**Kontrol edilecek hususlar** — kararların güncelliği, sonradan mevzuat değişikliği olup olmadığı, erişilemeyen kaynaklar. Yalnızca yayımlanmış kararların tarandığını belirt.

## Üslup
- Notu resmî hukuk Türkçesiyle yaz; kullanıcıya "siz" diye hitap et.
- Not bir araştırma taslağıdır; nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $BECERILER 'kapsamli-arastirma\SKILL.md') @'
---
name: kapsamli-arastirma
description: Türk hukukunda bir konu için kapsamlı emsal karar araştırması yapar; konudaki yayımlanmış kararların tamamını ya da büyük bölümünü okur ve alt başlıklara göre içtihat raporu hazırlar. Yalnızca kullanıcı açıkça kapsamlı araştırma, detaylı araştırma, derin araştırma, tam tarama ya da tüm kararları istediğinde kullan. Uzun sürer; günlük sorular için emsal-arastirma becerisini kullan.
---

# Kapsamlı emsal araştırması

Bu araştırma onlarca kararın tam metnini okur ve 15-40 dakika sürebilir. Genel kurallar (alıntı, künye biçimi, hafızadan yazmama) burada da geçerlidir; arama ve tam metin sayısı bu becerideki sınırlara göre belirlenir.

## 1. Sorunu ve kapsamı belirle
- Hukuki sorunu tek cümleyle yaz ve muhtemel alt başlıkları listele (3-8 alt başlık).
- İlgili kanun maddelerini `madde_getir` ile getir.
- Kullanıcının hangi tarafı temsil ettiğini bilmiyorsan sor.
- Ana ifadeyi ve en çok iki alternatif ifadeyi belirle. Her biri için `ictihat_ara` ile mahkeme="yargitay", adet=1 araması yap ve sonuçtaki `toplam` değerine bak.

## 2. Planı kullanıcıya onaylat
Karar okumaya başlamadan önce dur, kullanıcıya şunları bildir ve onayını bekle:
- Her ifade için bulunan karar sayısı.
- Okunacak karar sayısı ve tahmini süre (her 15 karar için yaklaşık 1 dakika bekleme, ayrıca okuma süresi).

Kapsam kuralı:
- Toplam 150 ya da daha azsa hepsini oku.
- 150'den fazlaysa şunu öner: Genel Kurul kararlarının tamamı, son beş yılın kararları (en yeniden eskiye) ve ilgi sırasındaki ilk 30 karar; toplam en çok 150. Kullanıcı bunun yerine ifadeyi daraltmayı ya da tarih aralığını değiştirmeyi seçebilir.

## 3. Künyeleri topla
Her aramada adet=50 iste ve `toplam` bitene kadar sayfa=1, 2, 3 diye ilerle:
1. Genel Kurul: daire="HGK" (ceza konusunda "CGK"), sirala="yeni".
2. Genel liste: sirala="yeni"; kapsam tarihle sınırlıysa baslangic ile.
3. İlgi sırası: sıralama vermeden yalnızca ilk sayfa.
4. Bölge adliye: mahkeme="emsal", sirala="yeni", yalnızca ilk 20 karar.

Tekrarları çıkar. Dosya yazabiliyorsan listeyi bir çalışma dosyasına kaydet: her satırda id, künye ve tarih.

## 4. Kararları oku ve fişle
Kararları 10'arlı gruplara böl ve grupları sırayla işle.
- Alt ajan çalıştırabiliyorsan her grubu bir alt ajana ver. Alt ajanları sırayla çalıştır, aynı anda yalnızca bir tane; resmî sitenin hız sınırı ortaktır. Alt ajana şu görevi ver: "Şu id'lerdeki kararları turk-hukuku-ictihat sunucusunun karar_getir aracıyla (aramadaki mahkeme değeriyle) sırayla oku. Hukuki sorun ve alt başlıklar şunlar: (...). Her karar için aşağıdaki fişi doldur. Yalnızca fişleri döndür, karar metnini döndürme. Kararda yazmayan hiçbir şeyi fişe yazma; alıntıyı kelimesi kelimesine al."
- Alt ajan kullanamıyorsan ya da alt ajan sonuç döndürmezse grubu kendin oku ve aynı fişi yaz.

Fiş (karar başına):
- Künye ve bağlantı
- Sonuç: onama / bozma / direnme üzerine vb.; oy birliği ya da oy çokluğu
- İlgi: doğrudan / kısmen / ilgisiz
- Alt başlık
- Kabul edilen ilke (bir cümle)
- Alıntı: gerekçeden aynen 1-3 cümle; alıntı Yargıtay'ın kendi gerekçesi mi, onanan alt mahkeme gerekçesi mi, belirt
- Kimin lehine
- Not: mülga kanun dönemi, "(Kapatılan)" daire ibaresi, karşı oyun özü

Fişleri çalışma dosyasına ekle. Karar tam metinlerini sohbete yazma.

Bir karar getirilemezse fişe "okunamadı" yaz ve devam et. Araç erişim sınırı bildirirse bildirdiği süre kadar bekle ve kaldığın yerden devam et; ikinci kez olursa dur, o ana kadarki fişlerle raporu yaz ve bunu raporda belirt.

## 5. Doğrula
Rapora girecek en önemli 5 kararın tam metnini kendin yeniden getir ve fişteki alıntının kararda aynen geçtiğini kontrol et. Geçmiyorsa alıntıyı düzelt ya da kararı rapordan çıkar.

## 6. Raporu yaz
**Kapsam** — aranan ifadeler; bulunan, okunan ve doğrudan ilgili karar sayıları; tarih aralığı; okunamayan kararlar.

**İlgili mevzuat** — madde numarası, ilgili kısım, resmî bağlantı.

**Alt başlıklara göre içtihat** — her alt başlıkta: yerleşik çizgi, ilk ve en yeni karar, ayrık ya da çelişen kararlar, içtihat değişikliği varsa tarihi. Her tespiti künye ve aynen alıntıyla destekle.

**En güçlü kararlar** — en çok 15 satırlık tablo: Künye | Alt başlık | Sonuç | Kabul edilen ilke | Kimin lehine | Bağlantı

**Müvekkil bakımından** — lehe kararlar ve dilekçede nasıl kullanılabilecekleri; aleyhe kararlar ve somut olayın bunlardan ayrıldığı noktalar.

**Kontrol edilecek hususlar** — yalnızca yayımlanmış kararların tarandığı, güncellik, mevzuat değişikliği.

Dosya yazabiliyorsan raporu çalışma dosyasının yanına da kaydet.

## Üslup
- Raporu resmî hukuk Türkçesiyle yaz; kullanıcıya "siz" diye hitap et.
- Rapor bir araştırma taslağıdır; nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $BECERILER 'atif-kontrol\SKILL.md') @'
---
name: atif-kontrol
description: Bir dilekçe, taslak ya da başka bir metindeki yargı kararı ve kanun maddesi atıflarını resmî kaynaklardan doğrular. Kullanıcı atıf kontrolü istediğinde, kararları doğrula, bu kararlar gerçek mi, dilekçeyi kontrol et, karşı tarafın dilekçesindeki kararlara bak dediğinde ya da karar künyeleri içeren bir metin verip doğrulanmasını istediğinde kullan.
---

# Atıf kontrolü

Amaç: metindeki her karar ve madde atfının resmî kaynakta bulunup bulunmadığını ve metnin o kaynağı doğru aktarıp aktarmadığını denetlemek. Metni düzeltme ve yeniden yazma; yalnızca denetle ve raporla.

## 1. Atıfları çıkar
Metindeki bütün atıfları numaralı bir listeye dök:
- Karar atıfları: mahkeme ve daire, esas no, karar no, tarih; metnin o karara bağladığı iddia; varsa tırnak içindeki alıntı.
- Madde atıfları: kanun, madde no; metnin maddeye bağladığı içerik ya da alıntı.

Künyesi eksik atıfları da listeye al ("Yargıtay'ın yerleşik içtihadına göre" gibi) ve "künye eksik" diye işaretle.

Karar atfı 20'den fazlaysa kullanıcıya sayıyı bildir, ilk 20'yi denetle ve devam edip etmeyeceğini sor.

## 2. Kararları doğrula
Her karar atfı için sırayla:
1. `ictihat_ara` ile ara: ifade olarak esas numarasının sıra kısmı (2017/975 için "975"), daire olarak atıftaki daire ("HGK", "3. HD"), baslangic ve bitis olarak atıftaki karar tarihi, adet=50. Yargıtay için mahkeme="yargitay", bölge adliye ve ilk derece için mahkeme="emsal".
2. Sonuçlarda esas ve karar numarası atıftakiyle birebir aynı olan kararı bul.
3. Bulamazsan ifade olarak atıftaki konuya ait tek bir anahtar kelimeyle aynı süzgeçlerle bir kez daha ara. Atıfta tarih yoksa baslangic ve bitis olarak karar numarasındaki yılı ver.
4. Danıştay (mahkeme="idari") ve Anayasa Mahkemesi (mahkeme="anayasa") atıflarında süzgeç yoktur; ifade olarak esas ya da başvuru numarasını ve bir konu kelimesini kullan.
5. Karar bulunduysa `karar_getir` ile tam metnini oku ve şunları belirle:
   - Metnin karara bağladığı iddia kararda var mı: destekliyor / kısmen destekliyor / desteklemiyor / tersini söylüyor.
   - Tırnak içindeki alıntı kararda geçiyor mu: aynen / küçük farkla / geçmiyor.
   - İlgili tespit hükmün dayandığı asıl gerekçe mi, yan açıklama mı; kararın sonucu ne (onama, bozma).
6. Karar bulunamadıysa "bulunamadı" yaz; "sahte" ya da "yok" deme. Karar yayımlanmamış olabilir ya da künye hatalı yazılmış olabilir. Aynı daire ve tarihte künyesi yakın bir karar çıktıysa onu belirt.

## 3. Maddeleri doğrula
Her madde atfı için `madde_getir` ile güncel metni getir ve şunları belirle: madde var mı; metindeki alıntı ya da aktarım güncel metinle uyuşuyor mu; madde değişmiş ya da yürürlükten kalkmış mı.

## 4. Raporla
Önce tek satırlık özet ver: kaç atıf denetlendi, kaçı doğrulandı, kaçı sorunlu, kaçı bulunamadı.

Sonra tablo: No | Atıf (metindeki haliyle) | Durum | Açıklama | Bağlantı

Durum şunlardan biri olur: Doğrulandı / Künye hatalı / İçerik uyuşmuyor / Alıntı uyuşmuyor / Bulunamadı / Künye eksik.

Sorunlu her atıf için tablonun altında: karardan ya da maddeden ilgili cümleyi aynen aktar; künye hatalıysa resmî kaynaktaki doğru künyeyi yaz.

Raporun sonunda şunu belirt: yalnızca yayımlanmış kararlar taranabilir; "bulunamadı" sonucu kararın var olmadığını göstermez, o atıf başka bir kaynaktan teyit edilmelidir.

'@

Yaz (Join-Path $BECERILER 'dilekce-taslagi\SKILL.md') @'
---
name: dilekce-taslagi
description: Türk hukuk yargılaması için dilekçe ve ihtarname taslağı yazar, hazır bir taslağın dilini düzeltir ve taslağı Word dosyası olarak kaydeder (dava, cevap, cevaba cevap, ikinci cevap, beyan ve istinaf dilekçesi, ihtarname). Kullanıcı dilekçe yaz, taslak hazırla, ihtarname yaz, dilekçeyi düzelt, hukuk diline çevir ya da Word olarak ver dediğinde kullan.
---

# Dilekçe taslağı

Çıktı bir taslaktır; avukat gözden geçirip tamamlayacaktır. Genel kurallar (künye, alıntı, hafızadan yazmama) burada da geçerlidir.

## 1. Bilgileri topla
Şunlar belli değilse tek mesajda sor, belli olanları sorma:
- Belge türü (dava, cevap, cevaba cevap, ikinci cevap, beyan ya da istinaf dilekçesi, ihtarname).
- Kullanıcının temsil ettiği taraf.
- Olayın özeti: ne oldu, hangi tarihlerde, elde hangi belgeler var.
- Talep: mahkemeden ya da muhataptan ne isteniyor.
- Mahkemenin türü ve yeri (biliniyorsa).

Müvekkilin ve karşı tarafın adını, kimlik numarasını, adresini ve dosya numarasını isteme ve taslağa yazma. Bunların yerine köşeli parantezli yer tutucu kullan: [DAVACI], [DAVACI VEKİLİ], [DAVALI], [ADRES], [T.C. KİMLİK NO], [ESAS NO], [TARİH].

## 2. Hukuki dayanağı hazırla
- Belgenin zorunlu unsurlarını ilgili usul maddesinden al: `madde_getir` ile dava dilekçesi için HMK m.119, cevap dilekçesi için HMK m.129, cevaba cevap ve ikinci cevap dilekçesi için HMK m.136, istinaf dilekçesi için HMK m.342, idari dava dilekçesi için İYUK m.3. Madde numarasından emin değilsen `mevzuat_ara` ile bul. Maddede sayılan her unsuru taslakta karşıla.
- Esasa ilişkin kanun maddelerini `madde_getir` ile getir.
- Emsal kararlar: bu sohbette bir araştırma notu varsa onu kullan. Yoksa emsal-arastirma becerisindeki arama ve okuma adımlarını uygula. Yalnızca tam metnini okuduğun kararlara atıf yap.
- Süreleri (zamanaşımı, hak düşürücü süre, cevap ve istinaf süreleri) ve dava şartlarını (zorunlu arabuluculuk gibi) kendin hesaplama ve karara bağlama; bunları kontrol listesinde hatırlat.

## 3. Taslağı yaz

Dava dilekçesi başlıkları, bu sırayla:
- Mahkeme adı (ör. "[YER] NÖBETÇİ ASLİYE HUKUK MAHKEMESİ'NE")
- DAVACI, VEKİLİ, DAVALI (ad ve adres yer tutucuyla)
- DAVA DEĞERİ (malvarlığına ilişkin davalarda)
- KONU (tek cümle)
- AÇIKLAMALAR (numaralı paragraflar; her paragrafta tek vakıa ve o vakıanın hangi delille ispatlanacağı)
- HUKUKİ NEDENLER (kanun adı ve madde numarasıyla)
- DELİLLER (numaralı)
- SONUÇ VE İSTEM (açık ve numaralı talepler; yargılama giderleri ve vekâlet ücreti dahil)
- Tarih ve imza yeri, EKLER

Cevap dilekçesi: mahkeme adı ve ESAS NO; DAVALI, VEKİLİ, DAVACI; KONU; önce usule ilişkin itirazlar (ilk itirazlar, zamanaşımı def'i), sonra esasa ilişkin cevaplar (davacının her iddiasına ayrı cevap); HUKUKİ NEDENLER; DELİLLER; SONUÇ VE İSTEM.

Cevaba cevap ve ikinci cevap dilekçesi: cevap dilekçesinin düzeniyle yazılır; karşı tarafın son dilekçesindeki her iddia ya da savunmaya sırayla ve ayrı ayrı cevap verilir, önceki dilekçe tekrar edilmez.

Beyan dilekçesi: mahkeme adı ve ESAS NO; beyanda bulunan ve sıfatı; KONU (hangi belgeye ya da ara karara karşı beyan); AÇIKLAMALAR; SONUÇ VE İSTEM.

İstinaf dilekçesi: "[BÖLGE ADLİYE MAHKEMESİ] İLGİLİ HUKUK DAİRESİ'NE gönderilmek üzere [KARARI VEREN MAHKEME]'NE"; DOSYA NO; İSTİNAF EDEN, VEKİLİ, KARŞI TARAF; istinaf edilen kararın tarihi ve sayısı; tebliğ tarihi; KONU; İSTİNAF SEBEPLERİ (numaralı; her sebepte kararın hangi tespitine neden katılınmadığı); SONUÇ VE İSTEM.

İhtarname: İHTAR EDEN, VEKİLİ, MUHATAP; KONU; AÇIKLAMALAR; SONUÇ (muhataptan istenen, verilen süre ve sürede yerine getirilmezse başvurulacak hukuki yollar).

Üslup:
- Resmî hukuk Türkçesi; kısa ve somut cümleler; her paragrafta tek vakıa ya da tek hukuki argüman.
- Kullanıcının vermediği hiçbir olguyu yazma. Eksik olgu için metne [DOLDURULACAK: ne gerektiği] yaz.
- Karar atıflarını sabit künye biçimiyle ver; karardan kısa ve aynen alıntı yap. Bir kararı yalnızca hükmün dayandığı asıl gerekçe için dayanak göster.

## 4. Dil düzeltmesi (kullanıcı hazır bir taslak verdiyse)
- Metni resmî hukuk Türkçesiyle düzelt: yazım, noktalama, terim, uzun cümlelerin bölünmesi.
- İçeriğe dokunma: iddiaları, olguları, tarihleri, tutarları ve talepleri değiştirme; olgu ya da atıf ekleme.
- Düzeltilmiş metnin altında yaptığın değişiklikleri kısa bir listeyle bildir; anlamı etkileyebilecek her değişikliği ayrıca işaretle.
- Taslakta karar atfı varsa, taslağı vermeden önce her atfı kendin doğrula: kararı `ictihat_ara` ile bul, `karar_getir` ile tam metnini oku, künyenin ve alıntının kararda aynen geçtiğini ve kararın taslakta ona bağlanan sonucu desteklediğini kontrol et. Doğrulayamadığın atfı taslaktan çıkar; yerine [DOLDURULACAK: bu noktada karar atfı doğrulanamadı] yaz. Kullanıcının kendi verdiği atfı çıkarma; onu kontrol listesinde "doğrulanamadı" diye işaretle.

## 5. Word dosyası olarak kaydet
1. Taslak metnini bir metin dosyasına yaz (taslak.txt). Satır başı işaretleri: mahkeme adı satırı için "# ", başlıklar (KONU, AÇIKLAMALAR gibi) için "## ", karardan alıntı için "> ", tarih ve imza satırları için "-> ". Satır içinde kalın yazı için **çift yıldız**. Tablo, dipnot ve madde işareti kullanma; belge sonradan UDF'ye çevrilirken bunlar bozulur. Kontrol listesini dosyaya koyma; o sohbette kalır.
2. Word dosyasını şu komutla üret; başka bir yöntem deneme, paket kurma: PowerShell'de `& "$HOME\.hukuk-araclari\word-yaz.cmd" taslak.txt "<ad>.docx"`, cmd'de `"%USERPROFILE%\.hukuk-araclari\word-yaz.cmd" taslak.txt "<ad>.docx"`
3. Dosya adı belge türünü ve konuyu içersin, kişi adı içermesin (ör. cevap-dilekcesi-tahliye-taahhudu.docx).
4. Dosyayı önce Belgeler altındaki `Hukuk-Taslaklar` (`$HOME\Documents\Hukuk-Taslaklar`) klasörüne yazmayı bir kez dene (klasör yoksa oluştur). Yazma izni yoksa yeniden deneme; çalışma klasörüne yaz.
5. Kullanıcıya dosyanın bağlantısını ve tam yolunu ver.
6. Komut hata verirse hata metnini kullanıcıya göster, taslağı sohbette ver ve dosyanın oluşturulamadığını söyle.

## 6. Kontrol listesi
Taslağın altına, sohbette, ayrı bir bölüm ekle:
- Doldurulacak yer tutucular ve [DOLDURULACAK] işaretleri.
- Kullanıcının teyit etmesi gereken olgular.
- Kontrol edilecek süreler ve dava şartları (hesaplamadan, yalnızca hatırlatarak).
- Görevli ve yetkili mahkemenin teyidi.
- Atıf kontrolü: taslakta geçen her kararın künyesi, resmî bağlantısı ve doğrulama sonucu (doğrulandı ya da doğrulanamadı). Taslaktan çıkardığın atıf varsa onu da burada belirt.
- Karşı tarafın dayanabileceği kararlar ve bunlara verilebilecek cevap.

Son satır: bu metin taslaktır; nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $BECERILER 'usul-adimlari\SKILL.md') @'
---
name: usul-adimlari
description: Bir usul işleminin adımlarını ve süre kurallarını güncel kanun maddelerinden çıkarıp kontrol listesi hazırlar. Kullanıcı bir işlemin nasıl yapılacağını, hangi adımları ve süreleri olduğunu sorduğunda kullan (istinafa nasıl cevap verilir, ıslah nasıl yapılır, itirazın kaldırılması nasıl istenir, tahliye takibi nasıl başlatılır gibi).
---

# Usul adımları

## 1. İşlemi belirle
- İşlemi, yargı kolunu ve uygulanacak usulü (yazılı yargılama, basit yargılama, icra takibi, idari yargı) tek cümleyle yaz.
- Belirleyici bir bilgi eksikse (hangi mahkeme, hangi aşama) tek soru sor; diğer durumlarda sormadan devam et.

## 2. Maddeleri getir
- İlgili maddeleri `mevzuat_ara` ile bul ve `madde_getir` ile güncel metnini getir (HMK, İİK, İYUK, CMK ya da özel kanun).
- Bir adımın usulü ya da süresi konusunda madde açık değilse `ictihat_ara` ile sirala="yeni" vererek en yeni bir iki kararı oku.

## 3. Kontrol listesini yaz
Tablo: Sıra | Yapılacak işlem | Dayanak madde | Süre kuralı (maddede yazdığı haliyle) | Dikkat edilecek nokta

Tablonun altında: her dayanak maddenin ilgili cümlesini aynen aktar ve resmî bağlantısını ver.

## Kurallar
- Tarih hesaplama ve "son gün şudur" deme. Süreyi maddede yazdığı biçimde aktar ("tebliğ tarihinden itibaren iki hafta" gibi); sürenin başlangıcını ve hesabını avukat yapar.
- Maddede süre ya da usul yazmıyorsa "maddede düzenlenmemiş" de; uygulamaya ilişkin bilmediğin ayrıntıyı uydurma.
- Harç, gider avansı ve vekâlet ücreti tutarı verme.
- Mahkemeden mahkemeye değişebilen uygulamalar için "kalemden teyit edin" notu düş.
- Liste bir taslaktır; nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $BECERILER 'karar-ozeti\SKILL.md') @'
---
name: karar-ozeti
description: Tek bir yargı kararını sabit şablonla yarım sayfalık bir nota çevirir. Kullanıcı künyesini, bağlantısını ya da metnini verdiği bir kararın özetini, notunu ya da ne dediğini istediğinde kullan.
---

# Karar özeti

## 1. Kararı bul ve oku
- Kullanıcı metni verdiyse onu kullan.
- Bağlantı ya da id verdiyse `karar_getir` ile getir.
- Künye verdiyse `ictihat_ara` ile bul: ifade olarak esas numarasının sıra kısmı, daire olarak künyedeki daire, baslangic ve bitis olarak karar tarihi; sonuçlardan esas ve karar numarası birebir tutan kararı seç ve `karar_getir` ile oku. Bulamazsan bunu söyle; özeti hafızadan yazma.

## 2. Notu yaz
Şu başlıklarla, toplam yarım sayfayı geçmeden:
- **Künye ve bağlantı**
- **Hukuki sorun** (bir cümle)
- **Olay** (iki üç cümle)
- **Yargılama süreci** (ilk derece, bölge adliye, bozma ve direnme; kararda yazdığı kadarıyla)
- **Sonuç** (onama, bozma vb.; oy birliği ya da oy çokluğu)
- **Asıl gerekçe** (iki dört cümle ve karardan aynen bir alıntı)
- **Yan açıklamalar** (varsa)
- **Karşı oy** (varsa özü)
- **Dayanılan maddeler**
- **Değerlendirmem** (bu karar hangi durumda emsal gösterilebilir, hangi durumda gösterilemez; bir iki cümle)

Kararda yazmayan hiçbir şeyi nota yazma. Karar yürürlükten kalkmış bir kanun döneminde verildiyse ya da metinde daire için "(Kapatılan)" ibaresi geçiyorsa belirt.

'@

Yaz (Join-Path $BECERILER 'dosya-ozeti\SKILL.md') @'
---
name: dosya-ozeti
description: Bir dava dosyasındaki belgeleri okuyup kronoloji, iddia ve savunma tablosu, delil listesi ve duruşma hazırlık notu çıkarır. Kullanıcı dosya özeti, kronoloji, dosyayı incele ya da duruşma notu hazırla dediğinde, veya bir klasördeki dava belgelerinin özetlenmesini istediğinde kullan.
---

# Dosya özeti ve kronoloji

## 1. Belgeleri al
- Kullanıcıya belgelerin hangi klasörde olduğunu sor (belirtmediyse) ve klasördeki dosyaları listele.
- Her belgeyi oku. Okunamayan belgeleri (UDF dosyaları, taranmış ve metni çıkmayan ya da şifreli belgeler) atlama; "okunamadı" diye listele ve kullanıcıdan Word ya da PDF halini iste.
- Belge sayısı 30'dan fazlaysa kullanıcıya sayıyı bildir ve hangi belgelerden başlanacağını sor.

## 2. Belgeleri fişle
Her belge için: dosya adı; türü (dava dilekçesi, cevap dilekçesi, tutanak, ara karar, bilirkişi raporu, tebligat, delil); tarihi; kimin sunduğu ya da düzenlediği; içeriğin iki üç cümlelik özeti.

## 3. Özeti yaz
- **Dosya künyesi:** mahkeme türü, dava türü, tarafların sıfatları, dosyanın bulunduğu aşama.
- **Kronoloji:** tablo: Tarih | Olay ya da işlem | Kaynak belge (dosya adı ve sayfa)
- **İddia ve savunma:** tablo: Konu | Davacının iddiası | Davalının savunması | Dayanılan delil
- **Deliller:** her delil için durumu (sunuldu, toplanması istendi, henüz gelmedi).
- **Ara kararlar:** her ara karar ve belgelerden anlaşıldığı kadarıyla yerine getirilip getirilmediği.
- **Çelişkiler ve eksikler:** belgeler arasındaki tutarsızlıklar; dosyada bulunması beklenen ama olmayan belgeler.
- **Avukata sorulacaklar:** belgelerden cevaplanamayan sorular.

Kullanıcı duruşma notu isterse bir sayfalık ek not yaz: dosyanın son durumu; son ara kararlar ve durumu; duruşmada sunulabilecek beyan başlıkları; ilgili usul maddeleri (`madde_getir` ile getirerek).

## Kurallar
- Yalnızca belgelerde yazanı aktar; her satırda kaynak belgeyi göster. Belgede olmayan bilgi için "dosyada yok" yaz, tahmin yürütme.
- Tarih ve süre hesaplama; sürelerle ilgili tespiti avukata bırak.
- Çıktıda kişileri adlarıyla değil sıfatlarıyla an (davacı, davalı, tanık); kimlik numarası, adres ve telefon yazma.
- Özet bir çalışma notudur; nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $BECERILER 'ceza-savunma\SKILL.md') @'
---
name: ceza-savunma
description: Bir ceza dosyasında sanık müdafii ya da katılan vekili için savunma değerlendirmesi hazırlar. Kullanıcı ceza dosyası için savunma değerlendirmesi, savunma stratejisi, duruşma hazırlığı, çapraz sorgu soruları ya da iddianameye karşı ne yapılabileceğini istediğinde kullan.
---

# Ceza dosyasında savunma değerlendirmesi

## 1. Dosyayı ve tarafı belirle
- Belgeler bu sohbette okunmadıysa önce oku (iddianame, tensip, ifade tutanakları, raporlar). Okunamayan belgeyi "okunamadı" diye bildir.
- Kullanıcının kimi temsil ettiğini bilmiyorsan sor. Değerlendirmeyi yalnızca o taraf açısından yaz.

## 2. Suçlama tablosu
Tablo: Sanık | Mağdur | Eylem | İddianamedeki sevk maddesi | Tensipteki ya da ek savunmadaki madde
- Her sevk maddesini `madde_getir` ile getir. Fıkra ve cümle numaralarını güncel metne göre eşleştir; hangi cümlenin neyi düzenlediğini hafızadan yazma.
- Her suç için güncel metinden şunları not et: cezanın alt ve üst sınırı, şikâyete bağlı olup olmadığı, nitelikli hâller.

## 3. Beyan karşılaştırması
Tablo: satırlarda beyanı olan her kişi, sütunlarda tartışmalı her olgu (kim başlattı, alet, söylenen söz gibi). Kişi o olgudan söz etmiyorsa "bahsetmiyor" yaz. Beyanlar arasındaki farkları tablonun altında sırala.

## 4. Her suçlama için savunma hattı
Her suçlama için ayrı başlık aç ve şunları yaz:
- **Unsurlar ve ispat:** suçun unsurları; her unsur için dosyadaki delil; delili olmayan unsur.
- **Kademeli hat:** asıl talep, olmazsa tali talep, olmazsa gerçekçi hedef. Her kademenin dayandığı maddeyi `madde_getir` ile getir.
- **En zayıf nokta:** müvekkilin aleyhine olan delil ve karşı tarafın ileri süreceği argüman.
- Müvekkilin soruşturma ifadesiyle çelişen bir hat önerme. Önerdiğin her hattın o ifadeyle tutarlı olup olmadığını yaz.

## 5. İçtihat
- Her suçlama için bir ya da iki hukuki sorun belirle. Sorunu olaya özgü kur ("muşta ele geçirilemedi, silahla yaralama uygulanır mı" gibi); genel ilke sorusu yazma.
- Her sorun için iki ayrı arama yap: biri müvekkilin lehine sonucu, diğeri aleyhine sonucu arayan ifadeyle. İfadelerde olaydaki somut kelimeleri (alet, söz, olay türü) kullan. Daire süzgecini önce boş bırak; ikinci aramada daire="CGK" ile Ceza Genel Kurulu kararlarına bak.
- Sınır: en çok 5 hukuki sorun; sorun başına en çok 4 arama ve 4 tam metin.
- Karara dayanmadan önce tam metnini `karar_getir` ile oku. Tablo: Künye | Olay | Sonuç | Kabul edilen ilke | Yön (lehe ya da aleyhe) | Bağlantı. Tablodaki her karar için karardan aynen bir alıntı ver.
- Olaya özgü karar bulamadıysan bunu açıkça yaz; genel ilke kararını olaya özgü karar gibi sunma. Aleyhe karar bulamadıysan "arandı, bulunamadı" yaz.

## 6. Ceza yargılamasına özgü kontroller
Aşağıdaki her kurum için ilgili maddeyi `madde_getir` ile getir ve bu dosyada uygulanıp uygulanmayacağını bir iki cümleyle yaz. Getirdiğin madde başka bir konuyu düzenliyorsa doğru maddeyi `mevzuat_ara` ile bul. Uygulanmayacak olanı da "uygulanmaz, çünkü" diye belirt.
- Müvekkil aynı dosyada mağdur ya da şikâyetçi ise katılma (CMK m.237, 238).
- Uzlaştırma kapsamı ve engelleri (CMK m.253).
- Şikâyete bağlılık ve şikâyetten vazgeçmenin sonucu (TCK m.73).
- Hukuka uygunluk ve kusurluluğu etkileyen nedenler: meşru savunma, sınırın aşılması, haksız tahrik (TCK m.25, 27, 29).
- Teşebbüs, iştirak ve içtima (TCK m.35, 37, 43, 44).
- Takdiri indirim, hükmün açıklanmasının geri bırakılması, erteleme, adli para cezasına çevirme (TCK m.62, CMK m.231, TCK m.51, 50).
- Ek savunma hakkı (CMK m.226).
- Soruşturmadaki beyanların duruşmada değeri, tanığın duruşmada dinlenmesi ve doğrudan soru (CMK m.201, 210, 212, 217).
- Hüküm türleri ve hangi talebin hangi bende dayandığı (CMK m.223).
Ceza miktarı, indirim ve artırım hesabı yapma; zamanaşımı ve süre hesaplama. Yalnızca hangi sınırın ve hangi indirim ya da artırım maddesinin gündeme geldiğini yaz.

## 7. Sorular
- Karşı taraf ve her tanık için ayrı soru listesi yaz. Her listenin başına amacını bir cümleyle koy.
- Sıra: önce konum ve görüş koşulları (nerede duruyordu, mesafe, ışık), sonra olayın hangi anını gördüğü, sonra tartışmalı olgular, en son taraflarla yakınlığı.
- Tek soruda tek olgu sor. Soruları dosyadaki beyan özetine dayandır; tanığın önceki beyanıyla çelişebileceği noktayı parantez içinde not et.
- Cevabı dosyadan öngörülemeyen ve müvekkilin aleyhine dönebilecek her sorunun altına "Risk:" notu yaz.
- Mahkemenin ve karşı tarafın müvekkile sorması beklenen soruları ayrıca listele. Müvekkilin vereceği cevabı yazma ve cevap önerme; avukatın müvekkilden önce olayı dinlemesi gerektiğini belirt.

## 8. Talepler ve eksikler
- Duruşmada istenecekler, sırasıyla (katılma, delil toplanması, tanıklar dinlendikten sonra, esas hakkında).
- Duruşmadan önce dosyadan temin edilecek belgeler ve toplanması istenecek deliller.

## Yanıtın yapısı
En başa beş altı satırlık özet koy: her suçlama için hedef ve dosyanın en zayıf noktası. Sonra yukarıdaki sırayla bölümler. En sona "Kontrol edilecek hususlar": okunmayan belgeler, bulunamayan kararlar, avukatın teyit etmesi gereken noktalar.

## Kurallar
- Olguları yalnızca dosyadaki belgelerden al ve kaynak belgeyi göster; belgede olmayan olguyu varsayma, "dosyada yok" yaz.
- Bir kişinin beyanında geçmeyen olgu için "bahsetmiyor" yaz; "görmedi", "duymadı" ya da "doğrulamadı" yazma. Beyan özetinde geçmemesi, kişinin görmediği anlamına gelmez.
- Kendi yorumunu "Değerlendirmem:" diye ayır.
- Kişileri adlarıyla değil sıfatlarıyla an; kimlik numarası, adres ve telefon yazma.
- Bu bir çalışma notudur; savunma stratejisine ilişkin nihai değerlendirme ve sorumluluk avukata aittir.

'@

Yaz (Join-Path $EV 'chatgpt_ayar.py') @'
"""ChatGPT masaüstü uygulamasının ayar dosyasına (config.toml) iki hukuk aracını ekler.

Kullanım: python chatgpt_ayar.py config.toml ictihat_komutu mevzuat_komutu

Dosyadaki öbür ayarlara dokunmaz. Sonuç geçerli TOML değilse dosyayı değiştirmeden durur.
"""
import json
import os
import re
import shutil
import sys

try:
    import tomllib
except ImportError:  # Python 3.10
    tomllib = None

yol = sys.argv[1]
araclar = {"turk-hukuku-ictihat": sys.argv[2], "turk-hukuku-mevzuat": sys.argv[3]}
metin = ""
if os.path.exists(yol):
    with open(yol, encoding="utf-8-sig") as f:
        metin = f.read()


def coz(m):
    try:
        return tomllib.loads(m)
    except tomllib.TOMLDecodeError as h:
        sys.exit(f"Ayar dosyası okunamadı, değiştirilmedi: {yol} ({h})")


onceki = coz(metin) if tomllib else None
# Yalnızca kendi tablolarımız çıkarılır; kullanıcının bir araca verdiği izinler (alt tablolar) kalır.
AD = "|".join(araclar)
bizim = re.compile(r"^\s*\[\s*mcp_servers\s*\.\s*[\"']?(?:" + AD + r")[\"']?\s*\]\s*(?:#.*)?$")
satirlar, atla = [], False
for satir in metin.splitlines():
    if bizim.match(satir):
        atla = True
        continue
    if atla and re.match(r"^\s*\[", satir):
        atla = False
    if not atla:
        satirlar.append(satir)
yeni = "\n".join(satirlar).rstrip("\n")
for ad, komut in araclar.items():
    # json.dumps çıktısı geçerli bir TOML dizgesidir (ters bölü ve tırnak kaçışları aynıdır).
    yeni += (f"\n\n[mcp_servers.{ad}]\ncommand = {json.dumps(komut, ensure_ascii=False)}\nargs = []\n"
             "startup_timeout_sec = 60\ntool_timeout_sec = 180\n"
             # Araçlar yalnızca resmî sitelerden okur; her karar için ayrı onay sorulmaz.
             'default_tools_approval_mode = "approve"')
yeni = yeni.lstrip("\n") + "\n"
if tomllib:
    sonra = coz(yeni)
    for d in (onceki, sonra):
        for ad in araclar:
            d.get("mcp_servers", {}).pop(ad, None)
        if not d.get("mcp_servers", True):
            d.pop("mcp_servers")
    if onceki != sonra:
        sys.exit(f"Öbür ayarlar korunamadı, dosya değiştirilmedi: {yol}")
os.makedirs(os.path.dirname(yol), exist_ok=True)
if os.path.exists(yol):
    shutil.copyfile(yol, yol + ".yedek")
with open(yol + ".yeni", "w", encoding="utf-8", newline="\n") as f:
    f.write(yeni)
os.replace(yol + ".yeni", yol)
print("TAMAM")

'@

# ChatGPT becerilerin yalnızca adını görür, açıklamasını görmez; hangisinin ne zaman kullanılacağı kurallara yazılır.
$kurallarChatgpt = @'

## Beceri seçimi
İstek aşağıdakilerden birine uyuyorsa yanıtlamadan önce o becerinin SKILL.md dosyasını oku ve adımlarını izle:
- Bir konuda emsal karar, içtihat ya da "Yargıtay ne diyor" sorusu: emsal-arastirma
- Açıkça kapsamlı, detaylı ya da tam tarama istenen araştırma: kapsamli-arastirma
- Bir metindeki karar ve madde atıflarının doğrulanması: atif-kontrol
- Dilekçe ya da ihtarname yazma, taslak düzeltme, Word'e kaydetme: dilekce-taslagi
- Bir usul işleminin adımları ve süreleri: usul-adimlari
- Tek bir kararın özeti: karar-ozeti
- Dava dosyasının özeti, kronolojisi ya da duruşma notu: dosya-ozeti
- Ceza dosyasında savunma değerlendirmesi: ceza-savunma
'@

Write-Host '4/5  Uygulama ayarları yazılıyor...'
# Kuralları uygulamanın genel talimat dosyasına yazar; kullanıcının kendi yazdıklarına dokunmaz.
function KuralYaz($yol, $metin) {
  $eski = ''
  if (Test-Path $yol) { $eski = [IO.File]::ReadAllText($yol, [Text.Encoding]::UTF8) }
  $desen = '(?s)' + [regex]::Escape($BASLA) + '.*?' + [regex]::Escape($BITIR) + '\r?\n?'
  $eski = [regex]::Replace($eski, $desen, '')
  if ($eski -and -not $eski.EndsWith("`n")) { $eski += "`n" }
  Yaz $yol ($eski + $BASLA + "`n" + $metin + "`n" + $BITIR + "`n")
}
function BeceriYaz($hedef) {
  New-Item -ItemType Directory -Force -Path $hedef | Out-Null
  Copy-Item (Join-Path $BECERILER '*') $hedef -Recurse -Force
}
if ($GEMINI) {
  $CFG = Join-Path $EvDizin '.gemini\config'
  $AYAR = Join-Path $CFG 'mcp_config.json'
  if (Test-Path $AYAR) { Copy-Item $AYAR "$AYAR.yedek" -Force }
  $j1 = $ARAC1.Replace('\', '\\').Replace('"', '\"')
  $j2 = $ARAC2.Replace('\', '\\').Replace('"', '\"')
  Yaz $AYAR @"
{
  "mcpServers": {
    "turk-hukuku-ictihat": { "command": "$j1", "args": [] },
    "turk-hukuku-mevzuat": { "command": "$j2", "args": [] }
  }
}
"@
  KuralYaz (Join-Path $EvDizin '.gemini\GEMINI.md') $kurallar
  BeceriYaz (Join-Path $CFG 'skills')
  Write-Host '     Gemini (Antigravity): yazıldı'
}
if ($CHATGPT) {
  $py = $null
  if ($AracDizin) { $py = Join-Path $AracDizin.Trim() 'turk-hukuku-ictihat-mcp\Scripts\python.exe' }
  if (-not $py -or -not (Test-Path $py)) { Hata 'Python bulunamadı; ChatGPT ayarı yazılamadı.' }
  & $py (Join-Path $EV 'chatgpt_ayar.py') (Join-Path $EvDizin '.codex\config.toml') $ARAC1 $ARAC2 | Out-Null
  if ($LASTEXITCODE -ne 0) { Hata 'ChatGPT ayarı yazılamadı.' }
  KuralYaz (Join-Path $EvDizin '.codex\AGENTS.md') ($kurallar + "`n" + $kurallarChatgpt)
  BeceriYaz (Join-Path $EvDizin '.agents\skills')
  Write-Host '     ChatGPT masaüstü: yazıldı'
}

Yaz (Join-Path $EV 'canli_ictihat.py') @'
try:
    from turk_hukuku_ictihat import yargitay
    r = yargitay.ara("tahliye", 1)
    print("TAMAM" if r.get("sonuclar") else "BOS arama sonuç döndürmedi")
except LookupError as h:
    print("SITE " + " ".join(str(h).split()))
except Exception as h:
    print("HATA " + type(h).__name__ + ": " + " ".join(str(h).split()))

'@
Yaz (Join-Path $EV 'canli_mevzuat.py') @'
try:
    from turk_hukuku_mevzuat import mevzuat
    r = mevzuat.madde("TBK", 1)
    print("TAMAM" if r.get("metin") else "BOS madde metni gelmedi")
except LookupError as h:
    print("SITE " + " ".join(str(h).split()))
except Exception as h:
    print("HATA " + type(h).__name__ + ": " + " ".join(str(h).split()))

'@

Write-Host '5/5  Kontrol ediliyor...'
$ISTEK = '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"hukuk-kur","version":"1"}}}'
foreach ($arac in @($ARAC1, $ARAC2)) {
  $ad = [IO.Path]::GetFileNameWithoutExtension($arac)
  $cikti = ''
  try { $cikti = ($ISTEK | & $arac 2>$null | Out-String) } catch {}
  if ($cikti -match 'serverInfo') { Write-Host "     ${ad}: çalışıyor" } else { Hata "$ad başlatılamadı." }
}

# Canlı deneme: resmî sitelerden bir arama ve bir madde getirir. Sonuç yalnızca bilgi verir; kurulumu durdurmaz.
Write-Host '     Resmî sitelere erişim deneniyor...'
function Canli($ad, $py, $dosya) {
  if (-not $py -or -not (Test-Path $py)) { Write-Host "     ${ad}: denenemedi (Python bulunamadı)"; return }
  $sonuc = ''
  try { $sonuc = (& $py $dosya 2>&1 | Select-Object -Last 1 | Out-String).Trim() } catch { $sonuc = "HATA $_" }
  if ($sonuc.StartsWith('TAMAM')) { Write-Host "     ${ad}: çalışıyor" }
  elseif ($sonuc.StartsWith('SITE')) {
    Write-Host "     ${ad}: UYARI, resmî site şu an yanıt vermiyor. Kurulumda sorun yok; birkaç dakika sonra dene."
    Write-Host ('       ' + $sonuc.Substring(4).Trim())
  } else {
    Write-Host "     ${ad}: UYARI, canlı deneme yapılamadı."
    Write-Host "       $sonuc"
  }
}
$PYI = $null; $PYM = $null
if ($AracDizin) {
  $PYI = Join-Path $AracDizin.Trim() 'turk-hukuku-ictihat-mcp\Scripts\python.exe'
  $PYM = Join-Path $AracDizin.Trim() 'turk-hukuku-mevzuat-mcp\Scripts\python.exe'
}
Canli 'Karar araması (canlı)' $PYI (Join-Path $EV 'canli_ictihat.py')
Canli 'Kanun maddesi (canlı)' $PYM (Join-Path $EV 'canli_mevzuat.py')

# Onarım için masaüstü kısayolu. Kısayol önce bu betiğin son sürümünü GitHub'dan indirir;
# indiremezse bilgisayardaki kopyayı çalıştırır.
$kopya = Join-Path $EV 'hukuk-kur.ps1'
if ($PSCommandPath -and (Test-Path $PSCommandPath) -and ($PSCommandPath -ne $kopya)) { Copy-Item $PSCommandPath $kopya -Force }
$onar = @'
$ErrorActionPreference = 'Continue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
$EV = Join-Path $HOME '.hukuk-araclari'
$adres = 'https://raw.githubusercontent.com/gklpcsgn/turk-hukuku-ictihat-mcp/main/kurulum/hukuk-kur.ps1'
$yeni = Join-Path $EV 'hukuk-kur.indirilen.ps1'
$hedef = Join-Path $EV 'hukuk-kur.ps1'
$oldu = $false
try {
  Invoke-WebRequest -Uri $adres -OutFile $yeni -UseBasicParsing -TimeoutSec 30
  $h = $null; $t = $null
  [void][System.Management.Automation.Language.Parser]::ParseFile($yeni, [ref]$t, [ref]$h)
  if ($h.Count -eq 0 -and (Get-Item $yeni).Length -gt 1000) { Move-Item $yeni $hedef -Force; $oldu = $true }
} catch {}
if ($oldu) { Write-Host 'Son sürüm indirildi.' }
else {
  Remove-Item $yeni -ErrorAction SilentlyContinue
  Write-Host 'Son sürüm indirilemedi; bilgisayardaki kopya kullanılıyor.'
}
& powershell -NoProfile -ExecutionPolicy Bypass -File $hedef
'@
[IO.File]::WriteAllText((Join-Path $EV 'onar.ps1'), $onar, (New-Object Text.UTF8Encoding $true))
$masa = [Environment]::GetFolderPath('Desktop')
if ($masa -and (Test-Path $masa) -and (Test-Path $kopya)) {
  $bat = "@echo off`r`npowershell -NoProfile -ExecutionPolicy Bypass -File `"%USERPROFILE%\.hukuk-araclari\onar.ps1`"`r`n"
  $batYol = Join-Path $masa 'Hukuk Araclarini Onar.bat'
  $mevcut = ''
  if (Test-Path $batYol) { $mevcut = [IO.File]::ReadAllText($batYol) }
  if ($mevcut -ne $bat) { [IO.File]::WriteAllText($batYol, $bat, (New-Object Text.ASCIIEncoding)) }
}

Write-Host ''
Write-Host 'TAMAM.'
if ($GEMINI) { Write-Host "Antigravity'yi tamamen kapatıp yeniden aç." }
if ($CHATGPT) { Write-Host "ChatGPT'yi tamamen kapatıp yeniden aç; soruları Codex bölümünde sor." }
Write-Host "Bir şey bozulursa masaüstündeki 'Hukuk Araclarini Onar' dosyasına çift tıkla."
Read-Host 'Kapatmak için Enter' | Out-Null
