# Hukuk Araçları: Claude'a kurulum

Claude'a Türk hukuku araştırma araçları ekler. Kurduktan sonra Claude, yargı kararlarını ve kanun
maddelerini resmî sitelerden getirir ve her kararın yanında resmî bağlantısını verir.

**Gerekenler:** Windows ya da Mac bir bilgisayar, internet ve bir Claude hesabı.

## Kurulum

1. Claude masaüstü uygulaması yoksa https://claude.com/download adresinden indirip kurun ve hesabınızla
   giriş yapın. Araçlar yalnızca masaüstü uygulamasında çalışır; tarayıcıda ve telefonda çalışmaz.
2. Size gönderilen **hukuk-araclari.mcpb** dosyasını bilgisayarınıza kaydedip çift tıklayın.
   Claude açılmazsa: Claude'da **Settings > Desktop app > Extensions > Manage** yolunu izleyin
   ve dosyayı açılan sayfanın üzerine sürükleyin.
3. Açılan pencerede **Install** düğmesine basıp onaylayın. İlk kurulumda gerekli parçalar indirilir;
   birkaç dakika sürebilir.

## İlk deneme

Yeni bir sohbet açıp şunu yazın:

> TBK madde 352'nin güncel metnini getir.

Claude bir aracı kullanmak için izin isterse **Always allow** seçebilirsiniz. Yanıtta madde metni ve
mevzuat.gov.tr bağlantısı görünmelidir.

## Neler isteyebilirsiniz

- "Kiracının tahliye taahhüdünün geçerlilik şartları hakkında emsal araştır."
- "Bu dilekçedeki karar atıflarını kontrol et." (dilekçeyi sohbete ekleyin)
- "Bu bilgilere göre cevap dilekçesi taslağı hazırla ve Word olarak kaydet."
  Dosya, Belgeler içindeki **Hukuk-Taslaklar** klasörüne kaydedilir.
- "Eklediğim dosyaların kronolojisini çıkar."

## Bilmeniz gerekenler

- Çıktılar çalışma notudur. Bir karara dayanmadan önce yanındaki resmî bağlantıyı açıp okuyun.
- Sohbete yazdıklarınız ve eklediğiniz belgeler Claude'a, yani Anthropic'e gider. Arama sözcükleriniz
  ayrıca resmî karar ve mevzuat sitelerine gider. Başka bir sunucuya gitmez. Müvekkil bilgisi
  paylaşmadan önce meslekî yükümlülüklerinizi göz önünde bulundurun.
- Resmî siteler bazen yanıt vermez ya da hızlı aramayı kısa süre durdurur. Claude bunu söyler;
  birkaç dakika sonra "devam et" yazın.
- UDF dosyaları okunamaz. Belgeyi PDF ya da Word olarak ekleyin.

## Bir şey çalışmazsa

1. Claude'u tamamen kapatıp yeniden açın.
2. Düzelmezse **hukuk-araclari.mcpb** dosyasına yeniden çift tıklayıp tekrar kurun.
3. Yine düzelmezse hata mesajının ekran görüntüsünü, dosyayı size gönderen kişiye iletin.

**Güncelleme:** Yeni sürüm çıkınca Claude yanıtının sonunda haber verir ve indirme adresini yazar.
Yeni dosyaya çift tıklamanız yeterlidir. Araç bunun için GitHub'daki sürüm
numarasına bakar; sorunuz oraya gönderilmez.
