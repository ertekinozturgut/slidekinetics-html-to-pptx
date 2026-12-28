# SlideKinetics · Animasyonlu HTML sunumlarını PowerPoint’e dönüştür

SlideKinetics, HTML sunumunu **düzenlenebilir bir PowerPoint dosyasına (.pptx)** dönüştürür. Desteklenen CSS ve JavaScript animasyonlarını ve tıklama sırasını korur. PowerPoint’te metinleri, şekilleri ve tablo hücrelerini düzenleyebilir, dönüşümde nelerin değiştiğini çevrimdışı raporda görebilirsin.

[Codex skill’ini indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) · [Codex’te kullan](#codexte-nasıl-kullanılır) · [Komut satırında çalıştır](#komut-satırında-teslimat-örneğini-çalıştır)

![Solda Chrome’daki HTML sunumu, sağda masaüstü PowerPoint. Üç tıklamayla paket ilerliyor, başlık ve saat değişiyor. Son karede PowerPoint kopyasındaki İzmir satırı düzenleniyor.](examples/html-to-powerpoint.gif)

**Sarı paketi takip et.** Üç tıklamada paket teslim ediliyor. Bir kez daha ilerleyince tablo açılıyor. Son karede PowerPoint kopyasındaki İzmir sipariş sayısını **986’dan 1.015’e** çıkardık. HTML’deki değer hâlâ 986.

[Kaynak HTML](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) · [Düzenlenebilir PowerPoint](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx) · [Çevrimdışı karşılaştırma raporu](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch-report.html)

## HTML’den PPTX’e hangi öğeler aktarılır?

| HTML sunumunda | PowerPoint’te |
| --- | --- |
| Başlıklar, biçimlendirilmiş metinler, listeler ve basit tablolar | Başlıklar, yazı biçimleri ve tablo hücreleri ayrı ayrı düzenlenebilir. |
| CSS şekilleri, çizgiler, renk geçişleri ve desteklenen SVG çizimleri | Şekillerin boyutunu, dolgusunu ve kenarlığını değiştirebilirsin. |
| CSS geçişleri ve JavaScript animasyonları | Ölçülen konum, boyut ve dönüş değerleri animasyonun anahtar karelerine aktarılır. |
| Tıklamayla beliren, hareket eden, değişen veya kaybolan öğeler | Aynı adıma bağlı efektler tek tıklamayla birlikte başlar. |
| Konuşmacı notları | Notlar ilgili slaytta görünür. JSON veya başka bir PPTX’ten de içe aktarılabilir. |
| Gömülü medya | MP4, otomatik başlatma, döngü ve tıklamayla oynatma ayarlarıyla sunuma gömülür. |
| Canvas, maske, bulanıklık ve karmaşık efektler | İlgili öğeyi görsel olarak aktarabilir veya seçtiğin döngüyü hareketli GIF olarak kaydedebilirsin. |

## HTML’deki hareket PowerPoint’e nasıl aktarılıyor?

Paket ilk tıklamada **320 piksel** ilerliyor. Hızlı başlıyor ve hedefine yaklaşırken yavaşlıyor. SlideKinetics paketin konumunu Chrome’da **53 kez ölçtü**. PowerPoint’te yatay hareket için **20 anahtar kare** oluşturdu. Grafikteki noktalar tarayıcı ölçümlerini, eşkenar dörtgenler PPTX’ten okunan anahtar kareleri gösteriyor.

![HTML animasyonundan PowerPoint’e hareket aktarımı. 320 piksellik yoldan alınan 53 ölçüm, 20 anahtar kareye dönüşüyor.](examples/motion-tr.svg)

[Örnek sunumda](examples/dispatch.pptx) **Animasyon Bölmesi**’ni aç. Her tıklamada paket ilerlerken teslimat durumu da güncelleniyor. [Hareket ölçümünün ayrıntıları](references/how-it-works.md)

## Tabloyu düzenle, kendi temanı uygula

[İki slaytlık örnekte](examples/dispatch.html) **27 düzenlenebilir metin öğesi, bir PowerPoint tablosu ve üç tıklama grubu** var. Solda özgün tabloyu, sağda üç şirket şablonundan alınan renk ve yazı tiplerini görüyorsun. İzmir satırındaki hücreyi her sürümde düzenleyebilirsin.

![Soldaki özgün sipariş tablosunun yanında Mulberry, Forest ve Iris temalarının renk ve yazı tipi değişimleri.](examples/powerpoint-themes.gif)

[Şirket temasını uygula](#şirket-şablonunun-renk-ve-fontlarını-nasıl-uygularım)

## Sonucu kaynak HTML ile karşılaştır

Çevrimdışı rapor, tarayıcıdaki sunumu, yakalanan nesneleri ve son PPTX dosyasını karşılaştırır. Test kopyasında bir etiketi sildik, başlığı **160 piksel sağa** kaydırdık ve Arial yerine Georgia kullandık. Aşağıdaki görselde `report.json` dosyasındaki üç bulguyu PowerPoint görüntüleri üzerinde işaretledik.

![Özgün slayt ve test kopyası. Raporda kaybolan etiket, yüzde 12,5 konum farkı ve değişen başlık yazı tipi görülüyor.](examples/report-tr.png)

<details>
<summary>Örneği nasıl doğruladık ve hangi testleri yaptık?</summary>

Chrome ve masaüstü PowerPoint kayıtlarını her ilerlemede eşleştirdik. PowerPoint ilk slaytta sırasıyla 0, 1, 2 ve 3 adımlarını gösterdi. Bir sonraki ilerlemede ikinci slayt açıldı. Son kare için kopyadaki bir hücreyi `python-pptx` ile değiştirip sonucu PowerPoint’te görüntüledik.

Otomatik Windows testi salt okunur sunumu pencere moduna geçiremedi. Kaydı, slayt ve animasyon XML’i aynı olan geçici bir kopyadan aldık. İndirilebilir raporda otomatik oynatıcı kontrolleri **doğrulanamadı** olarak görünüyor.

Windows ve Python 3.12 ile üç örnek sunumun öz testi ve [sekiz kabul testi grubundaki](scripts/acceptance.py) 126 kontrolün tamamı geçti. Testler tıklama sırasını, eksik nesneleri, yazı tipi değişikliklerini, slayt boyutlarını, temaları, medyayı ve tekrarlanan dönüşümleri kapsıyor.

</details>

<details>
<summary>Video örneği · Aynı MP4 için farklı oynatma ayarları</summary>

SlideKinetics doğrudan erişilebilen MP4’ü yeniden kodlamadan sunuma gömer. Slayt gösterisinde soldaki video otomatik başlar ve döngüye girer. Sağdaki videoya tıkladığında aynı klip bir kez oynar. Videoya tıklamak slaydı ilerletmez.

![Masaüstü PowerPoint’te aynı MP4 solda otomatik başlayıp tekrarlanıyor, sağda tıklamayı bekliyor ve bir kez oynuyor.](examples/mp4-playback.gif)

[PowerPoint örneği](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/video-demo.pptx) · [Kaynak HTML](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/test-video.html) · [Özgün video](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/orbit.mp4)

Kaynak örneği açmak için HTML ile videoyu aynı klasöre koy. PowerPoint sunumu tek başına çalışır. GIF’te iki masaüstü PowerPoint kaydını birleştirdik ve tıklama anına işaretçi ekledik.

Sessiz oynatmada da özgün ses ve dosya bilgileri korunur. Erişilemeyen veya desteklenmeyen bir kaynak sabit kareye dönüşürse raporda uyarı görürsün. [Video ayarları ve sınırlar](SKILL.md#embed-html-video)

</details>

## Codex’te nasıl kullanılır?

[Skill paketini](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) ZIP olarak açıp içindeki klasörü projenin `.agents/skills/` dizinine yerleştir. Dosya yolu `.agents/skills/slidekinetics-html-to-pptx/SKILL.md` olmalı. Codex’in kullandığı Python ortamında aşağıdaki bağımlılıkları kur. [Codex skill dizinleri](https://developers.openai.com/codex/skills/)

```bash
python -m pip install playwright python-pptx fonttools lxml Pillow brotli
```

Projende `sunum.html` varsa şu isteği deneyebilirsin.

> $slidekinetics-html-to-pptx ile sunum.html dosyasını PowerPoint’e çevir. Metinleri, şekilleri ve tabloları düzenlenebilir tut. Animasyonları, tıklama sırasını, medyayı ve konuşmacı notlarını koru. Görsele dönüşen veya kontrol etmem gereken öğeleri raporda belirt. PPTX’i ve karşılaştırma raporunu ver.

## Komut satırında teslimat örneğini çalıştır

Python 3.9 veya üzeri ile Chrome, Edge ya da Chromium kullan. Tarayıcıyı kurman gerekiyorsa `python -m playwright install chromium` komutunu çalıştır. Dönüştürme sırasında sunumdaki JavaScript çalışacağı için güvendiğin HTML dosyalarını kullan.

```bash
git clone https://github.com/ertekinozturgut/slidekinetics-html-to-pptx.git
cd slidekinetics-html-to-pptx
python -m pip install playwright python-pptx fonttools lxml Pillow brotli
python scripts/capture.py assets/demo-tr.html -o work --probe
python scripts/capture.py assets/demo-tr.html -o work
python scripts/build.py work -o teslimat.pptx
python scripts/check.py teslimat.pptx
python scripts/report.py teslimat.pptx assets/demo-tr.html work
```

[Teslimat sunumunu indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/teslimat.pptx) · [Teslimat raporunu indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/teslimat-raporu.html)

Bu örnekte beş slayt var. İkinci slaytta üç tıklama, dördüncü slaytta canlı sayacın yanında bir tıklama beklenir. `teslimat.pptx` ile `work/report/report.html` dosyalarını aç. Programatik kontrol için `work/report/report.json` çıktısını kullan.

## Şirket şablonunun renk ve fontlarını nasıl uygularım?

```bash
python scripts/build.py work -o kurumsal.pptx --template sirket.pptx --theme-mode both
python scripts/report.py kurumsal.pptx assets/demo-tr.html work
```

`colors` renkleri, `fonts` başlık ve gövde yazı tiplerini, `both` ikisini birlikte uygular. Şirket sunumundaki örnek slaytlar, logolar ve yerleşimler aktarım kapsamı dışındadır. Yeni fontun satırları nasıl etkilediğini rapordan kontrol et.

## Dönüşümü kontrol et

Klavye ile ilerleyen tek dosyalık HTML sunumları, reveal.js ve Swiper için önce `--probe` ile slayt sayısını ve tıklama adımlarını kontrol et. Özel bir sunumda slaytları `--slides ".my-slide"`, ilerleme tuşunu `--key Space` ile tanımlayabilirsin.

- **Boyut ve yazı tipleri** · Boyut otomatik algılanır. Sabit oranı olmayan sayfalarda varsayılan 1920 × 1080’dir. Elle belirlemek için `--size 1024x768` kullan. Yazı tipi değişimlerini, satır kaymalarını ve taşmaları raporda görebilirsin.
- **Oynatma** · Windows’ta masaüstü PowerPoint kuruluysa rapor komutuna `--powerpoint` ekleyebilirsin. Ayrı bir pencerede sunumun kopyası açılır. Her kontrolün sonucunu ayrı oku. Sıfır çıkış koduyla tamamlanan raporda da çalıştırılamayan oynatma testleri olabilir.
- **Sınırlar** · Sayaçlar sabit bir değer gösterir. Fareyle üzerine gelme etkileşimleri tarayıcıda kalır. SVG grafikler şekillere, canvas grafikler resimlere dönüşebilir.

[Tüm seçenekler](SKILL.md) · [Dönüşümün çalışma biçimi](references/how-it-works.md) · [Sorun giderme](references/troubleshooting.md)
