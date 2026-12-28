# SlideKinetics · Hareket yakalama ve gömülü MP4 ile HTML’den PowerPoint’e

Animasyonlu HTML sunumlarını **düzenlenebilir PowerPoint dosyalarına (.pptx)** dönüştür. SlideKinetics, CSS ve JavaScript ile hareket eden nesneleri Chrome’da ölçer ve desteklenen hareketleri **PowerPoint’in kendi animasyonlarıyla** oluşturur. **Özgün MP4 dosyalarını** otomatik oynatma, döngü ve tıklamayla başlatma ayarlarıyla birlikte sunuma gömer. Codex skill’i olarak veya komut satırından çalışır.

[Skill’i indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) · [MP4 örneğini indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/video-demo.pptx) · [Teslimat örneğini incele](assets/demo-tr.html)

![Solda Chrome’daki HTML sunumu, sağda masaüstü PowerPoint. Üç tıklamayla paket ilerliyor, başlık ve saat değişiyor. Son karede PowerPoint kopyasındaki İzmir satırı düzenleniyor.](examples/html-to-powerpoint.gif)

**Sarı paketi takip et.** Üç tıklamada paket teslim ediliyor. Dördüncü ilerlemede tablo açılıyor. Son karede PowerPoint kopyasındaki İzmir sipariş sayısını **986’dan 1.015’e** çıkardık. HTML’deki değer hâlâ 986.

[HTML kaynağını indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) · [PPTX’i indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx) · [Örnek raporu indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch-report.html)

## HTML’deki hareket PowerPoint animasyonuna nasıl dönüşüyor?

İlk tıklamada paket **320 piksel** ilerliyor. Hızlı başlıyor ve hedefine yaklaşırken yavaşlıyor. SlideKinetics bu hareket için Chrome’da **53 konum ölçtü** ve PowerPoint’e **20 yatay konum anahtar karesi** yazdı. Grafikteki noktalar tarayıcı ölçümlerini, baklavalar PPTX dosyasından okunan anahtar kareleri gösteriyor.

![HTML animasyonundan PowerPoint’e hareket aktarımı. 320 piksellik yoldan alınan 53 ölçüm, 20 anahtar kareye dönüşüyor.](examples/motion-tr.svg)

[Paket örneğini](examples/dispatch.pptx) PowerPoint’te açıp **Animasyon Bölmesi**’ni incele. Her tıklamada paketin hareketiyle teslimat durumu birlikte değişiyor. [Hareket ölçümünün ayrıntıları](references/how-it-works.md)

## MP4, yeniden kodlanmadan PowerPoint’e gömülüyor mu?

**Evet.** SlideKinetics, MP4 dosyasının tamamını PPTX’in içine kopyalar. Önizleme karesi ayrı tutulur. Sunumu tek dosya olarak gönderebilir ve videoyu çevrimdışı oynatabilirsin.

![Masaüstü PowerPoint’te aynı MP4 solda otomatik başlayıp tekrarlanıyor, sağda tıklamayı bekliyor ve bir kez oynuyor.](examples/mp4-playback.gif)

[PowerPoint örneğini indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/video-demo.pptx) · [HTML’yi indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/test-video.html) · [Özgün MP4’ü indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/orbit.mp4)

PPTX’i **Slayt Gösterisi** modunda aç. Soldaki klip otomatik başlar ve döngüye girer. Sağdaki videoya tıkladığında klip bir kez oynar. İkinci slaytta sağdaki videoya tıklayarak döngüyü başlat, ardından **sağ ok** tuşuyla metni değiştir. Videoya tıklamak slaydı ilerletmez. GIF’te masaüstü PowerPoint’ten aldığımız iki kaydı birleştirdik ve tıklama anına bir işaretçi ekledik.

| HTML’deki video | PowerPoint’te oynatma |
| --- | --- |
| `<video src="orbit.mp4" autoplay muted loop></video>` | Otomatik başlar, sessiz oynar ve tekrar eder. |
| `<video src="orbit.mp4" controls></video>` | Videoya tıklayınca bir kez oynar. |
| `<video src="orbit.mp4" loop controls></video>` | Tıklayınca döngüye girer. Tekrar tıklayınca duraklar. |

**Tek dosya, dört oynatıcı.** İki slaytlık örnekte MP4’ün tek kopyası var. SHA-256 özeti özgün dosyayla aynı. Rapor her video için dosya içeriğini, önizlemeyi, başlatma ayarlarını, döngüyü, sessiz modu ve ses düzeyini kontrol eder. Dört oynatma biçimini Windows’ta masaüstü PowerPoint ile ayrıca sınadık.

<details>
<summary>Kendi videolu HTML sunumunu dönüştür</summary>

Görünür bir `<video>` öğesinde doğrudan MP4 adresi veya iç içe bir `<source>` öğesi kullan. İndirdiğin HTML ile MP4’ü aynı klasöre koy. Bağımlılıkları kurduktan sonra deponun ana klasöründe örneği çalıştır.

```bash
python scripts/capture.py assets/test-video.html -o video-work
python scripts/build.py video-work -o video-demo.pptx
python scripts/report.py video-demo.pptx assets/test-video.html video-work
```

Sessiz oynatmada bile özgün ses ve dosya bilgileri MP4’ün içinde kalır. Erişilemeyen veya desteklenmeyen bir kaynak sabit kareye dönüşebilir. Rapor bu durumu bildirir. Canlı yayınlar, DRM korumalı içerikler ve özel JavaScript kontrolleri tarayıcıda kalır. Video uyumluluğunu sunumu yapacağın bilgisayarda kontrol et.

</details>

## HTML’den PPTX’e hangi öğeler aktarılır?

| HTML sunumunda | PowerPoint’te |
| --- | --- |
| HTML video öğesindeki MP4 | PowerPoint’e gömülü, bağımsız oynatma ayarları olan video. |
| CSS geçişleri ve JavaScript ile hareket eden nesneler | Ölçülen konum, boyut ve dönüş değerleri animasyon karelerine aktarılır. |
| Bir tıklamayla değişen başlık, kaybolan yazı veya hareket eden şekil | Aynı tıklamaya bağlı efektler birlikte çalışır. Sunumun hızını sen belirlersin. |
| Başlık, paragraf, liste ve basit veri tablosu | Metni, yazı biçimini ve tablo hücrelerini PowerPoint’te düzenleyebilirsin. |
| Kutular, çizgiler ve desteklenen SVG çizimleri | Rengini ve boyutunu değiştirebildiğin şekillere dönüşür. |
| Konuşmacı notları | HTML, JSON veya eski bir PPTX’ten alınabilir. |
| Canvas, maske ve bulanıklık gibi karmaşık efektler | İlgili öğe görsele dönüşebilir. Seçtiğin bir döngüyü GIF olarak kaydedebilirsin. |

## Paket teslimatı örneğinde neyi doğruladık?

İki slaytta üç tıklama grubu ve bir PowerPoint tablosu oluştu. Dosyada resim sayısı sıfır. Rapor, tablo hücreleri dâhil 27 metin öğesinin tamamının düzenlenebilir olduğunu gösterdi.

Chrome ve masaüstü PowerPoint kayıtlarını her ilerlemede eşleştirdik. PowerPoint ilk slaytta sırasıyla 0, 1, 2 ve 3 adımlarını gösterdi. Dördüncü ilerlemede ikinci slayda geçti. Son kareyi oluşturmak için bir kopyadaki tablo hücresini `python-pptx` ile değiştirdik ve sonucu PowerPoint’te görüntüledik.

<details>
<summary>Test ortamı ve kapsamı</summary>

Bu bilgisayarda paketin Windows testi salt okunur sunumun pencere ayarını değiştiremedi. GIF için geçici kopyayı pencere modunda açtık. Slayt ve animasyon XML’i indirilen örnekle aynıydı. Raporda otomatik oynatıcı kontrolleri “doğrulanamadı” olarak görünüyor. Oynatma kaydını ayrıca aldık.

Windows ve Python 3.12 ile üç örnek sunum öz testi geçti. [Sekiz kabul testi grubunda](scripts/acceptance.py) 126 kontrolün tamamı geçti. Video grubunda dosyanın tek bir baytını değiştirdiğimizde ve döngüyü kaldırdığımızda rapor iki hatayı da buldu. Bunlar arasında kayıp nesne, yanlış font, eksik efekt, canlı sayacın yanında değişen metin ve farklı slayt oranları var.

</details>

## Aynı tablo, üç şirket teması

Solda özgün PowerPoint tablosu, sağda üç farklı şablonla oluşturduğumuz sürümler var. Her birinde renkleri ve yazı tiplerini şablondan aldık. İzmir satırındaki **986** değerini her üç sürümde de doğrudan düzenleyebilirsin.

![Soldaki özgün sipariş tablosunun yanında Mulberry, Forest ve Iris temalarının renk ve yazı tipi değişimleri.](examples/powerpoint-themes.gif)

## Kalite raporu hangi farkları yakalar?

Test kopyasının ikinci slaydında üst etiketi sildik, başlığı **160 piksel sağa** kaydırdık ve Arial yerine Georgia kullandık. Aşağıdaki görsel, raporun bu slaytta bulduğu üç farkı PowerPoint görüntüleri üzerinde işaretliyor.

![Özgün slayt ve test kopyası. Raporda kaybolan etiket, yüzde 12,5 konum farkı ve değişen başlık yazı tipi görülüyor.](examples/report-tr.png)

## Codex’te nasıl kullanılır?

[Skill paketini](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/mp4/slidekinetics-html-to-pptx.skill) ZIP olarak açıp içindeki klasörü projenin `.agents/skills/` dizinine yerleştir. Dosya yolu `.agents/skills/slidekinetics-html-to-pptx/SKILL.md` olmalı. Codex’in kullandığı Python ortamında aşağıdaki bağımlılıkları kur. [Codex skill dizinleri](https://developers.openai.com/codex/skills/)

```bash
python -m pip install playwright python-pptx fonttools lxml Pillow brotli
```

Projendeki `sunum.html` için örnek istek

> $slidekinetics-html-to-pptx ile sunum.html dosyasını düzenlenebilir PowerPoint’e çevir. CSS ve JavaScript animasyonlarını yakala. MP4 dosyalarını özgün halleriyle göm. Otomatik oynatma, döngü, tıklama sırası ve konuşmacı notlarını koru. Resme dönüşen öğeleri göster. PPTX’i ve karşılaştırma raporunu ver.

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

- **Boyut ve yazı tipleri** · Boyut otomatik algılanır. Sabit oranı olmayan sayfalarda varsayılan 1920 × 1080’dir. Elle belirlemek için `--size 1024x768` kullan. Yazı tipi değişimlerini, satır kaymalarını ve taşmaları raporda görebilirsin.
- **Oynatma** · Windows’ta masaüstü PowerPoint kuruluysa rapor komutuna `--powerpoint` ekleyebilirsin. Ayrı bir pencerede sunumun kopyası açılır. Her kontrolün sonucunu ayrı oku. Sıfır çıkış koduyla tamamlanan raporda da çalıştırılamayan oynatma testleri olabilir.
- **Sınırlar** · Sayaçlar sabit bir değer gösterir. Fareyle üzerine gelme etkileşimleri tarayıcıda kalır. SVG grafikler şekillere, canvas grafikler resimlere dönüşebilir.

[Tüm seçenekler](SKILL.md) · [Dönüşümün çalışma biçimi](references/how-it-works.md) · [Sorun giderme](references/troubleshooting.md)
