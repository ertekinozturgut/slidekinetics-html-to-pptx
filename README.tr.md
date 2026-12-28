# SlideKinetics · Animasyonlu HTML sunumlarını PowerPoint’e çevir

SlideKinetics, HTML sunumunu tarayıcıda oynatır ve nesnelerin hareketini ölçer. Desteklenen efektleri ve tıklama sırasını **düzenlenebilir bir PowerPoint dosyasına (.pptx)** aktarır. Codex skill’i olarak veya komut satırından kendi bilgisayarında kullanabilirsin.

[Skill’i indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/slidekinetics-html-to-pptx.skill) · [Teslimat örneğini incele](assets/demo-tr.html)

![Solda Chrome’daki HTML sunumu, sağda masaüstü PowerPoint. Üç tıklamayla paket ilerliyor, başlık ve saat değişiyor. Son karede PowerPoint kopyasındaki İzmir satırı düzenleniyor.](examples/html-to-powerpoint.gif)

**Sarı paketi takip et.** Üç tıklamada paket teslim ediliyor. Dördüncü ilerlemede tablo açılıyor. Son karede PowerPoint kopyasındaki İzmir sipariş sayısını **986’dan 1.015’e** çıkardık. HTML’deki değer hâlâ 986.

[HTML kaynağını indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.html) · [PPTX’i indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch.pptx) · [Örnek raporu indir](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/dispatch-report.html)

## HTML’den PPTX’e hangi öğeler aktarılır?

| HTML sunumunda | PowerPoint’te |
| --- | --- |
| CSS geçişleri ve JavaScript ile hareket eden nesneler | Ölçülen konum, boyut ve dönüş değerleri animasyon karelerine aktarılır. |
| Bir tıklamayla değişen başlık, kaybolan yazı veya hareket eden şekil | Aynı tıklamaya bağlı efektler birlikte çalışır. Sunumun hızını sen belirlersin. |
| Başlık, paragraf, liste ve basit veri tablosu | Metni, yazı biçimini ve tablo hücrelerini PowerPoint’te düzenleyebilirsin. |
| Kutular, çizgiler ve desteklenen SVG çizimleri | Rengini ve boyutunu değiştirebildiğin şekillere dönüşür. |
| Konuşmacı notları | HTML, JSON veya eski bir PPTX’ten alınabilir. |
| Canvas, maske ve bulanıklık gibi karmaşık efektler | İlgili öğe görsele dönüşebilir. Seçtiğin bir döngüyü GIF olarak kaydedebilirsin. |

## Örnek dönüşümde neyi doğruladık?

İki slaytta üç tıklama grubu ve bir PowerPoint tablosu oluştu. Dosyada resim sayısı sıfır. Rapor, tablo hücreleri dâhil 27 metin öğesinin tamamının düzenlenebilir olduğunu gösterdi.

Chrome ve masaüstü PowerPoint kayıtlarını her ilerlemede eşleştirdik. PowerPoint ilk slaytta sırasıyla 0, 1, 2 ve 3 adımlarını gösterdi. Dördüncü ilerlemede ikinci slayda geçti. Son kareyi oluşturmak için bir kopyadaki tablo hücresini `python-pptx` ile değiştirdik ve sonucu PowerPoint’te görüntüledik.

<details>
<summary>Test ortamı ve kapsamı</summary>

Bu bilgisayarda paketin Windows testi salt okunur sunumun pencere ayarını değiştiremedi. GIF için geçici kopyayı pencere modunda açtık. Slayt ve animasyon XML’i indirilen örnekle aynıydı. Raporda otomatik oynatıcı kontrolleri “doğrulanamadı” olarak görünüyor. Oynatma kaydını ayrıca aldık.

Windows ve Python 3.12 ile üç örnek sunum öz testi geçti. [Yedi kabul testi grubunda](scripts/acceptance.py) iki çalıştırmada 120 kontrol geçti. Bunlar arasında kayıp nesne, yanlış font, eksik efekt, canlı sayacın yanında değişen metin ve farklı slayt oranları var.

</details>

## Aynı tablo, üç şirket teması

Solda özgün PowerPoint tablosu, sağda üç farklı şablonla oluşturduğumuz sürümler var. Her birinde renkleri ve yazı tiplerini şablondan aldık. İzmir satırındaki **986** değerini her üç sürümde de doğrudan düzenleyebilirsin.

![Soldaki özgün sipariş tablosunun yanında Mulberry, Forest ve Iris temalarının renk ve yazı tipi değişimleri.](examples/powerpoint-themes.gif)

## Kalite raporu hangi farkları yakalar?

Test kopyasının ikinci slaydında üst etiketi sildik, başlığı **160 piksel sağa** kaydırdık ve Arial yerine Georgia kullandık. Aşağıdaki görsel, raporun bu slaytta bulduğu üç farkı PowerPoint görüntüleri üzerinde işaretliyor.

![Özgün slayt ve test kopyası. Raporda kaybolan etiket, yüzde 12,5 konum farkı ve değişen başlık yazı tipi görülüyor.](examples/report-tr.png)

## Codex’te nasıl kullanılır?

[Skill paketini](https://github.com/ertekinozturgut/slidekinetics-html-to-pptx/releases/download/launch/slidekinetics-html-to-pptx.skill) ZIP olarak açıp içindeki klasörü projenin `.agents/skills/` dizinine yerleştir. Dosya yolu `.agents/skills/slidekinetics-html-to-pptx/SKILL.md` olmalı. Codex’in kullandığı Python ortamında aşağıdaki bağımlılıkları kur. [Codex skill dizinleri](https://developers.openai.com/codex/skills/)

```bash
python -m pip install playwright python-pptx fonttools lxml Pillow brotli
```

Projendeki `sunum.html` için örnek istek

> $slidekinetics-html-to-pptx ile sunum.html dosyasını düzenlenebilir PowerPoint’e çevir. Tıklama sırasını ve konuşmacı notlarını koru. Resme dönüşen öğeleri göster. PPTX’i ve karşılaştırma raporunu ver.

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
