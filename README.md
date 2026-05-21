# RTF to PDF Dönüştürücü

Bu proje, RTF formatındaki bir belgeyi PDF dosyasına dönüştüren küçük bir Python
uygulamasıdır. Dönüştürme işlemi Microsoft Word, Pages, LibreOffice, ReportLab,
PyPDF veya başka bir harici PDF kütüphanesi kullanılmadan yapılır.

Kod özellikle bu klasörde verilen `v4.rtf` örneğini `v4.pdf` referansına yakın
şekilde `output.pdf` olarak üretmek için geliştirilmiştir.

## Çalışma Adımları

1. RTF dosyası tokenlara ayrılır.
2. RTF kontrol kelimeleri bir durum makinesiyle ayrıştırılır.
3. Ara bir belge modeli oluşturulur.
4. Metin, görseller ve tablolar sayfalara yerleştirilir.
5. PDF nesne yapısı doğrudan Python ile yazılır.
6. Türkçe karakterlerin doğru görünmesi için TrueType fontlar PDF içine gömülür.

## Kullanım

```bash
python3 rtf_to_pdf.py v4.rtf output.pdf
```

Bu komut `v4.rtf` dosyasını okur ve `output.pdf` dosyasını yeniden oluşturur.

Başka bir RTF dosyası çevirmek için aynı komut yapısı kullanılabilir:

```bash
python3 rtf_to_pdf.py input.rtf output.pdf
```

Ancak bu dönüştürücü genel amaçlı tam bir Word alternatifi değildir. Desteklediği
RTF özellikleri aşağıdaki listeyle sınırlıdır. Daha karmaşık RTF dosyalarında
sayfa düzeni veya bazı biçimler Word ile birebir aynı çıkmayabilir.

## Fontlar

Referans PDF ile en yakın sonucu almak için aynı TrueType fontların kullanılması
gerekir. Bu örnekteki referans belge Aptos fontuyla oluşturulmuştur.

Dönüştürücü fontları şu sırayla arar:

1. `--font-dir` ile verilen klasör
2. `RTF_TO_PDF_FONT_DIR` ortam değişkeni
3. Proje içindeki `fonts/` klasörü
4. Bilgisayardaki yaygın sistem fontu klasörleri

Örnek:

```bash
python3 rtf_to_pdf.py v4.rtf output.pdf --font-dir ./fonts
```

Aptos bulunamazsa program DejaVu Sans, Liberation Sans veya Arial fontlarına
geri döner. Böylece Microsoft Word kurulu olmayan bilgisayarlarda da çalışabilir.

## Desteklenen RTF Özellikleri

- Paragraflar ve metin parçaları
- Kalın, italik ve altı çizili yazı
- Yazı boyutları
- Sola, sağa, ortaya ve iki yana hizalama
- Paragraf girintileri ve paragraf aralıkları
- Otomatik satır kırma ve sayfalama
- CP1254 kodlamasıyla Türkçe karakterler
- TrueType fontları PDF içine gömme
- RTF içindeki JPEG görselleri okuma
- Basit tablo satırlarını PDF tablosuna dönüştürme

## Beklenen Çıktı

Bu proje için beklenen komut:

```bash
python3 rtf_to_pdf.py v4.rtf output.pdf
```

Üretilen `output.pdf`, `v4.pdf` ile aynı sayfa sayısına ve aynı sayfa boyutuna
sahip olmalıdır.
