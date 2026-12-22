# İş Takip bağlantılı Parsel Sorgu

Bu dalda İş Takip `main` dalındaki `parsel_sorgu_modulu.py` dosyasının birebir kopyası bulunur. İş Takip ana deposu bu çalışma sırasında değiştirilmez.

## İş Takip → Parsel Sorgu veri sözleşmesi

Başlatıcı `parsel_baslat.py` şu iki argümanı alır:

1. JSON dosyası: `[[work_id, mahalle, ada_parsel], ...]`
2. İş Takip veritabanının tam yolu.

Parsel penceresi açıldığında açık iş kayıtlarını arka planda alır; mahalle adlarını TKGM'nin resmi listesiyle eşleştirir. Bir kayıtta birden fazla parsel yazıyorsa yalnızca ilk parsel aktarılır. İş Takip'teki mahalle ve iş kaydı değiştirilmez.

Sorgu sonuçları aynı veritabanındaki `parsel_kontrol` tablosuna `work_id` üzerinden yazılır. Böylece İş Takip sonuçları kendi ekranında okuyabilir. Geri bildirim özeti de `sonuc_geri_cagir(work_id, ozet)` sözleşmesini korur.

## TKGM sorgu akışı

- Parsel verisi `tkgm_chrome_eklenti` üzerinden, açık ve oturum açılmış TKGM Chrome sekmesinden alınır.
- Python köprüsü `127.0.0.1:8765` adresinde ilk parsel sorgusunda otomatik başlatılır.
- İl/ilçe/mahalle listeleri mevcut önbellekli HTTP akışını kullanır.
- Bearer token Python'a aktarılmaz; eklenti token'ı kendi oturum depolamasında tutar.

## Çalıştırma

İş Takip'in gönderdiği JSON ve veritabanı yolu ile:

```powershell
python parsel_baslat.py "kaynak.json" "C:\\...\\imar_kayitlari.db"
```

Gerekli Python paketleri: `PySide6`, `requests`, `openpyxl`. Chrome eklentisi etkin olmalı ve TKGM sekmesinde oturum açık olmalıdır.
