# TKGM Chrome ↔ Python Köprüsü

Bu ekleme mevcut `app.py` dosyasına dokunmaz. Eklenti ve Python yardımcı modülü ayrı klasörlerdedir.

## 1. Chrome eklentisini yükleme

1. Bu depodaki `tkgm_chrome_eklenti` klasörünü bilgisayarınıza indirin.
2. Chrome'da `chrome://extensions` adresini açın.
3. Sağ üstten **Geliştirici modu**nu açın.
4. **Paketlenmemiş öğe yükle** deyip `tkgm_chrome_eklenti` klasörünü seçin.
5. TKGM Parsel Sorgu sayfasını yenileyin ve e-Devlet oturumunuzla giriş yapın.

Eklenti, TKGM sayfasının kendi yaptığı yetkili isteklerdeki Bearer başlığını yalnızca sayfa belleğinde yakalar. Token diske yazılmaz, Python'a veya GitHub'a gönderilmez. Sorgu aynı açık TKGM sayfası bağlamından yapılır.

## 2. Python tarafı

Bu depodaki `tkgm_kopru` klasörünü masaüstü programının Python dosyalarının yanına kopyalayın. Test için:

```powershell
python -m tkgm_kopru.deneme
```

Örnek test:
- Mahalle ID: `153952`
- Ada: boş
- Parsel: `2620`

Uygulama içinden kullanım:

```python
from tkgm_kopru import sorgula

# GUI donmasın diye bunu uygulamanın worker thread'i içinde çağırın.
geojson_veya_tkgm_yaniti = sorgula(153952, "", 2620)
```

Asenkron kullanım:

```python
from tkgm_kopru import sorgula_async

def sonuc_geldi(data, error):
    if error:
        print("TKGM hata:", error)
    else:
        print("TKGM veri:", data)

sorgula_async(153952, "", 2620, sonuc_geldi)
```

## 3. Akış

Python yardımcı modülü sorguyu `127.0.0.1:8765` üzerinde kuyruğa koyar. Chrome eklentisi kuyruğu dinler, açık TKGM sekmesine iletir, TKGM API yanıtını alır ve Python'a geri verir. API adresi v8.1'dir; boş ada `0` olarak gönderilir.

## Güvenlik ve sınırlar

- Yerel HTTP sunucusu yalnızca `127.0.0.1` üzerinde dinler.
- Bearer token kalıcı depolamaya yazılmaz; eklenti kodu tokenı Python'a veya uzak bir sunucuya göndermez.
- Eklenti yalnızca `parselsorgu.tkgm.gov.tr` sekmesinde çalışır.
- İlk yetkili TKGM isteği yakalanmadan sorgu gönderilirse açıklayıcı hata döner; TKGM sekmesini yenileyip oturumun açık olduğundan emin olun.
- Bu commit, Python yardımcı modülünü ve Chrome eklentisini depoya ekler; mevcut `app.py` içindeki sorgu ekranına otomatik entegrasyon yapmaz. Bunun için uygulamanın sorgu çağrısının bu yardımcı modüle bağlanması gerekir.
