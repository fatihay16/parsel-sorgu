# -*- coding: utf-8 -*-
"""İş Takip içine entegre edilmiş, orijinal Toplu Parsel Sorgulama v2 | TKGM

Her parsel için:
  * parsel AKTİF ise  -> alan ve nitelik gösterilir,
  * parsel PASİF ise  -> "pasife alınmıştır" ibaresi, işlem türü/tarihi ve oluşan YENİ parsellerin
                         tamamı (Parsel Sorgu'daki hareket listesi gibi) gösterilir.
Günlük istek sayacı vardır; üst sınıra gelince toplu sorgu durur. İl/ilçe/mahalle kimlikleri bir kez
çözülüp saklanır (eskiden her parsel için 3 ek istek atılıyordu).
"""
import os, sys, re, json, time, sqlite3, threading, unicodedata, html
from pathlib import Path
from datetime import datetime, date, timedelta
import math
from PySide6.QtCore import (Qt, QThread, Signal, QAbstractTableModel, QModelIndex, QStringListModel, QRectF, QPointF, QTimer,
                            QObject, QEvent, QRect, QSize, QPoint, QPropertyAnimation, QEasingCurve)
from PySide6.QtGui import QColor, QBrush, QPainter, QPen, QFont, QPolygonF, QGuiApplication, QPalette, QShortcut, QKeySequence, QAction, QImage, QPixmap, QPdfWriter, QPageSize, QPageLayout
from PySide6.QtWidgets import (QApplication, QMainWindow, QDialog, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel,
                               QPushButton, QCheckBox, QComboBox, QLineEdit, QGroupBox, QTableView, QTableWidget,
                               QTableWidgetItem, QHeaderView, QProgressBar, QSpinBox, QTabWidget, QPlainTextEdit,
                               QScrollArea, QMessageBox, QFileDialog, QListWidget, QAbstractItemView, QCompleter, QSizePolicy, QFrame, QSplitter, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QMenu, QLayout, QGraphicsView, QGraphicsScene, QGraphicsItem, QGraphicsPolygonItem, QGraphicsSimpleTextItem, QGraphicsPixmapItem)
try:
    import encumen_tema as _et  # ortak kurumsal görünüm (yoksa eski görünüm kullanılır)
except Exception:
    _et = None

import requests
from urllib.parse import urlsplit
from tkgm_kopru import TkgmKopru

# Chrome eklentisi üzerinden kimlik doğrulamalı TKGM parsel sorgusu.
# Köprü sunucusu ilk parsel sorgusunda otomatik başlatılır.
_TKGM_KOPRU = None

def _tkgm_kopru():
    global _TKGM_KOPRU
    if _TKGM_KOPRU is None:
        _TKGM_KOPRU = TkgmKopru(timeout=120.0)
    return _TKGM_KOPRU

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# exe olarak çalışırken veritabanı geçici klasöre değil, exe'nin yanına yazılsın
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "Sonuclar"
DB_PATH = APP_DIR / "parsel_kayitlari.db"
API = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v3.1/api"
WEB = "https://parselsorgu.tkgm.gov.tr/"
HEADERS = {
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
    "Origin": "https://parselsorgu.tkgm.gov.tr",
    "Referer": WEB,
}
TIMEOUT = 25
VARSAYILAN_LIMIT = 90       # günlük istek üst sınırı (TKGM sınırı 100 olduğu için pay bırakıldı)
VARSAYILAN_YENILE_GUN = 3   # Aktif görünen parseller kaç günde bir yeniden kontrol edilsin
BEKLEME_SN = 1.2            # istekler arası bekleme
VARSAYILAN_IL = "Bursa"      # İş Takip aktarımında il/ilçe seçilmemişse kullanılır
VARSAYILAN_ILCE = "Mustafakemalpaşa"

# Mustafakemalpaşa için kullanıcı tarafından sağlanan doğrulanmış TKGM mahalle listesi (129 kayıt).
MUSTAFAKEMALPASA_MAHALLELER = [
    {
        "text": "Ada",
        "id": 153724
    },
    {
        "text": "Ağaçlı",
        "id": 154684
    },
    {
        "text": "Akarca",
        "id": 133741
    },
    {
        "text": "Akçapınar",
        "id": 155708
    },
    {
        "text": "Alacaat",
        "id": 134247
    },
    {
        "text": "Aliseydi",
        "id": 154474
    },
    {
        "text": "Alpağut",
        "id": 157317
    },
    {
        "text": "Aralık",
        "id": 134817
    },
    {
        "text": "Aşağıbali",
        "id": 151372
    },
    {
        "text": "Atariye",
        "id": 152113
    },
    {
        "text": "Atatürk",
        "id": 134686
    },
    {
        "text": "Ayaz",
        "id": 154843
    },
    {
        "text": "Bahariye",
        "id": 153206
    },
    {
        "text": "Behram",
        "id": 157146
    },
    {
        "text": "Boğazköy",
        "id": 157304
    },
    {
        "text": "Bostandere",
        "id": 153932
    },
    {
        "text": "Bük",
        "id": 203052
    },
    {
        "text": "Çakallar",
        "id": 133990
    },
    {
        "text": "Çaltılıbük",
        "id": 153551
    },
    {
        "text": "Camandar",
        "id": 136513
    },
    {
        "text": "Çamlıca",
        "id": 153195
    },
    {
        "text": "Çardakbelen",
        "id": 134954
    },
    {
        "text": "Çavuş",
        "id": 154942
    },
    {
        "text": "Çeltikçi",
        "id": 134687
    },
    {
        "text": "Çırpan",
        "id": 151562
    },
    {
        "text": "Çiviliçam",
        "id": 153770
    },
    {
        "text": "Çömlekçi",
        "id": 157194
    },
    {
        "text": "Çördük",
        "id": 153274
    },
    {
        "text": "Dallıca",
        "id": 154979
    },
    {
        "text": "Demirdere",
        "id": 153747
    },
    {
        "text": "Demireli",
        "id": 155946
    },
    {
        "text": "Dere",
        "id": 154513
    },
    {
        "text": "Derecik",
        "id": 154475
    },
    {
        "text": "Derekadı",
        "id": 134065
    },
    {
        "text": "Devecikonağı",
        "id": 153391
    },
    {
        "text": "Doğanalan",
        "id": 151764
    },
    {
        "text": "Doğancı",
        "id": 154238
    },
    {
        "text": "Döllük",
        "id": 135062
    },
    {
        "text": "Dorak",
        "id": 152307
    },
    {
        "text": "Durumtay",
        "id": 153748
    },
    {
        "text": "Eskibalçık",
        "id": 154487
    },
    {
        "text": "Eskikızılelma",
        "id": 155752
    },
    {
        "text": "Fevzidede",
        "id": 155430
    },
    {
        "text": "Fındıcak",
        "id": 151576
    },
    {
        "text": "Garipçetekke",
        "id": 151563
    },
    {
        "text": "Güller",
        "id": 155144
    },
    {
        "text": "Güllüce",
        "id": 153082
    },
    {
        "text": "Gündoğdu",
        "id": 151917
    },
    {
        "text": "Güveçdere",
        "id": 157544
    },
    {
        "text": "Güvem",
        "id": 157004
    },
    {
        "text": "Hacıahmet",
        "id": 133742
    },
    {
        "text": "Hacıali",
        "id": 155631
    },
    {
        "text": "Hamidiye",
        "id": 155632
    },
    {
        "text": "Hamidiyeköyü",
        "id": 203772
    },
    {
        "text": "Hamzabey",
        "id": 133966
    },
    {
        "text": "Hisaraltı",
        "id": 133824
    },
    {
        "text": "İlyasçılar",
        "id": 151390
    },
    {
        "text": "İnatlar",
        "id": 153436
    },
    {
        "text": "İncealipınar",
        "id": 133851
    },
    {
        "text": "Işıklar",
        "id": 151399
    },
    {
        "text": "Kabulbaba",
        "id": 154578
    },
    {
        "text": "Kadirçeşme",
        "id": 157330
    },
    {
        "text": "Kapaklıoluk",
        "id": 154943
    },
    {
        "text": "Karacalar",
        "id": 155046
    },
    {
        "text": "Karaköy",
        "id": 134545
    },
    {
        "text": "Karaoğlan",
        "id": 155169
    },
    {
        "text": "Karaorman",
        "id": 155158
    },
    {
        "text": "Karapınar",
        "id": 153951
    },
    {
        "text": "Kavaklı",
        "id": 153952
    },
    {
        "text": "Kayabaşı",
        "id": 136526
    },
    {
        "text": "Kazanpınar",
        "id": 155358
    },
    {
        "text": "Keltaş",
        "id": 153217
    },
    {
        "text": "Kestelek",
        "id": 155341
    },
    {
        "text": "Killik",
        "id": 154709
    },
    {
        "text": "Kocakoru",
        "id": 154969
    },
    {
        "text": "Kömürcükadı",
        "id": 153049
    },
    {
        "text": "Körekem",
        "id": 152986
    },
    {
        "text": "Kösehoroz",
        "id": 155170
    },
    {
        "text": "Kosova",
        "id": 155477
    },
    {
        "text": "Koşuboğazı",
        "id": 135074
    },
    {
        "text": "Koşuboğazı(Afet)",
        "id": 203779
    },
    {
        "text": "Kumkadı",
        "id": 151734
    },
    {
        "text": "Kurşunlu",
        "id": 153083
    },
    {
        "text": "Lalaşahin",
        "id": 151361
    },
    {
        "text": "Lütfiye",
        "id": 154710
    },
    {
        "text": "Melik",
        "id": 157331
    },
    {
        "text": "Muradiyesarnıç",
        "id": 134234
    },
    {
        "text": "Ocaklı",
        "id": 154861
    },
    {
        "text": "Ömeraltı",
        "id": 135075
    },
    {
        "text": "Onaç",
        "id": 134953
    },
    {
        "text": "Orhaniye",
        "id": 155957
    },
    {
        "text": "Ormankadı",
        "id": 134389
    },
    {
        "text": "Orta",
        "id": 153285
    },
    {
        "text": "Osmaniye",
        "id": 154267
    },
    {
        "text": "Ovaazatlı",
        "id": 153462
    },
    {
        "text": "Paşalar",
        "id": 152125
    },
    {
        "text": "Sabribey",
        "id": 154929
    },
    {
        "text": "Şapçı",
        "id": 134408
    },
    {
        "text": "Sarımustafalar",
        "id": 151564
    },
    {
        "text": "Şehriman",
        "id": 153909
    },
    {
        "text": "Selimiye",
        "id": 135181
    },
    {
        "text": "Şerefiye",
        "id": 153390
    },
    {
        "text": "Şevketiye",
        "id": 153792
    },
    {
        "text": "Şeyhmüftü",
        "id": 133850
    },
    {
        "text": "Sincansarnıç",
        "id": 155570
    },
    {
        "text": "Soğucak",
        "id": 135199
    },
    {
        "text": "Soğukpınar",
        "id": 153924
    },
    {
        "text": "Söğütalan",
        "id": 154568
    },
    {
        "text": "Sünlük",
        "id": 152126
    },
    {
        "text": "Taşköprü",
        "id": 152871
    },
    {
        "text": "Taşpınar",
        "id": 155695
    },
    {
        "text": "Tepecik",
        "id": 154930
    },
    {
        "text": "Tırnova",
        "id": 153749
    },
    {
        "text": "Üçbeyli",
        "id": 152286
    },
    {
        "text": "Uğurlupınar",
        "id": 151584
    },
    {
        "text": "Viraca",
        "id": 155533
    },
    {
        "text": "Yalıntaş",
        "id": 155179
    },
    {
        "text": "Yamanlı",
        "id": 154501
    },
    {
        "text": "Yavelli",
        "id": 157527
    },
    {
        "text": "Yaylaçayır",
        "id": 153218
    },
    {
        "text": "Yeni",
        "id": 136497
    },
    {
        "text": "Yenibalçık",
        "id": 153771
    },
    {
        "text": "Yenice",
        "id": 135189
    },
    {
        "text": "Yenikızılelma",
        "id": 153561
    },
    {
        "text": "Yeşilova",
        "id": 153573
    },
    {
        "text": "Yoncaağaç",
        "id": 154931
    },
    {
        "text": "Yukarıbali",
        "id": 152099
    },
    {
        "text": "Yumurcaklı",
        "id": 155753
    },
    {
        "text": "Züferbey",
        "id": 154459
    }
]


YENI_SUTUNLAR = {"pasif_mesaj": "TEXT", "islem_turu": "TEXT", "islem_tarihi": "TEXT", "yeni_parseller": "TEXT",
                 "hareketler": "TEXT", "ham_parsel": "TEXT", "ham_hareket": "TEXT", "devam_parseller": "TEXT", "tkgm_mahalle": "TEXT"}
SUTUNLAR = ["il", "ilce", "mahalle", "ada", "parsel", "mahalle_id", "alan", "nitelik", "koordinatlar", "map_file",
            "status", "detail", "updated"] + list(YENI_SUTUNLAR)


class LimitHatasi(RuntimeError):
    pass


class ErisimHatasi(RuntimeError):
    pass


# ------------------------------------------------------------------ veritabanı
_SEMA_HAZIR = set()


def db():
    con = sqlite3.connect(DB_PATH, timeout=20)
    con.execute("PRAGMA synchronous=NORMAL")
    if str(DB_PATH) in _SEMA_HAZIR:
        return con
    con.execute("""CREATE TABLE IF NOT EXISTS parcels (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        il TEXT, ilce TEXT, mahalle TEXT, ada TEXT, parsel TEXT,
        mahalle_id TEXT, alan TEXT, nitelik TEXT, koordinatlar TEXT,
        map_file TEXT, status TEXT, detail TEXT, updated TEXT,
        UNIQUE(il,ilce,mahalle,ada,parsel)
    )""")
    var = {r[1] for r in con.execute("PRAGMA table_info(parcels)")}
    for k, t in YENI_SUTUNLAR.items():  # eski veritabanını bozmadan yeni sütunları ekle
        if k not in var:
            con.execute(f"ALTER TABLE parcels ADD COLUMN {k} {t}")
    con.execute("CREATE TABLE IF NOT EXISTS ayar (k TEXT PRIMARY KEY, v TEXT)")
    con.execute("CREATE TABLE IF NOT EXISTS sayac (gun TEXT PRIMARY KEY, adet INTEGER)")
    con.execute("CREATE TABLE IF NOT EXISTS liste_onbellek (url TEXT PRIMARY KEY, veri TEXT)")
    # İş Takip bağlantısı: hangi iş kaydı hangi parselle ilişkili (bir parsel birden çok işe bağlı olabilir)
    con.execute("""CREATE TABLE IF NOT EXISTS is_parsel_bag (
        work_id INTEGER, il TEXT, ilce TEXT, mahalle TEXT, ada TEXT, parsel TEXT, kaynak_metin TEXT, aktarim TEXT,
        PRIMARY KEY (work_id, il, ilce, mahalle, ada, parsel))""")
    # İş Takip'teki mahalle adı -> TKGM resmi mahalle (bir kez seçilir, hatırlanır; İş Takip'teki ad değişmez)
    con.execute("""CREATE TABLE IF NOT EXISTS mahalle_esleme (
        il TEXT, ilce TEXT, kaynak_norm TEXT, tkgm_mahalle TEXT, mahalle_id TEXT,
        PRIMARY KEY (il, ilce, kaynak_norm))""")
    con.commit()
    _SEMA_HAZIR.add(str(DB_PATH))
    return con


def ayar_oku(k, varsayilan=""):
    con = db()
    r = con.execute("SELECT v FROM ayar WHERE k=?", (k,)).fetchone()
    con.close()
    return r[0] if r and r[0] is not None else varsayilan


def ayar_yaz(k, v):
    con = db()
    con.execute("INSERT OR REPLACE INTO ayar VALUES (?,?)", (k, str(v)))
    con.commit()
    con.close()


def limit_degeri():
    try:
        return max(int(ayar_oku("gunluk_limit", VARSAYILAN_LIMIT)), 1)
    except ValueError:
        return VARSAYILAN_LIMIT


def sayac_oku():
    con = db()
    r = con.execute("SELECT adet FROM sayac WHERE gun=?", (date.today().isoformat(),)).fetchone()
    con.close()
    return r[0] if r else 0


def sayac_artir():
    con = db()
    con.execute("INSERT INTO sayac VALUES (?,1) ON CONFLICT(gun) DO UPDATE SET adet=adet+1", (date.today().isoformat(),))
    con.commit()
    con.close()


# ------------------------------------------------------------------ servis istekleri
def get_json(url, say=True):
    """Parsel verisini Chrome oturumu üzerinden; idari listeleri mevcut HTTP servisi üzerinden alır."""
    if say:
        if sayac_oku() >= limit_degeri():
            raise LimitHatasi(f"Günlük üst sınıra ({limit_degeri()} istek) ulaşıldı. Yarın devam edin ya da sınırı artırın.")
        sayac_artir()

    # Yalnız /parsel/{mahalleId}/{ada}/{parsel} isteği eklentiye gider.
    # İl/ilçe/mahalle listeleri mevcut, önbellekli HTTP akışını korur.
    yol = urlsplit(url).path.rstrip("/")
    parcalar = yol.split("/")
    if len(parcalar) >= 5 and parcalar[-4] == "parsel":
        _, mahalle_id, ada, parsel = parcalar[-4:]
        try:
            return _tkgm_kopru().sorgula(mahalle_id, ada, parsel)
        except TimeoutError as exc:
            raise ErisimHatasi(str(exc)) from exc
        except Exception as exc:
            raise ErisimHatasi(f"Chrome TKGM köprüsü: {exc}") from exc

    r = requests.get(url, headers=HEADERS, timeout=(6, TIMEOUT))
    if r.status_code == 403:
        raise ErisimHatasi("TKGM erişimi 403 ile reddetti (erişim/limit kısıtı). Bir süre sonra yeniden deneyin.")
    if r.status_code == 429:
        raise ErisimHatasi("TKGM geçici istek sınırına ulaşıldı (429). Daha sonra tekrar deneyin.")
    r.raise_for_status()
    return r.json()


def get_json_onbellekli(url):
    """İl/ilçe/mahalle listeleri nadiren değişir: bir kez çekilip saklanır, sayaca işlenmez."""
    con = db()
    r = con.execute("SELECT veri FROM liste_onbellek WHERE url=?", (url,)).fetchone()
    con.close()
    if r:
        return json.loads(r[0])
    veri = get_json(url, say=False)
    con = db()
    con.execute("INSERT OR REPLACE INTO liste_onbellek VALUES (?,?)", (url, json.dumps(veri, ensure_ascii=False)))
    con.commit()
    con.close()
    return veri


def feature_items(data):
    if isinstance(data, dict) and data.get("type") == "FeatureCollection":
        return [f.get("properties", {}) for f in data.get("features", [])]
    if isinstance(data, list):
        return data
    return []


def norm_ad(x):
    return " ".join(str(x or "").strip().casefold().replace("i̇", "i").split())


def find_id(items, name_keys, wanted):
    w = norm_ad(wanted)
    for item in items:
        name = next((item.get(k) for k in name_keys if item.get(k) not in (None, "")), "")
        if norm_ad(name) == w:
            return item.get("id") or item.get("mahalleKodu") or item.get("ilceKodu")
    matches = []
    for item in items:
        name = next((item.get(k) for k in name_keys if item.get(k) not in (None, "")), "")
        if w and (w in norm_ad(name) or norm_ad(name) in w):
            matches.append(item.get("id") or item.get("mahalleKodu") or item.get("ilceKodu"))
    if len(matches) == 1:
        return matches[0]
    raise RuntimeError(f"'{wanted}' idari birimi TKGM listesinde tekil olarak bulunamadı.")


def mustafakemalpasa_kapsami(il, ilce):
    return norm_mahalle(il) == norm_mahalle("Bursa") and norm_mahalle(ilce) == norm_mahalle("Mustafakemalpaşa")


def mahalle_id_bul(row):
    if row.get("mahalle_id"):
        return row["mahalle_id"]
    con = db()
    kayitlar = con.execute("SELECT il,ilce,mahalle,mahalle_id FROM parcels WHERE mahalle_id IS NOT NULL AND mahalle_id!=''").fetchall()
    con.close()
    hedef = (norm_ad(row["il"]), norm_ad(row["ilce"]), norm_ad(row["mahalle"]))
    for il, ilce, mah, mid in kayitlar:
        if (norm_ad(il), norm_ad(ilce), norm_ad(mah)) == hedef:
            return mid

    if mustafakemalpasa_kapsami(row.get("il"), row.get("ilce")):
        durum, resmi_ad, mid = mahalle_esle(row.get("mahalle"), MUSTAFAKEMALPASA_MAHALLELER)
        if durum == "tamam":
            return mid
        raise RuntimeError(f"'{row.get('mahalle')}' mahallesi 129 kayıtlı TKGM listesinde tekil eşleşmedi; yanlış ID ile sorgu yapılmadı.")

    provinces = feature_items(get_json_onbellekli(f"{API}/idariYapi/ilListe"))
    il_id = find_id(provinces, ["text", "ad", "name", "ilAdi"], row["il"])
    districts = feature_items(get_json_onbellekli(f"{API}/idariYapi/ilceListe/{il_id}"))
    ilce_id = find_id(districts, ["text", "ilceAdi", "ad", "name"], row["ilce"])
    neighborhoods = feature_items(get_json_onbellekli(f"{API}/idariYapi/mahalleListe/{ilce_id}"))
    return find_id(neighborhoods, ["text", "mahalleAdi", "ad", "name"], row["mahalle"])


# ------------------------------------------------------------------ aktif / pasif / hareket çözümleme
_KATLA = str.maketrans("İıĞğÜüŞşÖöÇç", "IiGgUuSsOoCc")  # 1'e 1 harf eşleme: indeksler korunur


def katla(s):
    return str(s if s is not None else "").translate(_KATLA).lower()


NO_RE = re.compile(r"^\s*\d+\s*/\s*\d+\s*$")
ISLEM_RE = re.compile(r"(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})\s+tarihli\s+(.+?)\s+islemi")
# TKGM'nin "02/10/2026 Tarihli İfrazen Taksim (Tsm)" biçimindeki metinlerinde 'işlemi' kelimesi yoktur.
ISLEM_RE_GENIS = re.compile(r"(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})\s+tarihli\s+(.+?)\s*(?:\([^)]*\))?\s*$")


def metinleri_topla(obj, cikti=None):
    cikti = [] if cikti is None else cikti
    if isinstance(obj, dict):
        for v in obj.values():
            metinleri_topla(v, cikti)
    elif isinstance(obj, list):
        for v in obj:
            metinleri_topla(v, cikti)
    elif isinstance(obj, str):
        cikti.append(obj)
    return cikti


def pasif_ibaresi(obj):
    """Yanıtın herhangi bir yerinde 'pasife alınmıştır' içeren metni bulur."""
    for s in metinleri_topla(obj):
        if "pasife alinmistir" in katla(s):
            return s.strip()
    return ""


def islem_ayikla(metin):
    """'20/10/2026 Tarihli Tevhit İşlemi (Tsm)' -> ('20.10.2026', 'Tevhit')"""
    k = katla(metin)
    m = ISLEM_RE.search(k)
    if not m:
        return "", ""
    tarih = re.sub(r"[/-]", ".", metin[m.start(1):m.end(1)])
    tur = metin[m.start(2):m.end(2)].strip()
    return tarih, tur[:1].upper() + tur[1:]


def islem_ayikla_genis(metin):
    """'20/10/2026 Tarihli İfrazen Taksim (Tsm)' -> ('20.10.2026', 'İfrazen Taksim')
    (metinde 'işlemi' kelimesi bulunmayan TKGM işlem tanımları için genişletilmiş çözümleme)."""
    tarih, tur = islem_ayikla(metin)
    if tarih:
        return tarih, tur
    m = ISLEM_RE_GENIS.search(katla(metin))
    if not m:
        return "", ""
    tarih = re.sub(r"[/-]", ".", metin[m.start(1):m.end(1)])
    tur = metin[m.start(2):m.end(2)].strip()
    return tarih, tur[:1].upper() + tur[1:]


def _durum_degeri(v):
    k = katla(v).strip()
    return "Aktif" if k == "aktif" else "Pasif" if k == "pasif" else None


def parsel_kimligi(ada, parsel):
    """Ada numarası bulunmayan kırsal parselleri yalnız parsel numarasıyla tanımlar."""
    ada = str(ada or "").strip()
    parsel = str(parsel or "").strip()
    if not parsel:
        return ""
    if ada in ("", "0"):
        return parsel
    return f"{ada}/{parsel}"


def hareket_satirlari(obj):
    """Hareket listesindeki satırları (açıklama, durum, taşınmaz no) şekil gözetmeden bulur:
    'Aktif/Pasif' değeri ile '727/13' gibi bir numarası olan her kayıt bir satırdır (iç içe olsa da)."""
    satirlar, goruldu = [], set()

    def gez(x):
        if isinstance(x, dict):
            durum = no = None
            ack = ""
            ada = parsel = None
            for k, v in x.items():
                kk = katla(k)
                if isinstance(v, bool):
                    if "pasif" in kk and v:
                        durum = durum or "Pasif"
                    elif "aktif" in kk:
                        durum = durum or ("Aktif" if v else "Pasif")
                elif isinstance(v, str):
                    d = _durum_degeri(v)
                    if d and durum is None:
                        durum = d
                    elif NO_RE.match(v) and no is None:
                        no = re.sub(r"\s+", "", v)
                    elif "tarihli" in katla(v) and not ack:
                        ack = v.strip()
                    elif v.strip() in ("-", "–") and not ack:
                        ack = "-"
                if kk in ("ada", "adano") and isinstance(v, (int, str)) and str(v).strip().isdigit():
                    ada = str(v).strip()
                if kk in ("parsel", "parselno") and isinstance(v, (int, str)) and str(v).strip().isdigit():
                    parsel = str(v).strip()
            if no is None and parsel:
                no = parsel_kimligi(ada, parsel)
            if durum and no:
                anahtar = (no, durum, ack)
                if anahtar not in goruldu:
                    goruldu.add(anahtar)
                    satirlar.append({"aciklama": ack, "durum": durum, "no": no})
            for v in x.values():
                gez(v)
        elif isinstance(x, list):
            for v in x:
                gez(v)

    gez(obj)
    return satirlar


def props_durum(props):
    """TKGM parsel cevabındaki durum alanını ve alternatif durum alanlarını çözer."""
    if not isinstance(props, dict):
        return None
    # TKGM Parsel Sorgu cevabında durum=0 pasif, durum=1 aktif.
    raw = props.get("durum")
    if raw is not None:
        deger = str(raw).strip()
        if deger == "0":
            return "Pasif"
        if deger == "1":
            return "Aktif"
        d = _durum_degeri(deger)
        if d:
            return d
    for k, v in props.items():
        kk = katla(k)
        if isinstance(v, bool):
            if "pasif" in kk and v:
                return "Pasif"
            if "aktif" in kk and not v:
                return "Pasif"
        elif isinstance(v, str) and ("durum" in kk or "aktif" in kk or "pasif" in kk or "statu" in kk):
            d = _durum_degeri(v)
            if d:
                return d
    return None


def _geojson_coz(raw):
    """TKGM iç içe GeoJSON alanını dict biçimine çevirir."""
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except (TypeError, ValueError):
            return {}
    return raw if isinstance(raw, dict) else {}


def tkgm_gittigi_kayitlar(props, ziyaret=None, derinlik=0):
    """İlk TKGM yanıtındaki tüm alt parselleri, ek API isteği yapmadan düz listeye açar."""
    ziyaret = ziyaret if ziyaret is not None else set()
    bulunan = []
    if derinlik >= 20 or not isinstance(props, dict):
        return bulunan
    raw = _geojson_coz(props.get("gittigiParselListe"))
    for feature in raw.get("features") or []:
        if not isinstance(feature, dict):
            continue
        p = feature.get("properties") or {}
        ada = str(p.get("adaNo") or "").strip()
        parsel = str(p.get("parselNo") or "").strip()
        if not parsel:
            continue
        no = parsel_kimligi(ada, parsel)
        if no in ziyaret:
            continue
        ziyaret.add(no)
        durum = props_durum(p) or "Belirsiz"
        sebep = str(p.get("gittigiParselSebep") or props.get("gittigiParselSebep") or "").strip()
        alt_sonuc = analiz_et(ada, parsel, p, None) if durum == "Pasif" else None
        bulunan.append({
            "ada": ada, "parsel": parsel, "durum": durum,
            "alan": area_text(p.get("alan")) or "TKGM verisinde bulunamadı",
            "nitelik": str(p.get("nitelik") or "TKGM verisinde bulunamadı"),
            "koordinatlar": geometri_ozeti(feature.get("geometry") or ""),
            "geometry": feature.get("geometry") or {},
            "islem_turu": (alt_sonuc or {}).get("islem_turu") or islem_ayikla_genis(sebep)[1],
            "islem_tarihi": (alt_sonuc or {}).get("islem_tarihi") or islem_ayikla_genis(sebep)[0],
            "pasif_mesaj": sebep,
            "yeni_parseller": "; ".join(tkgm_gittigi_parseller(p)),
            "hareketler": json.dumps(
                [{"aciklama": sebep, "durum": durum, "no": no}] if sebep else [],
                ensure_ascii=False
            ),
            "ham_hareket": ""
        })
        bulunan.extend(tkgm_gittigi_kayitlar(p, ziyaret, derinlik + 1))
    return bulunan


def tkgm_gittigi_parseller(props):
    """İlk seviyedeki hedef parsel numaralarını döndürür."""
    raw = _geojson_coz((props or {}).get("gittigiParselListe"))
    sonuc = []
    for feature in raw.get("features") or []:
        p = (feature or {}).get("properties") or {}
        ada = str(p.get("adaNo") or "").strip()
        parsel = str(p.get("parselNo") or "").strip()
        if parsel:
            no = parsel_kimligi(ada, parsel)
            if no and no not in sonuc:
                sonuc.append(no)
    return sonuc


def zemin_id_bul(props):
    for k, v in (props or {}).items():
        kk = katla(k)
        if "zemin" in kk and "id" in kk and isinstance(v, (int, str)) and str(v).strip():
            return str(v).strip()
    return ""


def analiz_et(ada, parsel, props, hareket):
    """Parsel yanıtı (+ varsa hareket yanıtı) -> durum, ibare, işlem, yeni parseller, hareket satırları."""
    kendi = parsel_kimligi(ada, parsel)
    kaynaklar = [props] + ([hareket] if hareket is not None else [])
    satirlar, ibare = [], ""
    # TKGM hareket bilgisi aynı parsel cevabının properties alanında geliyor.
    tkgm_durum = props_durum(props)
    sebep = str((props or {}).get("gittigiParselSebep") or "").strip()
    hedefler = _geojson_coz((props or {}).get("gittigiParselListe")).get("features") or []
    if tkgm_durum == "Pasif":
        ibare = sebep or "Bu taşınmaz pasif durumdadır."
        satirlar.append({"aciklama": ibare, "durum": "Pasif", "no": kendi})
        for feature in hedefler:
            p = (feature or {}).get("properties") or {}
            ada_alt = str(p.get("adaNo") or "").strip()
            parsel_alt = str(p.get("parselNo") or "").strip()
            if parsel_alt:
                no = parsel_kimligi(ada_alt, parsel_alt)
                durum_alt = props_durum(p) or "Belirsiz"
                satir = {"aciklama": sebep, "durum": durum_alt, "no": no}
                if satir not in satirlar:
                    satirlar.append(satir)
    for v in kaynaklar:
        for s in hareket_satirlari(v):
            if s not in satirlar:
                satirlar.append(s)
        ibare = ibare or pasif_ibaresi(v)
    kendi_satir = next((s for s in satirlar if s["no"] == kendi), None)
    # Hareket tablosundaki parselin kendi satırı, genel durum alanından önceliklidir.
    durum = kendi_satir["durum"] if kendi_satir else tkgm_durum
    if durum is None and ibare:
        durum = "Pasif"
    tarih = tur = ""
    for metin in [ibare] + [s["aciklama"] for s in ([kendi_satir] if kendi_satir else []) + satirlar]:
        if metin and not tarih:
            tarih, tur = islem_ayikla_genis(metin)  # 'İfrazen Taksim (Tsm)' gibi 'işlemi' içermeyen tanımlar da çözülür
    if durum == "Pasif" and not ibare and tarih:
        ibare = f"Bu taşınmaz {tarih} Tarihli {tur} İşlemi ile pasife alınmıştır."
    yeni = []
    for s in satirlar:
        if s["durum"] == "Aktif" and s["no"] != kendi and s["no"] not in yeni:
            yeni.append(s["no"])
    return {"durum": durum, "ibare": ibare, "islem_tarihi": tarih, "islem_turu": tur, "yeni": yeni, "satirlar": satirlar}


def hareket_gecerli(h):
    if h is None:
        return False
    if isinstance(h, dict) and (h.get("Message") or h.get("message") or h.get("error")):
        return False
    return isinstance(h, (dict, list))


def hareket_adresi(sablon, row, props, mahalle_id):
    zemin = zemin_id_bul(props)
    if "{zemin_id}" in sablon and not zemin:
        raise RuntimeError("Hareket adresi {zemin_id} istiyor ama parsel yanıtında zemin kimliği bulunamadı.")
    degerler = {"mahalle_id": mahalle_id, "ada": row["ada"], "parsel": row["parsel"], "zemin_id": zemin,
                "il_id": (props or {}).get("ilId", ""), "ilce_id": (props or {}).get("ilceId", "")}
    for k, v in degerler.items():
        sablon = sablon.replace("{" + k + "}", str(v))
    return sablon


def geometri_ozeti(geom):
    coords = []
    raw = (geom or {}).get("coordinates") or []
    if (geom or {}).get("type") == "Polygon" and raw:
        coords = raw[0]
    elif (geom or {}).get("type") == "MultiPolygon" and raw and raw[0]:
        coords = raw[0][0]
    try:
        return "; ".join(f"{p[1]:.7f}, {p[0]:.7f}" for p in coords)
    except (TypeError, IndexError, ValueError):
        return ""


def area_text(v):
    return "" if v is None else str(v).strip()


def devam_parsellerini_zincirle(props):
    """Alt parsel zincirini ana TKGM yanıtının içindeki iç içe veriden çıkarır (ek istek yapmaz)."""
    return tkgm_gittigi_kayitlar(props), []


def query_one(row):
    """Bir parseli sorgular ve pasif hareket zincirini sonuna kadar takip eder."""
    mahalle_id = mahalle_id_bul(row)
    data = get_json(f"{API}/parsel/{mahalle_id}/{row['ada']}/{row['parsel']}")
    if isinstance(data, dict) and data.get("Message"):
        raise RuntimeError(str(data["Message"]))
    if not isinstance(data, dict) or data.get("type") != "Feature":
        raise RuntimeError("TKGM beklenmeyen yanıt döndürdü; parsel bulunamadı veya servis erişimi kısıtlı.")
    props = data.get("properties") or {}
    geom = data.get("geometry") or {}
    sonuc = analiz_et(row["ada"], row["parsel"], props, None)
    hareket, ham_h, hareket_hata = None, "", ""
    sablon = ayar_oku("hareket_url")
    # Parsel yanıtında alt parsel zinciri zaten geldiyse ikinci TKGM hareket isteği yapma.
    # Yalnızca pasif parselde gömülü alt liste yoksa eski hareket servisini yedek olarak kullan.
    if sablon and sonuc["durum"] == "Pasif" and not tkgm_gittigi_parseller(props):
        try:
            hareket = get_json(hareket_adresi(sablon, row, props, mahalle_id))
            ham_h = json.dumps(hareket, ensure_ascii=False)
            if not hareket_gecerli(hareket):
                hareket_hata = "Hareket servisi geçerli bir liste döndürmedi."
                hareket = None
            else:
                sonuc = analiz_et(row["ada"], row["parsel"], props, hareket)
        except (LimitHatasi, ErisimHatasi):
            raise
        except Exception as e:
            hareket_hata = f"Hareket servisi: {e}"
    ayrinti = []
    if sonuc["durum"] is None:
        sonuc["durum"] = "Belirsiz"
        ayrinti.append(hareket_hata or ("Aktif/pasif bilgisi servis yanıtında bulunamadı. "
                                         "'Hareket servisini ayarla' bölümünü kullanın."))
    elif hareket_hata:
        ayrinti.append(hareket_hata)
    ozet = {k: props.get(k) for k in ("ozet", "mevkii", "pafta", "zeminId", "zeminKmdurum") if props.get(k) not in (None, "")}
    ham = json.dumps({"properties": props, "geometri": (geom or {}).get("type") or None}, ensure_ascii=False)
    devam, devam_hatalari = [], []
    if sonuc["durum"] == "Pasif" and tkgm_gittigi_parseller(props):
        devam, devam_hatalari = devam_parsellerini_zincirle(props)
    if sonuc["durum"] == "Pasif" and not tkgm_gittigi_parseller(props) and not sonuc["yeni"]:
        ayrinti.append("Yeni parsel listesi alınamadı (TKGM yanıtında alt parsel listesi yok).")
    if devam_hatalari:
        ayrinti.append("Devam parselleri: " + "; ".join(devam_hatalari))
    row.update({
        "mahalle_id": str(mahalle_id), "alan": area_text(props.get("alan")) or "TKGM verisinde bulunamadı", "nitelik": str(props.get("nitelik") or "TKGM verisinde bulunamadı"),
        "koordinatlar": geometri_ozeti(geom), "geometry": geom, "status": sonuc["durum"],
        "pasif_mesaj": sonuc["ibare"], "islem_turu": sonuc["islem_turu"], "islem_tarihi": sonuc["islem_tarihi"],
        "yeni_parseller": "; ".join(dict.fromkeys(
            tkgm_gittigi_parseller(props) + sonuc["yeni"]
        )), "hareketler": json.dumps(sonuc["satirlar"], ensure_ascii=False),
        "ham_parsel": ham[:60000], "ham_hareket": ham_h[:60000],
        "devam_parseller": json.dumps(devam, ensure_ascii=False),
        "detail": " ".join(ayrinti + ([" • ".join(f"{k}: {v}" for k, v in ozet.items())] if ozet else [])),
    })
    return row


def hareket_sablonu_yap(url, row):
    """F12'den kopyalanan adresteki mahalle kimliği/ada/parsel değerlerini {mahalle_id},{ada},{parsel} ile değiştirir."""
    from urllib.parse import urlsplit, urlunsplit
    p = urlsplit(url.strip())
    esle = {str(row.get("mahalle_id") or ""): "{mahalle_id}", str(row.get("ada") or ""): "{ada}", str(row.get("parsel") or ""): "{parsel}"}
    esle.pop("", None)
    parcalar = [esle.get(s, s) for s in p.path.split("/")]
    sorgu = "&".join(f"{kv.split('=')[0]}={esle.get(kv.split('=')[1], kv.split('=')[1])}" if "=" in kv else kv
                     for kv in p.query.split("&")) if p.query else ""
    return urlunsplit((p.scheme, p.netloc, "/".join(parcalar), sorgu, "")).replace("%7B", "{").replace("%7D", "}")


def son_kontrol(r):
    try:
        return datetime.fromisoformat(r.get("updated") or "")
    except (TypeError, ValueError):
        return datetime.min


def son_kontrol_bicim(deger):
    """Son kontrol bilgisini gg/aa/yyyy SS:DD değil, gg/aa/yyyy HH:MM biçiminde gösterir."""
    try:
        dt = datetime.fromisoformat(str(deger or "").replace("Z", "+00:00"))
        return dt.strftime("%d/%m/%Y %H:%M")
    except (TypeError, ValueError):
        return str(deger or "")


# ------------------------------------------------------------------ arayüz
# ------------------------------------------------------------------ İş Takip bağlantısı
def norm_mahalle(value):
    """Büyük/küçük harf, Türkçe harf (ı/İ/ş/ç/ğ/ö/ü), noktalama ve boşluk farklarını yok sayar; yalnızca TAM eşleşme için."""
    value = unicodedata.normalize("NFKD", str(value or "").strip().casefold())
    value = "".join(ch for ch in value if not unicodedata.combining(ch)).replace("ı", "i")
    return " ".join(re.sub(r"[^a-z0-9]+", " ", value).split())


_AYRAC = r"(?:\s*(?:[-,;+&]|\bve\b)\s*)"
_ADA_PARSEL_RE = re.compile(r"(?<!\d)(\d+)\s*/\s*(\d+(?:" + _AYRAC + r"\d+(?!\d|\s*/))*)", re.I)


def parselleri_coz(metin):
    """İş Takip'teki ada/parsel yazımından TÜM parselleri çıkarır (tire/virgül ayraçtır, aralık değildir):
    '728/1-2-9-10' -> 728 ada 1,2,9,10 | '727/2-3' -> 727 ada 2,3 | '3469-3511' -> ada yok (0): 3469, 3511."""
    metin = str(metin or "")
    out = []

    def ekle(ada, parsel):
        if (ada, parsel) not in out:
            out.append((ada, parsel))

    bulundu = False
    for m in _ADA_PARSEL_RE.finditer(metin):
        bulundu = True
        for pr in re.findall(r"\d+", m.group(2)):
            ekle(m.group(1), pr)
    if not bulundu:
        for pr in re.findall(r"\d+", metin):
            ekle("0", pr)
    return out


def ada_parsel_ayikla(deger):
    """Sorgulanacak İLK parsel ('hepsi': yazılı tüm parseller). Diğerleri sorgulanmaz; sonuçtan çıkarım yapılır."""
    liste = parselleri_coz(deger)
    if not liste:
        return None
    return {"ada": liste[0][0], "parsel": liste[0][1], "coklu": len(liste) > 1, "hepsi": liste}


def kaynak_normalle(kaynak):
    """İş Takip'ten gelen açık işleri {id, mahalle, ada_parsel} sözlüklerine çevirir (sözlük, tuple veya sqlite satırı olabilir)."""
    out = []
    for k in kaynak or []:
        try:
            d = dict(k) if isinstance(k, dict) else {"id": k[0], "mahalle": k[1], "ada_parsel": k[2]}
        except (IndexError, TypeError, KeyError):
            continue
        if d.get("id") is None:
            continue
        d["id"] = int(d["id"]) if str(d["id"]).strip().isdigit() else d["id"]
        out.append(d)
    return out


def mahalle_adi_ve_id(item):
    ad = next((str(item.get(k)).strip() for k in ("text", "mahalleAdi", "ad", "name") if item.get(k) not in (None, "")), "")
    kod = item.get("id") or item.get("mahalleKodu") or item.get("ilceKodu")
    return ad, (str(kod) if kod else "")


def mahalle_esle(kaynak_mahalle, mahalleler, hafiza=None):
    """('tamam', resmi_ad, mahalle_id) | ('belirsiz'|'yok', None, None). Parça eşleşmesi YOK: yanlış mahalleye sorgu atılmaz."""
    anahtar = norm_mahalle(kaynak_mahalle)
    if hafiza and anahtar in hafiza:
        ad, mid = hafiza[anahtar]
        return "tamam", ad, str(mid)
    bulunan = []
    for item in mahalleler:
        ad, kod = mahalle_adi_ve_id(item)
        if ad and kod and norm_mahalle(ad) == anahtar:
            bulunan.append((ad, kod))
    if len({k for _, k in bulunan}) == 1:
        return "tamam", bulunan[0][0], bulunan[0][1]
    return ("belirsiz" if bulunan else "yok"), None, None


def mahalle_listesi_getir(il, ilce):
    if mustafakemalpasa_kapsami(il, ilce):
        return [dict(x) for x in MUSTAFAKEMALPASA_MAHALLELER]
    iller = feature_items(get_json_onbellekli(f"{API}/idariYapi/ilListe"))
    il_id = find_id(iller, ["text", "ad", "name", "ilAdi"], il)
    ilceler = feature_items(get_json_onbellekli(f"{API}/idariYapi/ilceListe/{il_id}"))
    ilce_id = find_id(ilceler, ["text", "ilceAdi", "ad", "name"], ilce)
    return feature_items(get_json_onbellekli(f"{API}/idariYapi/mahalleListe/{ilce_id}"))



def esleme_hafizasi(il, ilce):
    con = db()
    r = con.execute("SELECT kaynak_norm, tkgm_mahalle, mahalle_id FROM mahalle_esleme WHERE il=? AND ilce=?",
                    (norm_mahalle(il), norm_mahalle(ilce))).fetchall()
    con.close()
    return {k: (ad, mid) for k, ad, mid in r}


def esleme_kaydet(il, ilce, kaynak_mahalle, tkgm_mahalle, mahalle_id):
    con = db()
    con.execute("INSERT OR REPLACE INTO mahalle_esleme VALUES (?,?,?,?,?)",
                (norm_mahalle(il), norm_mahalle(ilce), norm_mahalle(kaynak_mahalle), tkgm_mahalle, str(mahalle_id)))
    con.commit()
    con.close()


def aktarim_hazirla(kaynak, il, ilce, mahalleler, hafiza=None):
    """Açık işleri parsel satırlarına çevirir (saf işlev). İş Takip'teki mahalle adı DEĞİŞTİRİLMEZ."""
    satirlar, eslesmeyen, hatali, coklu = [], {}, [], []
    for k in kaynak:
        wid = k["id"]
        mahalle = str(k.get("mahalle") or "").strip()
        ap = ada_parsel_ayikla(k.get("ada_parsel"))
        if not mahalle or not ap:
            hatali.append(f"#{wid}: mahalle veya ada/parsel okunamadı")
            continue
        durum, tkgm_ad, mid = mahalle_esle(mahalle, mahalleler, hafiza)
        if durum != "tamam":
            eslesmeyen.setdefault(mahalle, []).append(wid)
            continue
        if ap["coklu"]:
            coklu.append(f"#{wid} ({k.get('ada_parsel')})")
        satirlar.append({"work_id": wid, "il": il, "ilce": ilce, "mahalle": mahalle, "tkgm_mahalle": tkgm_ad,
                         "mahalle_id": mid, "ada": ap["ada"], "parsel": ap["parsel"],
                         "kaynak_metin": str(k.get("ada_parsel") or "")})
    return {"satirlar": satirlar, "eslesmeyen": eslesmeyen, "hatali": hatali, "coklu": coklu}


def satir_anahtari(r):
    return tuple(str(r.get(k, "")).strip() for k in ("il", "ilce", "mahalle", "ada", "parsel"))


def norm_anahtar(r):
    """Büyük/küçük harf ve Türkçe harf farkı olsa da aynı parseli aynı sayar (eski kayıtlar 'BURSA'/'atatürk' olabilir)."""
    return (norm_mahalle(r.get("il")), norm_mahalle(r.get("ilce")), norm_mahalle(r.get("mahalle")),
            str(r.get("ada", "")).strip(), str(r.get("parsel", "")).strip())


def baglanti_kaydet(work_id, anahtar, kaynak_metin):
    """İş kaydını parselle ilişkilendirir; aynı işin eski (artık geçersiz) parsel bağlantısını kaldırır."""
    con = db()
    con.execute("DELETE FROM is_parsel_bag WHERE work_id=? AND NOT (il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?)",
                (work_id, *anahtar))
    con.execute("INSERT OR REPLACE INTO is_parsel_bag VALUES (?,?,?,?,?,?,?,?)",
                (work_id, *anahtar, kaynak_metin, datetime.now().isoformat(timespec="seconds")))
    con.commit()
    con.close()


def baglantilari_oku():
    con = db()
    veri = con.execute("SELECT work_id, il, ilce, mahalle, ada, parsel FROM is_parsel_bag ORDER BY work_id").fetchall()
    con.close()
    out = {}
    for wid, *anahtar in veri:
        out.setdefault(tuple(anahtar), []).append(wid)
    return out


def son_aktif_listesi(row):
    """Zincir sonunda AKTİF görünen parseller (ara aşamada aktif olup sonra pasife düşenler çıkarılır)."""
    durumlar = {}
    try:
        for s in json.loads(row.get("hareketler") or "[]"):
            if s.get("no"):
                durumlar[str(s["no"]).strip()] = s.get("durum")
        for a in json.loads(row.get("devam_parseller") or "[]"):
            durumlar[parsel_kimligi(a.get("ada"), a.get("parsel"))] = a.get("durum")
    except (TypeError, ValueError):
        pass
    kendi = parsel_kimligi(row.get("ada"), row.get("parsel"))
    return sorted(no for no, d in durumlar.items() if d == "Aktif" and no != kendi)


def zincir_json(row):
    """Parsel hareket zinciri (kök parsel + alt parseller): İş Takip tarafında ağ isteği olmadan gösterilebilsin diye saklanır."""
    try:
        devam = json.loads(row.get("devam_parseller") or "[]")
    except (TypeError, ValueError):
        devam = []

    def yenilist(metin):
        return [x.strip() for x in str(metin or "").split(";") if x.strip()]

    kok = {"no": parsel_kimligi(row.get("ada"), row.get("parsel")), "durum": row.get("status") or "", "alan": row.get("alan") or "",
           "nitelik": row.get("nitelik") or "", "islem_turu": row.get("islem_turu") or "",
           "islem_tarihi": row.get("islem_tarihi") or "", "aciklama": row.get("pasif_mesaj") or "",
           "yeni": yenilist(row.get("yeni_parseller"))}
    alt = [{"no": parsel_kimligi(d.get("ada"), d.get("parsel")), "durum": d.get("durum") or "", "alan": d.get("alan") or "",
            "nitelik": d.get("nitelik") or "", "islem_turu": d.get("islem_turu") or "",
            "islem_tarihi": d.get("islem_tarihi") or "", "aciklama": d.get("pasif_mesaj") or "",
            "yeni": yenilist(d.get("yeni_parseller"))} for d in devam if isinstance(d, dict)]
    return json.dumps({"kok": kok, "devam": alt}, ensure_ascii=False)


def sonuc_ozeti(row):
    return {"parsel_no": parsel_kimligi(row.get("ada"), row.get("parsel")), "tkgm_mahalle": row.get("tkgm_mahalle") or "",
            "durum": row.get("status") or "", "alan": row.get("alan") or "", "nitelik": row.get("nitelik") or "",
            "islem_turu": row.get("islem_turu") or "", "islem_tarihi": row.get("islem_tarihi") or "",
            "yeni_parseller": row.get("yeni_parseller") or "", "nihai_aktifler": "; ".join(son_aktif_listesi(row)),
            "aciklama": row.get("pasif_mesaj") or row.get("detail") or "", "zincir": zincir_json(row),
            "son_kontrol": row.get("updated") or datetime.now().isoformat(timespec="seconds")}


TAKIP_SONUC_DDL = """CREATE TABLE IF NOT EXISTS parsel_kontrol (
    work_id INTEGER PRIMARY KEY, parsel_no TEXT, tkgm_mahalle TEXT, durum TEXT, alan TEXT, nitelik TEXT,
    islem_turu TEXT, islem_tarihi TEXT, yeni_parseller TEXT, nihai_aktifler TEXT, aciklama TEXT,
    son_kontrol TEXT, onay_bekliyor INTEGER DEFAULT 0, zincir TEXT,
    alan_eski TEXT, alan_yeni TEXT, alan_azaldi INTEGER DEFAULT 0)"""


def _alan_sayiya_cevir(deger):
    """TKGM alanını Türkçe/uluslararası sayı biçimlerinden güvenli biçimde sayıya çevirir."""
    import re
    t = re.sub(r"[^0-9,.-]", "", str(deger or "")).strip()
    if not t:
        return None
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    elif "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1:
        parcalar = t.split(".")
        t = "".join(parcalar[:-1]) + "." + parcalar[-1]
    try:
        return float(t)
    except (TypeError, ValueError):
        return None


def takip_sonuc_yaz(takip_db_yolu, work_id, row):
    """TKGM sonucunu yazar; yalnızca işlem türü tam 'yola terk' ise alan azalmasını ayrıca izler."""
    o = sonuc_ozeti(row)
    con = sqlite3.connect(takip_db_yolu, timeout=15)
    try:
        con.execute(TAKIP_SONUC_DDL)
        kolonlar = [r[1] for r in con.execute("PRAGMA table_info(parsel_kontrol)")]
        for ad, tip in (("zincir", "TEXT"), ("alan_eski", "TEXT"), ("alan_yeni", "TEXT"),
                        ("alan_azaldi", "INTEGER DEFAULT 0")):
            if ad not in kolonlar:
                con.execute(f"ALTER TABLE parsel_kontrol ADD COLUMN {ad} {tip}")
        onceki = con.execute(
            "SELECT durum, onay_bekliyor, alan, alan_eski, alan_yeni, alan_azaldi "
            "FROM parsel_kontrol WHERE work_id=?", (work_id,)).fetchone()
        islem_row = con.execute("SELECT islem FROM kayit WHERE id=?", (work_id,)).fetchone()
        yalniz_yola_terk = bool(islem_row and str(islem_row[0] or "").strip().casefold() == "yola terk")
        alan_eski = onceki[3] if onceki else ""
        alan_yeni = onceki[4] if onceki else ""
        alan_azaldi = int(onceki[5] or 0) if onceki else 0
        yeni_sayi = _alan_sayiya_cevir(o["alan"])
        eski_sayi = _alan_sayiya_cevir(onceki[2]) if onceki else None
        alan_azalma_yeni = bool(yalniz_yola_terk and eski_sayi is not None and yeni_sayi is not None
                                and yeni_sayi < eski_sayi)
        if alan_azalma_yeni:
            alan_eski = (onceki[4] or onceki[2]) if alan_azaldi else onceki[2]
            alan_yeni = o["alan"]
            alan_azaldi = 1
        elif not alan_azaldi:
            alan_eski = ""
            alan_yeni = ""
        if alan_azalma_yeni:
            onay = 1
        elif o["durum"] != "Pasif":
            onay = (onceki[1] or 0) if onceki and alan_azaldi else 0
        elif onceki and onceki[0] == "Pasif":
            onay = onceki[1] or 0
        else:
            onay = 1
        con.execute("""INSERT INTO parsel_kontrol (work_id, parsel_no, tkgm_mahalle, durum, alan, nitelik, islem_turu,
            islem_tarihi, yeni_parseller, nihai_aktifler, aciklama, son_kontrol, onay_bekliyor, zincir,
            alan_eski, alan_yeni, alan_azaldi)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(work_id) DO UPDATE SET parsel_no=excluded.parsel_no, tkgm_mahalle=excluded.tkgm_mahalle,
            durum=excluded.durum, alan=excluded.alan, nitelik=excluded.nitelik, islem_turu=excluded.islem_turu,
            islem_tarihi=excluded.islem_tarihi, yeni_parseller=excluded.yeni_parseller,
            nihai_aktifler=excluded.nihai_aktifler, aciklama=excluded.aciklama, son_kontrol=excluded.son_kontrol,
            onay_bekliyor=excluded.onay_bekliyor, zincir=excluded.zincir, alan_eski=excluded.alan_eski,
            alan_yeni=excluded.alan_yeni, alan_azaldi=excluded.alan_azaldi""",
                    (work_id, o["parsel_no"], o["tkgm_mahalle"], o["durum"], o["alan"], o["nitelik"], o["islem_turu"],
                     o["islem_tarihi"], o["yeni_parseller"], o["nihai_aktifler"], o["aciklama"], o["son_kontrol"],
                     onay, o["zincir"], alan_eski, alan_yeni, alan_azaldi))
        con.commit()
    finally:
        con.close()


RENKLER = {"Aktif": "#e3f4e8", "Pasif": "#fde9c9", "Belirsiz": "#fff6cc", "Hata": "#fde2e2"}
# (zemin, yazı) çiftleri: yazı rengi AÇIKÇA verilir, böylece hangi temada olursa olsun okunur
PALET_ACIK = {
    "satir": {"Aktif": "#FFF0A6", "Pasif": "#FFD0A3"},
    "mesaj": {"Aktif": ("#dff0d8", "#1f4d2b"), "Pasif": ("#fcf8e3", "#6b5a2a"), "Belirsiz": ("#fff6cc", "#4a4010"),
              "Hata": ("#f2dede", "#5a1f1f"), "Bekliyor": ("#eeeeee", "#333333")},
    "baslik": "#18334d", "alt": "#586575", "ust_bant": "#1E3A8A",
    "cv_bg": "#ffffff", "cv_yazi": "#111111", "cv_cizgi": "#777777",
    "cv_pasif": ("#d3d3d3", "#000000"), "cv_aktif": ("#7a9a3a", "#ffffff"), "cv_tahmin": ("#ececec", "#555555"),
    "pasif_satir_fg": "#999999",
}
PALET_KOYU = {
    "satir": {"Aktif": "#FFF0A6", "Pasif": "#FFD0A3"},
    "mesaj": {"Aktif": ("#1f3d2b", "#d7f0df"), "Pasif": ("#4a3a1c", "#fbe9c6"), "Belirsiz": ("#41401f", "#f3efc4"),
              "Hata": ("#4d2323", "#f9dcdc"), "Bekliyor": ("#2b3342", "#e5e7eb")},
    "baslik": "#e5e7eb", "alt": "#9ca3af", "ust_bant": "#172B63",
    "cv_bg": "#1f2430", "cv_yazi": "#e5e7eb", "cv_cizgi": "#9ca3af",
    "cv_pasif": ("#4b5563", "#f3f4f6"), "cv_aktif": ("#4d7c0f", "#ffffff"), "cv_tahmin": ("#2f3542", "#9ca3af"),
    "pasif_satir_fg": "#9ca3af",
}



# ------------------------------------------------------------------ PySide6 arayüzü
# Yukarıdaki motor/veritabanı/İş Takip işlevleri DEĞİŞTİRİLMEDİ; aşağısı yalnızca arayüz katmanıdır.
_ARKA_PLAN = set()         # çalışan QThread nesneleri (kapanışta yok edilmesinler)
_ACIK_PENCERELER = set()   # dışarıdan (ör. Tk tabanlı İş Takip) açılıp referansı bırakılan pencereler


def qapp_hazirla():
    app = QApplication.instance()
    if app is None:
        app = QApplication(sys.argv)
        app.setStyle("Fusion")
        if _et:
            app.setFont(_et.font_yap(10))
    return app


def _tk_koprusu(master):
    """Geçiş dönemi: pencere hâlâ Tkinter tabanlı İş Takip'ten açılırsa Qt olaylarını Tk döngüsünden işler."""
    if getattr(master, "_qt_pompa", False):
        return
    master._qt_pompa = True
    qapp = QApplication.instance()

    def pompa():
        try:
            qapp.processEvents()
            master.after(15, pompa)
        except Exception:
            pass
    master.after(15, pompa)


def koyu_mu(widget=None):
    """Uygulama paleti koyu mu? (koyu modda pencere koyu paletle açılır.)"""
    try:
        pal = widget.palette() if widget is not None else QGuiApplication.palette()
        return pal.color(QPalette.ColorRole.Window).lightness() < 115
    except Exception:
        return False


def _kutu(parent, ikon, baslik, metin, sorulu=False):
    kutu = QMessageBox(ikon, baslik, metin, QMessageBox.StandardButton.NoButton, parent)
    if sorulu:
        evet = kutu.addButton("Evet", QMessageBox.ButtonRole.YesRole)
        kutu.addButton("Hayır", QMessageBox.ButtonRole.NoRole)
        kutu.exec()
        return kutu.clickedButton() is evet
    kutu.addButton("Tamam", QMessageBox.ButtonRole.AcceptRole)
    kutu.exec()
    return True


def bilgi(parent, baslik, metin):
    _kutu(parent, QMessageBox.Icon.Information, baslik, metin)


def uyari(parent, baslik, metin):
    _kutu(parent, QMessageBox.Icon.Warning, baslik, metin)


def hata_kutusu(parent, baslik, metin):
    _kutu(parent, QMessageBox.Icon.Critical, baslik, metin)


def sor(parent, baslik, metin):
    return _kutu(parent, QMessageBox.Icon.Question, baslik, metin, sorulu=True)


def takip_temasi_koyu(takip_db):
    """İş Takip'te seçili temayı salt okunur okur: True=koyu, False=açık, None=bilinmiyor."""
    if not takip_db:
        return None
    try:
        con = sqlite3.connect(f"file:{Path(takip_db).as_posix()}?mode=ro", uri=True, timeout=5)
        try:
            for r in con.execute("SELECT * FROM ayar"):
                if r and r[0] == "tema":
                    return str(r[1]) == "koyu"
        finally:
            con.close()
    except Exception:
        pass
    return None


class _Is(QThread):
    """Verilen işlevi arka planda çalıştırır; widget'lara yalnız sinyallerle dokunulur."""

    def __init__(self, fn):
        super().__init__()
        self.fn = fn
        _ARKA_PLAN.add(self)
        self.finished.connect(lambda: _ARKA_PLAN.discard(self))

    def run(self):
        self.fn()


class Metin(QLineEdit):
    def get(self):
        return self.text()

    def set(self, v):
        self.setText(str(v))


class AramaliKutu(QComboBox):
    """Yazdıkça Türkçe harf duyarsız öneri listesi gösteren il/ilçe/mahalle kutusu."""
    secildi = Signal()

    def __init__(self):
        super().__init__()
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self._tam = []
        self._model = QStringListModel(self)
        self._comp = QCompleter(self._model, self)
        self._comp.setCompletionMode(QCompleter.CompletionMode.UnfilteredPopupCompletion)
        self.setCompleter(self._comp)
        self.lineEdit().textEdited.connect(self._yazildi)
        self.activated.connect(lambda _i: self.secildi.emit())
        self._comp.activated[str].connect(self._oneriden)

    def get(self):
        return self.currentText()

    def set(self, v):
        self.setEditText(str(v))

    def listeyi_ata(self, liste):
        """Seçenekleri değiştirir; yazılı metni ve ayar kaydını etkilemez."""
        metin = self.currentText()
        le = self.lineEdit()
        self.blockSignals(True)
        le.blockSignals(True)
        self.clear()
        self.addItems(list(liste))
        self.setEditText(metin)
        le.blockSignals(False)
        self.blockSignals(False)
        self._tam = list(liste)

    def _yazildi(self, yazilan):
        aranan = norm_ad(yazilan)
        eslesen = [ad for ad in self._tam if aranan in norm_ad(ad)] if aranan else []
        self._model.setStringList(eslesen[:8])
        if yazilan and eslesen:
            self._comp.complete()
        else:
            self._comp.popup().hide()

    def _oneriden(self, metin):
        self.setEditText(metin)
        self.secildi.emit()


class AkisSatiri(QLayout):
    """Sığmayan öğeleri alt satıra saran düzen: düğmeler sabit genişlikte kalıp pencereyi doldurmaz, dar pencerede üst üste binmez."""

    def __init__(self, parent=None, bosluk=8):
        super().__init__(parent)
        self._ogeler, self._bosluk = [], bosluk
        self.setContentsMargins(0, 0, 0, 0)

    def addItem(self, item):
        self._ogeler.append(item)

    def count(self):
        return len(self._ogeler)

    def itemAt(self, i):
        return self._ogeler[i] if 0 <= i < len(self._ogeler) else None

    def takeAt(self, i):
        return self._ogeler.pop(i) if 0 <= i < len(self._ogeler) else None

    def expandingDirections(self):
        return Qt.Orientation(0)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, genislik):
        return self._yerlestir(QRect(0, 0, genislik, 0), True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._yerlestir(rect, False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        s = QSize()
        for o in self._ogeler:
            s = s.expandedTo(o.minimumSize())
        m = self.contentsMargins()
        return s + QSize(m.left() + m.right(), m.top() + m.bottom())

    def _yerlestir(self, rect, sadece_olc):
        m = self.contentsMargins()
        e = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        x, y, satir_h, mevcut = e.x(), e.y(), 0, []

        def satiri_bitir():
            if not sadece_olc:
                for o, ox, b in mevcut:
                    o.setGeometry(QRect(QPoint(ox, y + (satir_h - b.height()) // 2), b))
        for o in self._ogeler:
            if o.isEmpty():
                continue
            b = o.sizeHint()
            if x + b.width() > e.right() + 1 and mevcut:
                satiri_bitir()
                y += satir_h + self._bosluk
                x, satir_h, mevcut = e.x(), 0, []
            mevcut.append((o, x, b))
            x += b.width() + self._bosluk
            satir_h = max(satir_h, b.height())
        if mevcut:
            satiri_bitir()
            y += satir_h
        return y - rect.y() + m.bottom()


class SatirHover(QObject):
    """Tabloda fare altındaki satırı izler (yalnızca çizim vurgusu için; veriye dokunmaz)."""

    def __init__(self, tablo, delege):
        super().__init__(tablo)
        self.tablo, self.delege = tablo, delege
        tablo.viewport().setMouseTracking(True)
        tablo.viewport().installEventFilter(self)

    def eventFilter(self, nesne, olay):
        t = olay.type()
        if t in (QEvent.Type.MouseMove, QEvent.Type.Leave):
            yeni = self.tablo.indexAt(olay.position().toPoint()).row() if t == QEvent.Type.MouseMove else -1
            if yeni != self.delege.hover:
                self.delege.hover = yeni
                self.tablo.viewport().update()
        return False


class ParselSatirDelegate(QStyledItemDelegate):
    """Aktif/pasif satırları QSS stilinden bağımsız olarak doğrudan çizer."""

    RENKLER = {
        "aktif": QColor("#FFF0A6"),  # açık sarı
        "pasif": QColor("#FFD0A3"),  # açık turuncu
    }

    hover = -1

    def paint(self, painter, option, index):
        self._paint_satir(painter, option, index)
        if index.row() == self.hover and not (option.state & QStyle.StateFlag.State_Selected):
            c = QColor("#2F8CFF")
            c.setAlpha(34)
            painter.save()
            painter.fillRect(option.rect, c)
            painter.restore()
        if index.column() == 0 and (option.state & QStyle.StateFlag.State_Selected):
            painter.save()   # seçili satırın solunda parlak mavi ince gösterge
            painter.fillRect(QRect(option.rect.left(), option.rect.top(), 4, option.rect.height()), QColor("#7DB8FF"))
            painter.restore()

    def _paint_satir(self, painter, option, index):
        model = index.model()
        durum = ""
        if hasattr(model, "satirlar") and 0 <= index.row() < len(model.satirlar):
            durum = str(model.satirlar[index.row()][1] or "").strip().casefold()

        renk = self.RENKLER.get(durum)
        secili = bool(option.state & QStyle.StateFlag.State_Selected)

        # Seçim rengi bütün satırlarda aynı ve çok belirgin olsun.
        # Özellikle aktif/pasif renkli satırlarda seçim vurgusu kaybolmasın.
        if not secili and renk is None:
            super().paint(painter, option, index)
            return

        # Seçili satır: güçlü mavi zemin + beyaz yazı.
        # Seçili olmayan satır: aktif/pasif için mevcut durum rengi.
        zemin = QColor("#1769D2") if secili else renk
        yazi = QColor("#FFFFFF") if secili else QColor("#3B3020")

        painter.save()
        painter.setClipRect(option.rect)
        painter.fillRect(option.rect, zemin)

        font = index.data(Qt.ItemDataRole.FontRole)
        painter.setFont(font if font is not None else option.font)

        hizalama = index.data(Qt.ItemDataRole.TextAlignmentRole)
        if hizalama is None:
            hizalama = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        else:
            hizalama = Qt.AlignmentFlag(hizalama) | Qt.AlignmentFlag.AlignVCenter

        metin = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
        metin_alani = option.rect.adjusted(6, 0, -6, 0)
        painter.setPen(yazi)
        painter.drawText(metin_alani, hizalama, metin)

        # Hücreler arasındaki ince ayırıcı çizgiyi koru.
        painter.setPen(QColor("#0D4FA8") if secili else QColor("#D8CFAF"))
        painter.drawLine(option.rect.bottomLeft(), option.rect.bottomRight())
        if secili:
            # Hücre kenarlarında ince açık çizgi; satırın tamamı seçili görünür.
            painter.setPen(QColor("#8FC2FF"))
            painter.drawLine(option.rect.topLeft(), option.rect.topRight())
        painter.restore()


class ParselModel(QAbstractTableModel):
    BASLIK = ["İl", "İlçe", "Mahalle", "Ada", "Parsel", "İş kayıt no", "Parsel durumu", "Alan (m²)", "Nitelik",
              "Yeni parseller", "Pasif işlemi", "Son kontrol"]
    GENISLIK = [80, 120, 110, 60, 60, 90, 100, 90, 120, 190, 170, 120]

    def __init__(self, pal):
        super().__init__()
        self.pal = pal
        self.satirlar = []   # (rows içindeki indeks, durum, [hücre değerleri])

    def yukle(self, satirlar):
        self.beginResetModel()
        self.satirlar = satirlar
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.satirlar)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.BASLIK)

    def headerData(self, bolum, yon, rol=Qt.ItemDataRole.DisplayRole):
        if rol == Qt.ItemDataRole.DisplayRole and yon == Qt.Orientation.Horizontal:
            return _et.tr_buyuk(self.BASLIK[bolum]) if _et else self.BASLIK[bolum]
        return None

    def sort(self, column, order=Qt.SortOrder.AscendingOrder):
        if not self.satirlar or not (0 <= column < len(self.BASLIK)):
            return
        self.layoutAboutToBeChanged.emit()

        def anahtar(kayit):
            deger = str(kayit[2][column] or "").strip()
            # Sayısal alanları metin gibi değil, sayısal sırayla diz.
            if column in (3, 4, 7):
                temiz = deger.replace(".", "").replace(",", ".")
                try:
                    return (0, float(temiz))
                except (TypeError, ValueError):
                    pass
            return (1, deger.casefold())

        self.satirlar.sort(key=anahtar, reverse=(order == Qt.SortOrder.DescendingOrder))
        self.layoutChanged.emit()

    def data(self, index, rol=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        i, durum, deger = self.satirlar[index.row()]
        if rol == Qt.ItemDataRole.DisplayRole:
            return str(deger[index.column()])
        if rol == Qt.ItemDataRole.UserRole:
            return i
        if rol == Qt.ItemDataRole.FontRole and _et and index.column() in (3, 4, 7, 11):   # ada, parsel, alan, son kontrol
            return _et.font_yap(10, mono=True)
        # Durum metnini eski veritabanı kayıtlarına karşı da güvenli eşleştir.
        durum_anahtar = str(durum or "").strip().casefold()
        renkler = {"aktif": "#FFF0A6", "pasif": "#FFD0A3"}
        renk = renkler.get(durum_anahtar)
        if renk and rol == Qt.ItemDataRole.BackgroundRole:
            return QBrush(QColor(renk))
        if renk and rol == Qt.ItemDataRole.ForegroundRole:
            return QBrush(QColor("#3B3020"))
        return None


class DurumEtiketi(QLabel):
    def __init__(self, metin=""):
        super().__init__(metin)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)

    def set(self, metin):
        self.setText(str(metin))
        self.setToolTip(str(metin))


def _tablo_yap(basliklar, genislikler, satirlar, soluk=None):
    """Salt okunur küçük tablo. satirlar: [(değerler, soluk_mu)]."""
    t = QTableWidget(len(satirlar), len(basliklar))
    t.setHorizontalHeaderLabels(basliklar)
    t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    t.verticalHeader().setVisible(False)
    t.horizontalHeader().setStretchLastSection(True)
    if _et:
        t.horizontalHeader().setFont(_et.font_yap(8.5, kalin=True))
    for j, w in enumerate(genislikler):
        t.setColumnWidth(j, w)
    for i, (degerler, soluk_mu) in enumerate(satirlar):
        for j, d in enumerate(degerler):
            oge = QTableWidgetItem("" if d is None else str(d))
            if soluk_mu and soluk:
                oge.setForeground(QBrush(QColor(soluk)))
            t.setItem(i, j, oge)
    return t



class ParselHaritaAlani(QWidget):
    """Başlangıç ve hareket zincirindeki kayıtlı TKGM geometrilerini birlikte çizer."""
    RENKLER = ["#42A5F5", "#26A69A", "#FFB74D", "#AB7ADB", "#EF6C75", "#8DCE5A"]

    def __init__(self, row, pal, devamlar=None):
        super().__init__()
        self.row, self.pal = row, pal
        self.devamlar = list(devamlar or [])
        self.geometriler = self._geometrileri_oku()
        self.setMinimumSize(420, 320)

    @staticmethod
    def _geojson_geometrisi(geo):
        ringler = []
        def ekle_poligon(pol):
            if isinstance(pol, list) and pol:
                noktalar = []
                for nokta in pol[0]:
                    try:
                        x, y = float(nokta[0]), float(nokta[1])
                        if math.isfinite(x) and math.isfinite(y):
                            noktalar.append((x, y))
                    except (TypeError, ValueError, IndexError):
                        continue
                if len(noktalar) >= 3:
                    ringler.append(noktalar)
        if isinstance(geo, dict):
            koordinat = geo.get("coordinates") or []
            if geo.get("type") == "Polygon":
                ekle_poligon(koordinat)
            elif geo.get("type") == "MultiPolygon":
                for pol in koordinat:
                    ekle_poligon(pol)
        return ringler

    def _geometrileri_oku(self):
        kayitlar = [("Başlangıç", self.row, True)]
        kayitlar.extend((f"{d.get('ada') or ''}/{d.get('parsel') or ''}", d, False) for d in self.devamlar)
        sonuc = []
        for etiket, kayit, ana in kayitlar:
            geo = None
            if ana:
                try:
                    veri = json.loads(kayit.get("ham_parsel") or "{}")
                    if isinstance(veri, dict):
                        geo = veri.get("geometry")
                        if not geo and isinstance(veri.get("feature"), dict):
                            geo = veri["feature"].get("geometry")
                        if not geo and veri.get("type") in ("Polygon", "MultiPolygon"):
                            geo = veri
                except (TypeError, ValueError):
                    pass
            else:
                geo = kayit.get("geometry")
            ringler = self._geojson_geometrisi(geo)
            if not ringler and ana:
                noktalar = []
                for parca in str(kayit.get("koordinatlar") or "").split(";"):
                    try:
                        lat, lon = [float(x.strip()) for x in parca.split(",", 1)]
                        if math.isfinite(lat) and math.isfinite(lon):
                            noktalar.append((lon, lat))
                    except (TypeError, ValueError):
                        continue
                if len(noktalar) >= 3:
                    ringler.append(noktalar)
            if ringler:
                no = parsel_kimligi(kayit.get("ada"), kayit.get("parsel")) or etiket
                sonuc.append({"no": no, "durum": kayit.get("status") if ana else kayit.get("durum"),
                              "ringler": ringler, "ana": ana})
        return sonuc

    def paintEvent(self, _olay):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor(self.pal["cv_bg"]))
        if not self.geometriler:
            p.setPen(QColor(self.pal["cv_yazi"]))
            p.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap,
                       "Çizilebilir parsel koordinatı bulunamadı.\nEski kayıtta geometri saklanmamış olabilir.")
            p.end()
            return
        tum = [n for g in self.geometriler for ring in g["ringler"] for n in ring]
        minx, maxx = min(n[0] for n in tum), max(n[0] for n in tum)
        miny, maxy = min(n[1] for n in tum), max(n[1] for n in tum)
        dx, dy = max(maxx-minx, 1e-12), max(maxy-miny, 1e-12)
        alan = self.rect().adjusted(48, 52, -48, -82)
        olcek = min(alan.width()/dx, alan.height()/dy)
        genislik, yukseklik = dx*olcek, dy*olcek
        sol = alan.left() + (alan.width()-genislik)/2
        ust = alan.top() + (alan.height()-yukseklik)/2
        for i, geo in enumerate(self.geometriler):
            renk = QColor(self.RENKLER[i % len(self.RENKLER)])
            p.setPen(QPen(renk, 3 if geo["ana"] else 2))
            p.setBrush(QColor(renk.red(), renk.green(), renk.blue(), 75 if geo["ana"] else 38))
            for ring in geo["ringler"]:
                noktalar = [QPointF(sol+(x-minx)*olcek, ust+(maxy-y)*olcek) for x, y in ring]
                p.drawPolygon(QPolygonF(noktalar))
            merkez = [n for ring in geo["ringler"] for n in ring]
            mx = sum(n[0] for n in merkez)/len(merkez)
            my = sum(n[1] for n in merkez)/len(merkez)
            px, py = sol+(mx-minx)*olcek, ust+(maxy-my)*olcek
            p.setPen(QColor(self.pal["cv_yazi"]))
            p.drawText(QPointF(px+5, py-5), geo["no"])
        p.setPen(QColor(self.pal["cv_yazi"]))
        p.drawText(12, 22, f"Parsel zinciri haritası • {len(self.geometriler)} geometri")
        p.drawText(12, self.height()-12, "Mavi: başlangıç parseli • Diğer renkler: zincir parselleri")
        p.end()







class KayitliParselSekli(QGraphicsPolygonItem):
    """Haritadaki parsel: tıklanınca bilgileri, çift tıklanınca yakın görünümü açar."""
    def __init__(self, polygon, kayit, renk, callback, double_callback=None):
        super().__init__(polygon)
        self.kayit = kayit
        self.callback = callback
        self.double_callback = double_callback
        self.setBrush(QBrush(QColor(renk[0])))
        self.setPen(QPen(QColor(renk[1]), 0))
        self.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIsSelectable, True)
        self.setToolTip(f"{kayit.get('mahalle','')} • {kayit.get('ada','')}/{kayit.get('parsel','')}\nÇift tık: parsele yaklaş")
        # Parsel numarası poligonun içinde, geometrinin ölçeğiyle birlikte büyüyüp küçülür.
        ada = str(kayit.get("ada") or "").strip()
        parsel = str(kayit.get("parsel") or "").strip()
        etiket = f"{ada}/{parsel}" if ada not in ("", "0") else parsel
        if etiket:
            self.yazi = QGraphicsSimpleTextItem(etiket, self)
            self.yazi.setBrush(QBrush(QColor("#17212B")))
            font = QFont("Segoe UI", 8)
            font.setBold(True)
            self.yazi.setFont(font)
            yazi_rect = self.yazi.boundingRect()
            alan = self.boundingRect()
            self.yazi.setPos(alan.center().x() - yazi_rect.width() / 2,
                             alan.center().y() - yazi_rect.height() / 2)
            # Etiketler harita yakınlaşıp uzaklaşırken ekran üzerinde sabit boyutta kalır.
            self.yazi.setFlag(QGraphicsItem.GraphicsItemFlag.ItemIgnoresTransformations, True)
            self.yazi.setZValue(2)
            self.yazi.setAcceptedMouseButtons(Qt.MouseButton.NoButton)

    def mousePressEvent(self, event):
        self.callback(self.kayit, self)
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        if self.double_callback:
            self.double_callback(self.kayit, self)
        super().mouseDoubleClickEvent(event)


class ZoomableParselView(QGraphicsView):
    """Fare tekerleği ve + / - düğmeleriyle yakınlaşıp uzaklaşılabilen parsel görünümü."""
    def __init__(self, scene, parent=None):
        super().__init__(scene, parent)
        self.setRenderHint(QPainter.RenderHint.Antialiasing)
        self.setDragMode(QGraphicsView.DragMode.ScrollHandDrag)
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorViewCenter)
        self.setBackgroundBrush(QColor("#F5F7FA"))
        self.olcum_modu = False
        self.olcum_callback = None

    def mousePressEvent(self, event):
        if self.olcum_modu and event.button() == Qt.MouseButton.LeftButton:
            if self.olcum_callback:
                self.olcum_callback(self.mapToScene(event.position().toPoint()))
            event.accept()
            return
        super().mousePressEvent(event)

    def yakinlastir(self, carpan):
        yeni = self.transform().m11() * carpan
        if 0.035 <= yeni <= 45:
            self.scale(carpan, carpan)
            self.etiketleri_guncelle()

    def etiketleri_guncelle(self):
        """Uzak görünümde etiketleri gizler; yakın görünümde üst üste binmeleri önler."""
        sahne = self.scene()
        if sahne is None:
            return
        etiketler = []
        for oge in sahne.items():
            if isinstance(oge, KayitliParselSekli) and hasattr(oge, "yazi"):
                etiketler.append(oge)
        olcek = abs(self.transform().m11())
        if olcek < 0.42:
            for sekil in etiketler:
                sekil.yazi.setVisible(False)
            return
        # Seçili parselin etiketi öncelikli; kalanlarda büyük poligonlar önce değerlendirilir.
        etiketler.sort(key=lambda s: (not s.isSelected(), -s.boundingRect().width() * s.boundingRect().height()))
        kullanilan = []
        gorunen = self.viewport().rect()
        for sekil in etiketler:
            yazi = sekil.yazi
            merkez = self.mapFromScene(yazi.scenePos())
            rect = yazi.boundingRect()
            ekran_rect = QRectF(merkez.x(), merkez.y(), rect.width(), rect.height()).adjusted(-3, -2, 3, 2)
            uygun = gorunen.intersects(ekran_rect.toRect()) and not any(ekran_rect.intersects(diger) for diger in kullanilan)
            yazi.setVisible(uygun)
            if uygun:
                kullanilan.append(ekran_rect)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.etiketleri_guncelle()

    def wheelEvent(self, event):
        delta = event.angleDelta().y()
        if delta:
            self.yakinlastir(1.22 if delta > 0 else 1 / 1.22)
            event.accept()
        else:
            super().wheelEvent(event)


class OSMKaroYukleyici(QThread):
    tamamlandi = Signal(object, int)
    def __init__(self, karolar, onbellek, nesil, saglayici="osm", parent=None):
        super().__init__(parent)
        self.karolar, self.onbellek, self.nesil = list(karolar), dict(onbellek or {}), nesil
        self.saglayici = saglayici
    def run(self):
        sonuc = {}
        oturum = requests.Session()
        oturum.headers.update({"User-Agent": "IsTakipParselHaritasi/1.0 (OpenStreetMap tile viewer)"})
        for z, x, y in self.karolar:
            anahtar = (self.saglayici, z, x, y)
            if anahtar in self.onbellek:
                sonuc[anahtar] = self.onbellek[anahtar]
                continue
            try:
                if self.saglayici == "uydu":
                    url = "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{}/{}/{}".format(z, y, x)
                else:
                    url = "https://tile.openstreetmap.org/{}/{}/{}.png".format(z, x, y)
                cevap = oturum.get(url, timeout=8)
                cevap.raise_for_status()
                if cevap.headers.get("Content-Type", "").lower().startswith("image/"):
                    sonuc[anahtar] = cevap.content
            except Exception:
                continue
        self.tamamlandi.emit(sonuc, self.nesil)


class KayitliParsellerHaritasi(QDialog):
    """Yerel TKGM geometrilerini mahalle ve Fen işi katmanlarıyla gösterir; ağ isteği yapmaz."""
    DURUM_RENK = {
        "Aktif": ("#DDF3E3", "#23834A"),
        "Pasif": ("#FCE6D5", "#C66A25"),
        "Bekliyor": ("#E8EDF3", "#778493"),
        "Belirsiz": ("#E8EDF3", "#778493"),
        "Hata": ("#F8DEDE", "#B94141"),
    }

    def __init__(self, parent=None, fen_kayitlari=None):
        super().__init__(parent)
        self.setWindowTitle("Kayıtlı Parseller Haritası")
        self.resize(1450, 850)
        self.setMinimumSize(980, 620)
        self.kayitlar = []
        self.geometrisiz_kayitlar = []
        self.gosterilen = []
        self.fen_kayitlari = list(fen_kayitlari or [])
        self._fen_etki_anahtarlar = set()
        self._fen_etki_baslik = ""
        self.osm_onbellek = {}
        self._osm_nesil = 0
        self._osm_thread = None
        self._harita_projeksiyonu = None
        self._verileri_oku()

        ana = QVBoxLayout(self)
        ana.setContentsMargins(16, 14, 16, 14)
        ana.setSpacing(12)
        ust = QHBoxLayout()
        ust.setSpacing(10)
        baslik = QLabel("Kayıtlı Parseller Haritası")
        baslik.setObjectName("v3HaritaBaslik")
        baslik.setStyleSheet("font-size:16pt;font-weight:700;")
        ust.addWidget(baslik)
        self.sayac = QLabel()
        self.sayac.setObjectName("v3HaritaSayac")
        self.sayac.setMinimumHeight(30)
        ust.addWidget(self.sayac)
        ust.addStretch(1)
        self.ara = QLineEdit()
        self.ara.setPlaceholderText("Mahalle, ada veya parsel ara...")
        self.ara.setClearButtonEnabled(True)
        self.ara.setMaximumWidth(300)
        self.ara.textChanged.connect(self.filtrele)
        ust.addWidget(self.ara)
        self.durum = QComboBox()
        self.durum.addItem("Tüm durumlar", "tum")
        for x in ("Aktif", "Pasif", "Bekliyor", "Belirsiz", "Hata"):
            self.durum.addItem(x, x)
        self.durum.currentIndexChanged.connect(self.filtrele)
        ust.addWidget(self.durum)
        ana.addLayout(ust)

        govde = QSplitter(Qt.Orientation.Horizontal)
        sol = QWidget()
        sol.setObjectName("v3HaritaKatmanPaneli")
        sol_ly = QVBoxLayout(sol)
        sol_ly.setContentsMargins(12, 12, 12, 12)
        sol_ly.setSpacing(9)
        katman_baslik = QLabel("KATMANLAR")
        katman_baslik.setObjectName("v3HaritaBolumBaslik")
        sol_ly.addWidget(katman_baslik)
        self.katman_turu = QComboBox()
        self.katman_turu.addItem("Mahallelere göre", "mahalle")
        self.katman_turu.addItem("Fen işlerine göre", "is")
        self.katman_turu.currentIndexChanged.connect(self.katmanlari_doldur)
        sol_ly.addWidget(self.katman_turu)
        # Harita katmanları bağımsız açılıp kapatılabilir.
        self.katman_aktif = QCheckBox("Aktif parseller")
        self.katman_pasif = QCheckBox("Pasif parseller")
        self.katman_hareket = QCheckBox("Hareket zinciri parselleri")
        self.katman_diger = QCheckBox("Diğer / belirsiz")
        self.osm_altlik = QCheckBox("Harita altlığını göster")
        self.osm_altlik.setToolTip("Yol haritası veya uydu görüntüsünü internet üzerinden yükler.")
        self.osm_altlik.toggled.connect(self._ciz)
        self.altlik_turu = QComboBox()
        self.altlik_turu.addItem("Yol haritası (OpenStreetMap)", "osm")
        self.altlik_turu.addItem("Uydu görüntüsü (Esri)", "uydu")
        self.altlik_turu.currentIndexChanged.connect(lambda _=0: self._ciz() if self.osm_altlik.isChecked() else None)
        sol_ly.addWidget(self.osm_altlik)
        sol_ly.addWidget(self.altlik_turu)
        for cb in (self.katman_aktif, self.katman_pasif, self.katman_hareket, self.katman_diger):
            cb.setChecked(True)
            cb.toggled.connect(self.filtrele)
            sol_ly.addWidget(cb)
        self.komsu_vurgula = QCheckBox("Seçili parselin komşularını vurgula")
        self.komsu_vurgula.setChecked(True)
        self.komsu_vurgula.toggled.connect(lambda _=False: self._komsulari_vurgula())
        sol_ly.addWidget(self.komsu_vurgula)
        self.hareket_oklari = QCheckBox("Parsel hareket oklarını göster")
        self.hareket_oklari.setChecked(True)
        self.hareket_oklari.toggled.connect(self._ciz)
        sol_ly.addWidget(self.hareket_oklari)
        self.fen_yogunluk = QCheckBox("Fen işi yoğunluğunu göster")
        self.fen_yogunluk.setToolTip("Her parselin ilişkili Fen işi sayısını harita üzerinde işaretler.")
        self.fen_yogunluk.toggled.connect(self._ciz)
        sol_ly.addWidget(self.fen_yogunluk)
        self.katman_listesi = QListWidget()
        self.katman_listesi.currentItemChanged.connect(self.filtrele)
        sol_ly.addWidget(self.katman_listesi, 1)
        self.katman_bilgi = QLabel("Bir mahalle veya iş seçerek haritayı daraltın.")
        self.katman_bilgi.setWordWrap(True)
        sol_ly.addWidget(self.katman_bilgi)
        self.geometrisiz_dugme = QPushButton("Koordinatı olmayan kayıtlar")
        self.geometrisiz_dugme.clicked.connect(self.geometrisizleri_goster)
        sol_ly.addWidget(self.geometrisiz_dugme)
        sol.setMinimumWidth(190)
        sol.setMaximumWidth(270)
        govde.addWidget(sol)

        self.sahne = QGraphicsScene(self)
        self.sahne.selectionChanged.connect(self.coklu_secim_degisti)
        self.harita = ZoomableParselView(self.sahne)
        govde.addWidget(self.harita)

        yan = QWidget()
        yan.setObjectName("v3HaritaDetayPaneli")
        yan_ly = QVBoxLayout(yan)
        yan_ly.setContentsMargins(12, 12, 12, 12)
        yan_ly.setSpacing(9)
        self.detay_baslik = QLabel("Parsel seçin")
        self.detay_baslik.setObjectName("v3HaritaDetayBaslik")
        self.detay_baslik.setWordWrap(True)
        self.detay_baslik.setStyleSheet("font-size:12pt;font-weight:700;")
        yan_ly.addWidget(self.detay_baslik)
        self.detay = QLabel("Haritada bir parsele tıklayarak kayıt ve ilişkili Fen işi bilgilerini görüntüleyin.")
        self.detay.setWordWrap(True)
        self.detay.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.detay.setAlignment(Qt.AlignmentFlag.AlignTop)
        yan_ly.addWidget(self.detay, 1)
        self.coklu_secim_bilgi = QLabel("Çoklu seçim: Ctrl tuşunu basılı tutarak parselleri tıklayın.")
        self.coklu_secim_bilgi.setWordWrap(True)
        yan_ly.addWidget(self.coklu_secim_bilgi)
        coklu_ozet = QPushButton("Seçilen parselleri özetle")
        coklu_ozet.clicked.connect(self.coklu_secim_ozetle)
        yan_ly.addWidget(coklu_ozet)
        coklu_kopya = QPushButton("Seçilen parselleri Excel'e kopyala")
        coklu_kopya.setToolTip("Seçilen parselleri sütunlu biçimde panoya kopyalar; Excel'e doğrudan yapıştırabilirsiniz.")
        coklu_kopya.clicked.connect(self.coklu_secim_kopyala)
        yan_ly.addWidget(coklu_kopya)
        coklu_temizle = QPushButton("Çoklu seçimi temizle")
        coklu_temizle.clicked.connect(self.coklu_secimi_temizle)
        yan_ly.addWidget(coklu_temizle)
        grup_yakin = QPushButton("Seçili parsel grubuna yaklaş")
        grup_yakin.setToolTip("Seçtiğiniz tüm parselleri aynı anda harita ekranına sığdırır.")
        grup_yakin.clicked.connect(self.coklu_secim_grubuna_yakinlas)
        yan_ly.addWidget(grup_yakin)
        rapor_btn = QPushButton("Seçili parsellerin inceleme raporu")
        rapor_btn.setToolTip("Seçili parsellerin alan, durum ve temel bilgilerini özetler.")
        rapor_btn.clicked.connect(self.coklu_secim_inceleme_raporu)
        yan_ly.addWidget(rapor_btn)
        fen_analiz_btn = QPushButton("Fen bağlantı analizini göster")
        fen_analiz_btn.setToolTip("Seçili parsellerle ilişkili Fen işlerini topluca listeler.")
        fen_analiz_btn.clicked.connect(self.coklu_secim_fen_analizi)
        yan_ly.addWidget(fen_analiz_btn)
        hareket_kars_btn = QPushButton("Eski / yeni parsel karşılaştırması")
        hareket_kars_btn.setToolTip("Seçili parsellerin geçtiği Fen kayıtlarındaki eski, ara ve yeni parselleri karşılaştırır.")
        hareket_kars_btn.clicked.connect(self.coklu_secim_hareket_karsilastir)
        yan_ly.addWidget(hareket_kars_btn)
        zincir_btn = QPushButton("Seçili parselin hareket zincirini göster")
        zincir_btn.setToolTip("Seçili parselin bağlı olduğu eski ve yeni parsel hareketlerini tarih sırasıyla listeler.")
        zincir_btn.clicked.connect(self.parsel_hareket_zaman_cizelgesi)
        yan_ly.addWidget(zincir_btn)
        etki_temizle = QPushButton("Fen etki alanı vurgusunu temizle")
        etki_temizle.clicked.connect(self.fen_etki_vurgusunu_temizle)
        yan_ly.addWidget(etki_temizle)
        self.fen_butonlar = QVBoxLayout()
        self.fen_butonlar.setSpacing(5)
        yan_ly.addLayout(self.fen_butonlar)
        yakin = QHBoxLayout()
        eksi = QPushButton("−")
        eksi.setToolTip("Uzaklaştır")
        eksi.clicked.connect(lambda: self.harita.yakinlastir(1 / 1.35))
        arti = QPushButton("+")
        arti.setToolTip("Yakınlaştır")
        arti.clicked.connect(lambda: self.harita.yakinlastir(1.35))
        yakin.addWidget(eksi)
        yakin.addWidget(arti)
        yan_ly.addLayout(yakin)
        seciliye = QPushButton("Seçili parsele yaklaş")
        seciliye.setToolTip("Haritada en son tıkladığınız parsele odaklanır. Parselde çift tıklamak da aynı işi yapar.")
        seciliye.clicked.connect(lambda: self.parsel_yakinlas(self.secili_kayit, self.secili_sekil))
        yan_ly.addWidget(seciliye)
        self.olcum_dugme = QCheckBox("Haritada mesafe ölç")
        self.olcum_dugme.setToolTip("İki noktaya sırayla tıklayarak aralarındaki yaklaşık mesafeyi ölçün.")
        self.olcum_dugme.toggled.connect(self.olcum_modunu_degistir)
        yan_ly.addWidget(self.olcum_dugme)
        self.olcum_sonuc = QLabel("Mesafe ölçümü için kutuyu işaretleyin.")
        self.olcum_sonuc.setWordWrap(True)
        yan_ly.addWidget(self.olcum_sonuc)
        alan_btn = QPushButton("Seçili parselin alanını hesapla")
        alan_btn.clicked.connect(self.secili_parsel_alani)
        yan_ly.addWidget(alan_btn)
        tumune = QPushButton("Katmanın tamamını göster")
        tumune.clicked.connect(self.harita_sigdir)
        yan_ly.addWidget(tumune)
        disari = QHBoxLayout()
        png = QPushButton("PNG dışa aktar")
        png.clicked.connect(self.png_disa_aktar)
        pdf = QPushButton("PDF dışa aktar")
        pdf.clicked.connect(self.pdf_disa_aktar)
        disari.addWidget(png)
        disari.addWidget(pdf)
        yan_ly.addLayout(disari)
        govde.addWidget(yan)
        self.setStyleSheet(self.styleSheet() + """
            QWidget#v3HaritaKatmanPaneli, QWidget#v3HaritaDetayPaneli {
                background:palette(alternate-base); border:1px solid palette(mid); border-radius:10px;
            }
            QLabel#v3HaritaBaslik { padding:2px 0 5px 0; font-size:16pt; font-weight:700; }
            QLabel#v3HaritaBolumBaslik { color:palette(highlight); font-weight:800; letter-spacing:1px; padding-bottom:5px; }
            QLabel#v3HaritaDetayBaslik { padding-bottom:6px; }
            QLabel#v3HaritaSayac { background:palette(base); border:1px solid palette(mid); border-radius:8px; padding:5px 11px; font-weight:700; }
            QLineEdit, QComboBox { min-height:29px; padding:3px 8px; border-radius:6px; }
            QPushButton { min-height:30px; padding:4px 10px; border-radius:7px; }
            QListWidget { border:1px solid palette(mid); border-radius:7px; padding:3px; }
            QLabel#v3HaritaDipnot { color:palette(mid); padding:3px 2px; font-size:9pt; }
        """)
        govde.setStretchFactor(0, 0)
        govde.setStretchFactor(1, 1)
        govde.setStretchFactor(2, 0)
        govde.setSizes([220, 970, 260])
        ana.addWidget(govde, 1)

        aciklama = QLabel("Fare tekerleğiyle yakınlaşın/uzaklaşın, sol tuşla haritayı sürükleyin. Yalnızca yerel parsel_kayitlari.db içindeki koordinatı bulunan kayıtlar çizilir; TKGM'ye sorgu gönderilmez.")
        aciklama.setObjectName("v3HaritaDipnot")
        aciklama.setWordWrap(True)
        ana.addWidget(aciklama)
        self.secili_kayit = None
        self.secili_sekil = None
        self.olcum_noktalari = []
        self.olcum_cizgileri = []
        self.harita.olcum_callback = self.olcum_noktasi_eklendi
        self.katmanlari_doldur()
        self.filtrele()

    @staticmethod
    def _ringler(geo):
        sonuc = []
        def poligon_ekle(pol):
            if not isinstance(pol, list) or not pol:
                return
            dis = pol[0] if isinstance(pol[0], list) else pol
            pts = []
            for p in dis:
                try:
                    x, y = float(p[0]), float(p[1])
                    if math.isfinite(x) and math.isfinite(y) and -180 <= x <= 180 and -90 <= y <= 90:
                        pts.append((x, y))
                except (TypeError, ValueError, IndexError):
                    continue
            if len(pts) >= 3:
                sonuc.append(pts)
        if not isinstance(geo, dict):
            return sonuc
        coords = geo.get("coordinates") or []
        if geo.get("type") == "Polygon":
            poligon_ekle(coords)
        elif geo.get("type") == "MultiPolygon":
            for pol in coords:
                poligon_ekle(pol)
        return sonuc

    @staticmethod
    def _anahtar(mahalle, ada, parsel):
        return (katla(str(mahalle or "")), katla(str(ada or "")), katla(str(parsel or "")))

    def _verileri_oku(self):
        try:
            con = sqlite3.connect(DB_PATH, timeout=10)
            con.row_factory = sqlite3.Row
            sutunlar = {r[1] for r in con.execute("PRAGMA table_info(parcels)")}
            gerekli = {"il", "ilce", "mahalle", "ada", "parsel"}
            if not gerekli.issubset(sutunlar):
                con.close()
                return
            rows = [dict(r) for r in con.execute("SELECT * FROM parcels ORDER BY mahalle, ada, parsel")]
            con.close()
        except Exception:
            return
        for r in rows:
            veri = {}
            try:
                veri = json.loads(r.get("ham_parsel") or "{}")
            except (TypeError, ValueError):
                pass
            geo = veri.get("geometry") if isinstance(veri, dict) else None
            if not geo and isinstance(veri, dict) and isinstance(veri.get("feature"), dict):
                geo = veri["feature"].get("geometry")
            if not geo and isinstance(veri, dict) and veri.get("type") in ("Polygon", "MultiPolygon"):
                geo = veri
            rings = self._ringler(geo)
            if not rings:
                pts = []
                for parca in str(r.get("koordinatlar") or "").split(";"):
                    try:
                        lat, lon = [float(x.strip()) for x in parca.split(",", 1)]
                        if math.isfinite(lat) and math.isfinite(lon) and -90 <= lat <= 90 and -180 <= lon <= 180:
                            pts.append((lon, lat))
                    except (TypeError, ValueError):
                        continue
                if len(pts) >= 3:
                    rings = [pts]
            self.kayitlar.append({"kayit": r, "ringler": rings})
            if not rings:
                self.geometrisiz_kayitlar.append(r)
            try:
                devam = json.loads(r.get("devam_parseller") or "[]")
            except (TypeError, ValueError):
                devam = []
            if isinstance(devam, list):
                for alt in devam:
                    if not isinstance(alt, dict):
                        continue
                    ar = self._ringler(alt.get("geometry"))
                    if not ar:
                        ap = []
                        for parca in str(alt.get("koordinatlar") or "").split(";"):
                            try:
                                lat, lon = [float(x.strip()) for x in parca.split(",", 1)]
                                if math.isfinite(lat) and math.isfinite(lon) and -90 <= lat <= 90 and -180 <= lon <= 180:
                                    ap.append((lon, lat))
                            except (TypeError, ValueError):
                                continue
                        if len(ap) >= 3:
                            ar = [ap]
                    if ar:
                        alt_kayit = dict(r)
                        alt_kayit.update(alt)
                        alt_kayit["mahalle"] = r.get("mahalle")
                        alt_kayit["status"] = alt.get("durum") or r.get("status")
                        alt_kayit["_hareket_parseli"] = True
                        alt_kayit["_hareket_koku"] = self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))
                        self.kayitlar.append({"kayit": alt_kayit, "ringler": ar})

    def katmanlari_doldur(self, *_):
        if not hasattr(self, "katman_listesi"):
            return
        self.katman_listesi.blockSignals(True)
        self.katman_listesi.clear()
        tur = self.katman_turu.currentData()
        if tur == "mahalle":
            from PySide6.QtWidgets import QListWidgetItem
            tum = QListWidgetItem("Tüm mahalleler")
            tum.setData(Qt.ItemDataRole.UserRole, None)
            self.katman_listesi.addItem(tum)
            mahalleler = sorted({str(x["kayit"].get("mahalle") or "").strip()
                                 for x in self.kayitlar if str(x["kayit"].get("mahalle") or "").strip()},
                                key=lambda x: katla(x))
            for mah in mahalleler:
                it = QListWidgetItem(mah)
                it.setData(Qt.ItemDataRole.UserRole, ("mahalle", katla(mah)))
                self.katman_listesi.addItem(it)
            self.katman_bilgi.setText(f"{len(mahalleler)} mahalle katmanı")
        else:
            from PySide6.QtWidgets import QListWidgetItem
            tum = QListWidgetItem("Tüm Fen işleri")
            tum.setData(Qt.ItemDataRole.UserRole, None)
            self.katman_listesi.addItem(tum)
            for i, r in enumerate(self.fen_kayitlari):
                eski = ", ".join(f"{a}/{p}" for a, p in (r.get("eski") or []))
                yeni = ", ".join(f"{a}/{p}" for a, p in (r.get("yeni") or []))
                ara = ", ".join(f"{a}/{p}" for a, p in (r.get("ara") or []))
                islem = r.get("tur") or "Fen işi"
                is_no = f"#{r.get('work_id')}" if r.get("work_id") else f"Fen #{r.get('id') or i+1}"
                aciklama = f"{is_no} · {r.get('mahalle') or '-'} · {islem} · {eski or '–'} → {yeni or '–'}" + (f" · Ara: {ara}" if ara else "")
                it = QListWidgetItem(aciklama)
                anahtarlar = set()
                for a, p in list(r.get("eski") or []) + list(r.get("yeni") or []) + list(r.get("ara") or []):
                    anahtarlar.add(self._anahtar(r.get("mahalle"), a, p))
                it.setData(Qt.ItemDataRole.UserRole, ("is", anahtarlar))
                self.katman_listesi.addItem(it)
            self.katman_bilgi.setText(f"{len(self.fen_kayitlari)} Fen işi katmanı")
        self.katman_listesi.setCurrentRow(0)
        self.katman_listesi.blockSignals(False)
        # Katman türü değiştiğinde yeni listenin filtresi ve yakın görünümü hemen uygulansın.
        self.filtrele()

    def filtrele(self, *_):
        aranan = katla(self.ara.text().strip()) if hasattr(self, "ara") else ""
        durum = self.durum.currentData() if hasattr(self, "durum") else "tum"
        secim = self.katman_listesi.currentItem().data(Qt.ItemDataRole.UserRole) if hasattr(self, "katman_listesi") and self.katman_listesi.currentItem() else None
        self.gosterilen = []
        for item in self.kayitlar:
            r = item["kayit"]
            metin = katla(" ".join(str(r.get(k) or "") for k in ("il", "ilce", "mahalle", "ada", "parsel", "nitelik")))
            anahtar = self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))
            # Kullanıcı bir Fen işinin etki alanını özellikle istediğinde, mevcut
            # mahalle/durum/metin filtreleri dışında kalan ilgili geometrileri de göster.
            if anahtar in self._fen_etki_anahtarlar:
                if item["ringler"]:
                    self.gosterilen.append(item)
                continue
            if aranan and aranan not in metin:
                continue
            if durum != "tum" and str(r.get("status") or "Bekliyor") != durum:
                continue
            if r.get("_hareket_parseli"):
                if not self.katman_hareket.isChecked():
                    continue
            else:
                st = katla(str(r.get("status") or "Bekliyor"))
                if st == "aktif" and not self.katman_aktif.isChecked():
                    continue
                if st == "pasif" and not self.katman_pasif.isChecked():
                    continue
                if st not in ("aktif", "pasif") and not self.katman_diger.isChecked():
                    continue
            if secim and secim[0] == "mahalle" and katla(str(r.get("mahalle") or "")) != secim[1]:
                continue
            if secim and secim[0] == "is" and self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel")) not in secim[1]:
                continue
            if item["ringler"]:
                self.gosterilen.append(item)
        self.sayac.setText(f"• {len(self.gosterilen)} çizilebilir parsel")
        if hasattr(self, "geometrisiz_dugme"):
            self.geometrisiz_dugme.setText(f"Koordinatı olmayan kayıtlar ({len(self.geometrisiz_kayitlar)})")
            self.geometrisiz_dugme.setEnabled(bool(self.geometrisiz_kayitlar))
        self._ciz()

    def geometrisizleri_goster(self):
        """Geometrisi bulunmayan kayıtları ayrı pencerede listeler; veritabanına dokunmaz."""
        kayitlar = self.geometrisiz_kayitlar
        pencere = QDialog(self)
        pencere.setWindowTitle("Koordinatı Olmayan Parsel Kayıtları")
        pencere.resize(850, 520)
        pencere.setObjectName("v3GeometrisizDialog")
        yerlesim = QVBoxLayout(pencere)
        yerlesim.setContentsMargins(18, 16, 18, 16)
        yerlesim.setSpacing(12)
        aciklama = QLabel(
            f"{len(kayitlar)} kayıt için çizilebilir parsel geometrisi bulunamadı. "
            "Bu kayıtlar veritabanında korunur; liste yeni TKGM sorgusu başlatmaz."
        )
        aciklama.setWordWrap(True)
        aciklama.setObjectName("v3DialogAciklama")
        yerlesim.addWidget(aciklama)
        tablo = QTableWidget(len(kayitlar), 6)
        tablo.setObjectName("v3GeometrisizTablo")
        tablo.setHorizontalHeaderLabels(["İlçe", "Mahalle", "Ada", "Parsel", "Durum", "Nitelik"])
        tablo.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tablo.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        tablo.setAlternatingRowColors(True)
        tablo.setSortingEnabled(True)
        for satir, kayit in enumerate(kayitlar):
            degerler = [
                kayit.get("ilce"), kayit.get("mahalle"), kayit.get("ada"),
                kayit.get("parsel"), kayit.get("status"), kayit.get("nitelik")
            ]
            for sutun, deger in enumerate(degerler):
                tablo.setItem(satir, sutun, QTableWidgetItem(str(deger or "–")))
        tablo.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        tablo.horizontalHeader().setStretchLastSection(True)
        yerlesim.addWidget(tablo, 1)
        tablo.setMinimumHeight(300)
        kapat = QPushButton("Kapat")
        kapat.setObjectName("v3GeometrisizKapat")
        kapat.setMinimumHeight(36)
        kapat.clicked.connect(pencere.accept)
        yerlesim.addWidget(kapat, 0, Qt.AlignmentFlag.AlignRight)
        pencere.exec()

    def coklu_secim_kayitlari(self):
        """Çok parçalı geometrilerde aynı veri kaydını yalnızca bir kez say."""
        sonuc, gorulen = [], set()
        for oge in self.sahne.selectedItems():
            if not isinstance(oge, KayitliParselSekli):
                continue
            kayit = oge.kayit
            anahtar = self._anahtar(kayit.get("mahalle"), kayit.get("ada"), kayit.get("parsel"))
            if anahtar not in gorulen:
                gorulen.add(anahtar)
                sonuc.append(kayit)
        return sonuc

    def coklu_secim_sayaci(self):
        if hasattr(self, "coklu_secim_bilgi"):
            adet = len(self.coklu_secim_kayitlari())
            self.coklu_secim_bilgi.setText(
                f"{adet} parsel seçili. Birden fazla seçim için Ctrl + tıklama kullanın."
            )

    def coklu_secim_degisti(self):
        self.coklu_secim_sayaci()
        self._komsulari_vurgula()

    def coklu_secim_grubuna_yakinlas(self):
        secililer = [x for x in self.sahne.selectedItems() if isinstance(x, KayitliParselSekli)]
        if not secililer:
            QMessageBox.information(self, "Çoklu seçim", "Önce Ctrl tuşuyla haritadan parsel seçin.")
            return
        alan = secililer[0].sceneBoundingRect()
        for oge in secililer[1:]:
            alan = alan.united(oge.sceneBoundingRect())
        alan = alan.adjusted(-max(alan.width() * 0.12, 12), -max(alan.height() * 0.12, 12),
                             max(alan.width() * 0.12, 12), max(alan.height() * 0.12, 12))
        self.harita.fitInView(alan, Qt.AspectRatioMode.KeepAspectRatio)
        self.harita.etiketleri_guncelle()

    def coklu_secim_ozetle(self):
        kayitlar = self.coklu_secim_kayitlari()
        if not kayitlar:
            self.detay_baslik.setText("Çoklu parsel seçimi")
            self.detay.setText("Özetlemek için haritada Ctrl tuşunu basılı tutarak birden fazla parsele tıklayın.")
            return
        durumlar = {}
        alan_toplam = 0.0
        alan_adet = 0
        satirlar = []
        for r in kayitlar:
            durum = str(r.get("status") or "Belirsiz")
            durumlar[durum] = durumlar.get(durum, 0) + 1
            try:
                if r.get("alan") not in (None, ""):
                    alan_toplam += float(r.get("alan"))
                    alan_adet += 1
            except (TypeError, ValueError):
                pass
            satirlar.append(
                f"{r.get('mahalle') or '-'} · {r.get('ada') or '-'}/{r.get('parsel') or '-'} · {durum}"
            )
        durum_metni = " · ".join(f"{k}: {v}" for k, v in sorted(durumlar.items()))
        alan_metni = (f"{alan_toplam:,.2f} m²".replace(",", "X").replace(".", ",").replace("X", ".")
                      if alan_adet else "Kayıtlı alan bilgisi yok")
        liste = "<br>".join(html.escape(x) for x in satirlar[:15])
        if len(satirlar) > 15:
            liste += f"<br>… ve {len(satirlar)-15} parsel daha"
        self.detay_baslik.setText(f"Çoklu seçim özeti · {len(kayitlar)} parsel")
        self.detay.setText(
            "<div style='font-family:Segoe UI,Arial;color:#263746;'>"
            f"<b>Toplam kayıtlı alan:</b> {alan_metni}<br>"
            f"<b>Alanı bulunan kayıt:</b> {alan_adet}/{len(kayitlar)}<br>"
            f"<b>Durum dağılımı:</b> {html.escape(durum_metni)}<hr>{liste}</div>"
        )

    def coklu_secim_inceleme_raporu(self):
        """Seçili parseller için ekrandan okunabilir toplu inceleme özeti."""
        kayitlar = self.coklu_secim_kayitlari()
        if not kayitlar:
            QMessageBox.information(self, "İnceleme raporu", "Önce haritadan bir veya daha fazla parsel seçin.")
            return
        durumlar, nitelikler = {}, {}
        alan_toplam, alan_adet = 0.0, 0
        satirlar = []
        for r in kayitlar:
            durum = str(r.get("status") or "Belirsiz")
            durumlar[durum] = durumlar.get(durum, 0) + 1
            nitelik = str(r.get("nitelik") or "Nitelik belirtilmemiş")
            nitelikler[nitelik] = nitelikler.get(nitelik, 0) + 1
            try:
                if r.get("alan") not in (None, ""):
                    alan_toplam += float(r.get("alan"))
                    alan_adet += 1
            except (TypeError, ValueError):
                pass
            satirlar.append(
                f"{r.get('mahalle') or '-'} · {r.get('ada') or '-'}/{r.get('parsel') or '-'}"
                f" · {durum} · {r.get('alan') or 'Alan yok'} m² · {nitelik}"
            )
        alan_metni = (f"{alan_toplam:,.2f} m²".replace(",", "X").replace(".", ",").replace("X", ".")
                      if alan_adet else "Kayıtlı alan bilgisi bulunamadı")
        durum_metni = " | ".join(f"{k}: {v}" for k, v in sorted(durumlar.items()))
        nitelik_metni = " | ".join(f"{k}: {v}" for k, v in sorted(nitelikler.items()))
        metin = (
            f"<h3>Seçili Parsel İnceleme Özeti</h3>"
            f"<b>Parsel sayısı:</b> {len(kayitlar)}<br>"
            f"<b>Toplam kayıtlı alan:</b> {html.escape(alan_metni)} "
            f"<span style='color:#64748B'>(alanı bulunan {alan_adet} kayıt)</span><br>"
            f"<b>Durum dağılımı:</b> {html.escape(durum_metni)}<br>"
            f"<b>Nitelik dağılımı:</b> {html.escape(nitelik_metni)}"
            "<hr><b>Parsel listesi</b><br>" +
            "<br>".join(html.escape(x) for x in satirlar)
            + "<hr><span style='color:#64748B'>Alan toplamı yalnızca veritabanında kayıtlı alanların toplamıdır; resmî ölçüm değildir.</span>"
        )
        kutu = QMessageBox(self)
        kutu.setWindowTitle("Seçili parsellerin inceleme raporu")
        kutu.setIcon(QMessageBox.Icon.Information)
        kutu.setTextFormat(Qt.TextFormat.RichText)
        kutu.setText(metin)
        kutu.setStandardButtons(QMessageBox.StandardButton.Ok)
        kutu.setMinimumWidth(650)
        kutu.exec()

    def coklu_secim_fen_analizi(self):
        """Seçili parsellerle ilişkili Fen işlerini tek listede toplar."""
        kayitlar = self.coklu_secim_kayitlari()
        if not kayitlar:
            QMessageBox.information(self, "Fen bağlantı analizi", "Önce haritadan parsel seçin.")
            return
        eslesmeler = []
        gorulen = set()
        for r in kayitlar:
            parsel_no = f"{r.get('mahalle') or '-'} · {r.get('ada') or '-'}/{r.get('parsel') or '-'}"
            for fen in self._fen_islerini_bul(r):
                kimlik = fen.get("work_id") or fen.get("id")
                anahtar = (
                    self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel")),
                    kimlik, str(fen.get("tur") or ""), str(fen.get("tarih") or "")
                )
                if anahtar in gorulen:
                    continue
                gorulen.add(anahtar)
                eslesmeler.append((parsel_no, fen))
        if not eslesmeler:
            QMessageBox.information(self, "Fen bağlantı analizi", "Seçili parsellerle eşleşen kayıtlı Fen işi bulunamadı.")
            return
        satirlar = []
        for parsel_no, fen in eslesmeler:
            kimlik = fen.get("work_id") or fen.get("id") or "-"
            satirlar.append(
                f"<tr><td>{html.escape(parsel_no)}</td>"
                f"<td>#{html.escape(str(kimlik))}</td>"
                f"<td>{html.escape(str(fen.get('tur') or 'Tür belirtilmemiş'))}</td>"
                f"<td>{html.escape(str(fen.get('tarih') or 'Tarih yok'))}</td></tr>"
            )
        metin = (
            f"<h3>Fen bağlantı analizi</h3><b>Seçili parsel:</b> {len(kayitlar)}"
            f"<br><b>Eşleşen parsel–Fen işi bağlantısı:</b> {len(eslesmeler)}"
            "<table width='100%' cellspacing='4'><tr><th>Parsel</th><th>Fen no</th><th>İşlem</th><th>Tarih</th></tr>"
            + "".join(satirlar) + "</table>"
        )
        kutu = QMessageBox(self)
        kutu.setWindowTitle("Fen bağlantı analizi")
        kutu.setIcon(QMessageBox.Icon.Information)
        kutu.setTextFormat(Qt.TextFormat.RichText)
        kutu.setText(metin)
        kutu.setStandardButtons(QMessageBox.StandardButton.Ok)
        kutu.setMinimumWidth(760)
        kutu.exec()

    def coklu_secim_hareket_karsilastir(self):
        """Fen kayıtlarında seçili parsellerin eski/ara/yeni taraflarını karşılaştırır."""
        kayitlar = self.coklu_secim_kayitlari()
        if not kayitlar:
            QMessageBox.information(self, "Parsel hareket karşılaştırması", "Önce haritadan parsel seçin.")
            return
        secili_anahtarlar = {
            self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel")): r for r in kayitlar
        }
        satirlar, gorulen = [], set()
        for fen in self.fen_kayitlari:
            eski = list(fen.get("eski") or [])
            ara = list(fen.get("ara") or [])
            yeni = list(fen.get("yeni") or [])
            tum = [("Eski", eski), ("Ara", ara), ("Yeni", yeni)]
            eslesen = []
            for taraf, liste in tum:
                for ada, parsel in liste:
                    anahtar = self._anahtar(fen.get("mahalle"), ada, parsel)
                    if anahtar in secili_anahtarlar:
                        eslesen.append((taraf, f"{ada}/{parsel}"))
            if not eslesen:
                continue
            kimlik = fen.get("work_id") or fen.get("id")
            imza = (kimlik, str(fen.get("tur") or ""), str(fen.get("tarih") or ""))
            if imza in gorulen:
                continue
            gorulen.add(imza)
            def liste_yaz(liste):
                return ", ".join(f"{a}/{p}" for a, p in liste) or "—"
            eslesen_metin = ", ".join(f"{taraf}: {no}" for taraf, no in eslesen)
            satirlar.append(
                f"<tr><td>#{html.escape(str(kimlik or '-'))}</td>"
                f"<td>{html.escape(str(fen.get('tur') or 'Tür yok'))}</td>"
                f"<td>{html.escape(str(fen.get('tarih') or 'Tarih yok'))}</td>"
                f"<td>{html.escape(liste_yaz(eski))}</td>"
                f"<td>{html.escape(liste_yaz(ara))}</td>"
                f"<td>{html.escape(liste_yaz(yeni))}</td>"
                f"<td>{html.escape(eslesen_metin)}</td></tr>"
            )
        if not satirlar:
            QMessageBox.information(
                self, "Parsel hareket karşılaştırması",
                "Seçili parsellerin eski/ara/yeni listelerinde geçtiği bir Fen hareket kaydı bulunamadı."
            )
            return
        metin = (
            "<h3>Eski / Ara / Yeni Parsel Karşılaştırması</h3>"
            f"<b>Seçili parsel:</b> {len(kayitlar)}<br>"
            f"<b>Eşleşen Fen hareketi:</b> {len(satirlar)}"
            "<table width='100%' cellspacing='3'><tr><th>Fen no</th><th>İşlem</th><th>Tarih</th>"
            "<th>Eski parseller</th><th>Ara parseller</th><th>Yeni parseller</th><th>Seçili parselin yeri</th></tr>"
            + "".join(satirlar) + "</table>"
            "<hr><span style='color:#64748B'>Karşılaştırma, kayıtlı Fen işindeki eski/ara/yeni parsel listelerine dayanır; "
            "geometrik sınır veya resmî kadastro karşılaştırması değildir.</span>"
        )
        kutu = QMessageBox(self)
        kutu.setWindowTitle("Eski / yeni parsel karşılaştırması")
        kutu.setIcon(QMessageBox.Icon.Information)
        kutu.setTextFormat(Qt.TextFormat.RichText)
        kutu.setText(metin)
        kutu.setStandardButtons(QMessageBox.StandardButton.Ok)
        kutu.setMinimumWidth(1000)
        kutu.exec()

    def coklu_secim_kopyala(self):
        kayitlar = self.coklu_secim_kayitlari()
        if not kayitlar:
            QMessageBox.information(self, "Çoklu seçim", "Önce Ctrl tuşuyla bir veya daha fazla parsel seçin.")
            return
        basliklar = ["İl", "İlçe", "Mahalle", "Ada", "Parsel", "Durum", "Alan (m²)", "Nitelik", "Son kontrol"]
        alanlar = ["il", "ilce", "mahalle", "ada", "parsel", "status", "alan", "nitelik", "updated"]
        satirlar = ["\\t".join(basliklar)]
        for r in kayitlar:
            satirlar.append("\\t".join(str(r.get(k) or "") for k in alanlar))
        QGuiApplication.clipboard().setText("\\n".join(satirlar))
        self.coklu_secim_bilgi.setText(f"{len(kayitlar)} parsel panoya kopyalandı. Excel'de Ctrl+V ile yapıştırabilirsiniz.")

    def coklu_secimi_temizle(self):
        self.sahne.clearSelection()
        self.secili_kayit, self.secili_sekil = None, None
        self.detay_baslik.setText("Parsel seçin")
        self.detay.setText("Haritada bir parsele tıklayarak kayıt ve ilişkili Fen işi bilgilerini görüntüleyin.")
        self.coklu_secim_sayaci()

    def olcum_modunu_degistir(self, aktif):
        self.harita.olcum_modu = bool(aktif)
        self.olcum_noktalari = []
        self._olcum_cizgilerini_temizle()
        self.olcum_sonuc.setText("İlk ölçüm noktası için haritaya tıklayın." if aktif else "Mesafe ölçümü kapalı.")
        self.harita.setDragMode(QGraphicsView.DragMode.NoDrag if aktif else QGraphicsView.DragMode.ScrollHandDrag)

    def _olcum_cizgilerini_temizle(self):
        for oge in self.olcum_cizgileri:
            if oge.scene() is self.sahne:
                self.sahne.removeItem(oge)
        self.olcum_cizgileri = []

    def olcum_noktasi_eklendi(self, nokta):
        if not self.harita.olcum_modu:
            return
        self.olcum_noktalari.append(nokta)
        isaret = self.sahne.addEllipse(nokta.x()-4, nokta.y()-4, 8, 8,
                                       QPen(QColor("#145A9E"), 1.5), QBrush(QColor("#FFFFFF")))
        isaret.setZValue(40)
        self.olcum_cizgileri.append(isaret)
        if len(self.olcum_noktalari) == 1:
            self.olcum_sonuc.setText("Başlangıç noktası seçildi. Bitiş noktası için tekrar tıklayın.")
            return
        if len(self.olcum_noktalari) >= 2:
            a, b = self.olcum_noktalari[-2], self.olcum_noktalari[-1]
            cizgi = self.sahne.addLine(a.x(), a.y(), b.x(), b.y(), QPen(QColor("#145A9E"), 2.5, Qt.PenStyle.DashLine))
            cizgi.setZValue(39)
            self.olcum_cizgileri.append(cizgi)
            proj = self._harita_projeksiyonu
            if proj:
                metre = math.hypot(b.x()-a.x(), b.y()-a.y()) / max(proj[-1], 1e-12)
                sonuc = f"Ölçülen mesafe: {metre:.2f} m" if metre < 1000 else f"Ölçülen mesafe: {metre/1000:.3f} km"
                self.olcum_sonuc.setText(sonuc + "\\nYeni ölçüm için tekrar tıklayın.")
            self.olcum_noktalari = [b]

    def secili_parsel_alani(self):
        kayit = self.secili_kayit
        if not kayit:
            self.olcum_sonuc.setText("Önce haritadan bir parsel seçin.")
            return
        item = next((x for x in self.gosterilen if x.get("kayit") is kayit or x.get("kayit") == kayit), None)
        proj = self._harita_projeksiyonu
        if not item or not item.get("ringler") or not proj:
            self.olcum_sonuc.setText("Seçili parselin hesaplanabilir geometrisi bulunamadı.")
            return
        _minx, _maxx, _miny, _maxy, lon0, lat0, lon_m, lat_m, _olcek = proj
        alan = 0.0
        for ring in item["ringler"]:
            pts = [((x-lon0)*lon_m, (lat0-y)*lat_m) for x, y in ring]
            if len(pts) < 3:
                continue
            alan += abs(sum(pts[i][0]*pts[(i+1)%len(pts)][1] - pts[(i+1)%len(pts)][0]*pts[i][1]
                            for i in range(len(pts))) / 2.0)
        if alan <= 0:
            self.olcum_sonuc.setText("Parsel alanı hesaplanamadı.")
        else:
            self.olcum_sonuc.setText(f"Geometriden hesaplanan yaklaşık alan: {alan:,.2f} m²".replace(",", "X").replace(".", ",").replace("X", "."))

    def _ciz(self, *_):
        self._osm_nesil += 1  # Önceki katmanın geç gelen karo yanıtlarını geçersiz kıl.
        self.secili_kayit, self.secili_sekil = None, None
        self.sekil_kayitlari = []
        self.sahne.clear()
        noktalar = [p for item in self.gosterilen for ring in item["ringler"] for p in ring]
        if not noktalar:
            self.sahne.setSceneRect(0, 0, 900, 600)
            yazi = self.sahne.addText("Bu katmanda çizilebilir koordinatı olan parsel bulunamadı.\nKoordinatı olmayan kayıtlar korunur; yeni TKGM sorgusu yapılmaz.")
            yazi.setPos(150, 260)
            return
        minx, maxx = min(p[0] for p in noktalar), max(p[0] for p in noktalar)
        miny, maxy = min(p[1] for p in noktalar), max(p[1] for p in noktalar)
        dx, dy = max(maxx-minx, 1e-10), max(maxy-miny, 1e-10)
        # Yerel metre tabanlı equirectangular projeksiyon: küçük belediye/mahalle
        # alanlarında derece koordinatlarını doğrudan çizmek yerine metreye dönüştür.
        orta_lat = (miny + maxy) / 2
        orta_lon = (minx + maxx) / 2
        lat_m = 111132.0
        lon_m = max(111320.0 * math.cos(math.radians(orta_lat)), 1000.0)
        x_min_m, x_max_m = (minx - orta_lon) * lon_m, (maxx - orta_lon) * lon_m
        y_min_m, y_max_m = (miny - orta_lat) * lat_m, (maxy - orta_lat) * lat_m
        genislik, yukseklik = 1200.0, 850.0
        olcek = min(genislik / max(x_max_m - x_min_m, 0.01),
                    yukseklik / max(y_max_m - y_min_m, 0.01))
        self._harita_projeksiyonu = (minx, maxx, miny, maxy, orta_lon, orta_lat, lon_m, lat_m, olcek)
        merkezler, hedefler = {}, []
        for item in self.gosterilen:
            r = item["kayit"]
            st = str(r.get("status") or "Bekliyor")
            zemin, kenar = self.DURUM_RENK.get(st, self.DURUM_RENK["Bekliyor"])
            if r.get("_hareket_parseli"):
                zemin, kenar = "#E7E0F7", "#7555A5"
            if self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel")) in self._fen_etki_anahtarlar:
                zemin, kenar = "#C9E8FF", "#087E9B"
            tum_noktalar = [p for ring in item["ringler"] for p in ring]
            for ring in item["ringler"]:
                pol = QPolygonF([QPointF((x-orta_lon)*lon_m*olcek, (orta_lat-y)*lat_m*olcek) for x, y in ring])
                oge = KayitliParselSekli(pol, r, (zemin, kenar), self.parsel_secildi, self.parsel_yakinlas)
                self.sahne.addItem(oge)
                self.sekil_kayitlari.append(oge)
            if tum_noktalar:
                mx = sum(p[0] for p in tum_noktalar) / len(tum_noktalar)
                my = sum(p[1] for p in tum_noktalar) / len(tum_noktalar)
                merkez = QPointF((mx-orta_lon)*lon_m*olcek, (orta_lat-my)*lat_m*olcek)
                if r.get("_hareket_parseli"):
                    hedefler.append((r, merkez))
                else:
                    merkezler[self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))] = merkez
        # Parsel başına ilişkili Fen işi sayısını harita üzerinde yoğunluk işaretiyle göster.
        if hasattr(self, "fen_yogunluk") and self.fen_yogunluk.isChecked():
            fen_sayilari = {}
            for fen in self.fen_kayitlari:
                kimlik = fen.get("work_id") or fen.get("id") or id(fen)
                anahtarlar = {
                    self._anahtar(fen.get("mahalle"), a, p)
                    for a, p in list(fen.get("eski") or []) + list(fen.get("yeni") or []) + list(fen.get("ara") or [])
                }
                for anahtar in anahtarlar:
                    fen_sayilari.setdefault(anahtar, set()).add(kimlik)
            for anahtar, merkez in merkezler.items():
                adet = len(fen_sayilari.get(anahtar, set()))
                if not adet:
                    continue
                yaricap = 8.0 + min(adet, 8) * 2.0
                isaret = self.sahne.addEllipse(
                    merkez.x() - yaricap, merkez.y() - yaricap, yaricap * 2, yaricap * 2,
                    QPen(QColor("#B45309"), 1.8), QBrush(QColor(245, 158, 11, 105))
                )
                isaret.setZValue(3)
                isaret.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
                sayi_yazi = self.sahne.addText(str(adet))
                sayi_yazi.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
                sayi_yazi.setDefaultTextColor(QColor("#713F12"))
                sayi_yazi.setPos(merkez.x() - 4, merkez.y() - 8)
                sayi_yazi.setZValue(4)
                sayi_yazi.setAcceptedMouseButtons(Qt.MouseButton.NoButton)
        # Eski parselden devam parsellerine yönlü bağlantı çizgileri.
        if self.hareket_oklari.isChecked():
            for r, bitis in hedefler:
                baslangic = merkezler.get(r.get("_hareket_koku"))
                if baslangic is None:
                    continue
                dx, dy = bitis.x() - baslangic.x(), bitis.y() - baslangic.y()
                aci = math.atan2(dy, dx)
                uzunluk = max(7.0, min(16.0, math.hypot(dx, dy) * 0.12))
                self.sahne.addLine(baslangic.x(), baslangic.y(), bitis.x(), bitis.y(),
                                   QPen(QColor("#7046A8"), 2, Qt.PenStyle.DashLine)).setZValue(-2)
                uc = QPolygonF([bitis,
                    QPointF(bitis.x()-uzunluk*math.cos(aci-0.55), bitis.y()-uzunluk*math.sin(aci-0.55)),
                    QPointF(bitis.x()-uzunluk*math.cos(aci+0.55), bitis.y()-uzunluk*math.sin(aci+0.55))])
                ok = self.sahne.addPolygon(uc, QPen(QColor("#7046A8"), 1), QBrush(QColor("#7046A8")))
                ok.setZValue(-1)
        if self.osm_altlik.isChecked():
            self._osm_altlik_yukle()
        self._harita_isaretleri_ekle(olcek, orta_lat)
        # Harita başlığı ve lejantı: PNG/PDF çıktısında da görünür.
        katman = self.katman_listesi.currentItem().text() if self.katman_listesi.currentItem() else "Tüm katmanlar"
        baslik = self.sahne.addText(f"PARSEL HARİTASI  •  {katman}")
        baslik.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        baslik.setDefaultTextColor(QColor("#203344"))
        baslik.setPos(35, 35)
        baslik.setZValue(25)
        altbaslik = self.sahne.addText(f"{datetime.now().strftime('%d.%m.%Y %H:%M')}  •  {len(self.gosterilen)} çizilebilir parsel")
        altbaslik.setFont(QFont("Segoe UI", 8))
        altbaslik.setDefaultTextColor(QColor("#526575"))
        altbaslik.setPos(35, 58)
        altbaslik.setZValue(25)
        lejant_x, lejant_y = 940.0, 735.0
        lejant_bg = self.sahne.addRect(lejant_x - 12, lejant_y - 12, 225, 110,
                                       QPen(QColor("#AAB7C2"), 1), QBrush(QColor(255, 255, 255, 225)))
        lejant_bg.setZValue(24)
        lejant_baslik = self.sahne.addText("LEJANT")
        lejant_baslik.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        lejant_baslik.setDefaultTextColor(QColor("#203344"))
        lejant_baslik.setPos(lejant_x, lejant_y - 8)
        lejant_baslik.setZValue(25)
        lejant = [
            ("#DDF3E3", "Aktif parsel"),
            ("#FCE6D5", "Pasif parsel"),
            ("#E7E0F7", "Hareket zinciri"),
            ("#E8EDF3", "Bekleyen / belirsiz"),
        ]
        if hasattr(self, "fen_yogunluk") and self.fen_yogunluk.isChecked():
            lejant.append(("#F59E0B", "Fen işi yoğunluğu (sayı)"))
        for sira, (renk, aciklama) in enumerate(lejant):
            yy = lejant_y + 12 + sira * 16
            kutu = self.sahne.addRect(lejant_x, yy, 11, 10, QPen(QColor("#687987"), 0.7), QBrush(QColor(renk)))
            kutu.setZValue(25)
            yazi = self.sahne.addText(aciklama)
            yazi.setFont(QFont("Segoe UI", 7))
            yazi.setDefaultTextColor(QColor("#263746"))
            yazi.setPos(lejant_x + 18, yy - 4)
            yazi.setZValue(25)
        self.sahne.setSceneRect(self.sahne.itemsBoundingRect().adjusted(-35, -35, 35, 35))
        self.harita_sigdir()
        self.sayac.setText(f"• {len(self.gosterilen)} çizilebilir parsel • Fare tekerleğiyle yakınlaşın")

    def _osm_altlik_yukle(self):
        if not self._harita_projeksiyonu or (self._osm_thread is not None and self._osm_thread.isRunning()):
            return
        minx, maxx, miny, maxy, _lon0, _lat0, _lon_m, _lat_m, _olcek = self._harita_projeksiyonu
        minx, maxx = max(-180.0, minx), min(180.0, maxx)
        miny, maxy = max(-85.0, miny), min(85.0, maxy)
        if maxx <= minx or maxy <= miny:
            return
        def tx(lon, z): return (lon + 180.0) / 360.0 * (2 ** z)
        def ty(lat, z):
            lat = max(-85.05112878, min(85.05112878, lat))
            return (1.0 - math.asinh(math.tan(math.radians(lat))) / math.pi) / 2.0 * (2 ** z)
        zoom = 16
        while zoom > 10:
            x0, x1 = int(math.floor(tx(minx, zoom))), int(math.floor(tx(maxx, zoom)))
            y0, y1 = int(math.floor(ty(maxy, zoom))), int(math.floor(ty(miny, zoom)))
            if (x1-x0+1) * (y1-y0+1) <= 64: break
            zoom -= 1
        karolar = [(zoom, x, y) for x in range(x0, x1+1) for y in range(y0, y1+1) if 0 <= y < 2 ** zoom]
        if not karolar: return
        self._osm_nesil += 1
        self.osm_bilgi = self.sahne.addText("OpenStreetMap yol altlığı yükleniyor…")
        self.osm_bilgi.setDefaultTextColor(QColor("#334B5E"))
        self.osm_bilgi.setPos(35, 90)
        self.osm_bilgi.setZValue(30)
        saglayici = self.altlik_turu.currentData() or "osm"
        self._osm_thread = OSMKaroYukleyici(karolar, self.osm_onbellek, self._osm_nesil, saglayici, self)
        self._osm_thread.tamamlandi.connect(self._osm_karo_sonuc)
        self._osm_thread.finished.connect(self._osm_indirme_bitti)
        self._osm_thread.start()

    def _osm_indirme_bitti(self):
        # İndirme sürerken katman değiştiyse güncel görünümün karolarını yükle.
        if self.osm_altlik.isChecked() and self._harita_projeksiyonu:
            QTimer.singleShot(150, self._osm_altlik_yukle)

    def _osm_karo_sonuc(self, sonuc, nesil):
        if nesil != self._osm_nesil or not self.osm_altlik.isChecked(): return
        self.osm_onbellek.update(sonuc)
        if hasattr(self, "osm_bilgi") and self.osm_bilgi.scene() is self.sahne:
            self.sahne.removeItem(self.osm_bilgi)
        if not self._harita_projeksiyonu: return
        saglayici = self.altlik_turu.currentData() or "osm"
        zoom = next((k[1] for k in sonuc), next((k[1] for k in self.osm_onbellek if k[0] == saglayici), None))
        if zoom is None:
            aviso = self.sahne.addText("Yol altlığı yüklenemedi. İnternet bağlantısını kontrol edin.")
            aviso.setDefaultTextColor(QColor("#A33A32")); aviso.setPos(35, 90); aviso.setZValue(30)
            return
        minx, maxx, miny, maxy, lon0, lat0, lon_m, lat_m, olcek = self._harita_projeksiyonu
        def lon(x): return x / (2 ** zoom) * 360.0 - 180.0
        def lat(y):
            n = math.pi - 2.0 * math.pi * y / (2 ** zoom)
            return math.degrees(math.atan(math.sinh(n)))
        def scene_x(lon_deg): return (lon_deg - lon0) * lon_m * olcek
        def scene_y(lat_deg): return (lat0 - lat_deg) * lat_m * olcek
        for (kaynak, z, x, y), veri in sonuc.items():
            if kaynak != saglayici or z != zoom: continue
            img = QImage()
            if not img.loadFromData(veri): continue
            sol, sag = scene_x(lon(x)), scene_x(lon(x+1))
            ust, alt = scene_y(lat(y)), scene_y(lat(y+1))
            pix = QPixmap.fromImage(img).scaled(max(1, int(abs(sag-sol))), max(1, int(abs(alt-ust))), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
            item = self.sahne.addPixmap(pix); item.setPos(min(sol,sag), min(ust,alt)); item.setZValue(-100)
        for item in getattr(self, "sekil_kayitlari", []): item.setZValue(1)
        atif_metni = "Imagery © Esri and its licensors" if saglayici == "uydu" else "© OpenStreetMap contributors"
        atif = self.sahne.addText(atif_metni)
        atif.setFont(QFont("Segoe UI", 7)); atif.setDefaultTextColor(QColor("#334B5E"))
        atif.setPos(900, 835); atif.setZValue(30)
        self.sahne.setSceneRect(self.sahne.itemsBoundingRect().adjusted(-35,-35,35,35))

    def _harita_isaretleri_ekle(self, olcek, orta_lat):
        """Yaklaşık metre ölçeği ve kuzey oku; çizimle birlikte dışa aktarılır."""
        metre_basina = olcek  # projeksiyon artık sahne birimini doğrudan metre üzerinden hesaplar
        hedef_metre = 140.0 / max(metre_basina, 1e-12)
        taban = 10 ** math.floor(math.log10(max(hedef_metre, 1)))
        katsayi = hedef_metre / taban
        guzel = 1 if katsayi < 1.5 else 2 if katsayi < 3.5 else 5 if katsayi < 7.5 else 10
        metre = guzel * taban
        uzunluk = metre * metre_basina
        x0, y0 = 35.0, 815.0
        kalin = QPen(QColor("#263746"), 3)
        self.sahne.addLine(x0, y0, x0 + uzunluk, y0, kalin).setZValue(20)
        self.sahne.addLine(x0, y0 - 7, x0, y0 + 7, kalin).setZValue(20)
        self.sahne.addLine(x0 + uzunluk, y0 - 7, x0 + uzunluk, y0 + 7, kalin).setZValue(20)
        etiket = self.sahne.addText(f"{metre:g} m")
        etiket.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        etiket.setDefaultTextColor(QColor("#263746"))
        etiket.setPos(x0, y0 - 27)
        etiket.setZValue(20)
        # Kuzey oku: haritanın üst sağ köşesinde sabit boyutlu işaret.
        nx, ny = 1150.0, 58.0
        self.sahne.addLine(nx, ny + 28, nx, ny - 12, QPen(QColor("#263746"), 2.5)).setZValue(20)
        uc = QPolygonF([QPointF(nx, ny - 22), QPointF(nx - 8, ny - 7), QPointF(nx + 8, ny - 7)])
        ok = self.sahne.addPolygon(uc, QPen(QColor("#263746"), 1), QBrush(QColor("#263746")))
        ok.setZValue(20)
        kuzey = self.sahne.addText("K")
        kuzey.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
        kuzey.setDefaultTextColor(QColor("#263746"))
        kuzey.setPos(nx - 5, ny + 28)
        kuzey.setZValue(20)

    def _disari_aktarim_bilgisi(self):
        secim = self.katman_listesi.currentItem().text() if self.katman_listesi.currentItem() else "Tüm katmanlar"
        return f"{secim} | {len(self.gosterilen)} parsel | {datetime.now().strftime('%d.%m.%Y %H:%M')}"

    def png_disa_aktar(self):
        if not self.gosterilen:
            QMessageBox.information(self, "Dışa aktarma", "Dışa aktarılacak çizilebilir parsel bulunamadı.")
            return
        yol, _ = QFileDialog.getSaveFileName(self, "Haritayı PNG olarak kaydet", "parsel_haritasi.png", "PNG Görseli (*.png)")
        if not yol:
            return
        if not yol.lower().endswith(".png"):
            yol += ".png"
        alan = self.sahne.itemsBoundingRect().adjusted(-25, -25, 25, 25)
        oran = min(2400 / max(alan.width(), 1), 1800 / max(alan.height(), 1))
        resim = QImage(max(1, int(alan.width() * oran)), max(1, int(alan.height() * oran)), QImage.Format.Format_ARGB32)
        resim.fill(QColor("#F5F7FA"))
        painter = QPainter(resim)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self.sahne.render(painter, QRectF(0, 0, resim.width(), resim.height()), alan)
        painter.end()
        if not resim.save(yol, "PNG"):
            QMessageBox.warning(self, "Dışa aktarma", "PNG dosyası kaydedilemedi.")
            return
        QMessageBox.information(self, "Dışa aktarma", f"Harita PNG olarak kaydedildi.\n{yol}")

    def pdf_disa_aktar(self):
        if not self.gosterilen:
            QMessageBox.information(self, "Dışa aktarma", "Dışa aktarılacak çizilebilir parsel bulunamadı.")
            return
        yol, _ = QFileDialog.getSaveFileName(self, "Haritayı PDF olarak kaydet", "parsel_haritasi.pdf", "PDF Belgesi (*.pdf)")
        if not yol:
            return
        if not yol.lower().endswith(".pdf"):
            yol += ".pdf"
        pdf = QPdfWriter(yol)
        pdf.setResolution(180)
        pdf.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        pdf.setPageOrientation(QPageLayout.Orientation.Landscape)
        painter = QPainter(pdf)
        if not painter.isActive():
            QMessageBox.warning(self, "Dışa aktarma", "PDF dosyası oluşturulamadı.")
            return
        alan = self.sahne.itemsBoundingRect().adjusted(-25, -25, 25, 25)
        hedef = QRectF(pdf.pageLayout().paintRectPixels(pdf.resolution()))
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self.sahne.render(painter, hedef, alan, Qt.AspectRatioMode.KeepAspectRatio)
        painter.end()
        QMessageBox.information(self, "Dışa aktarma", f"Harita PDF olarak kaydedildi.\n{yol}")

    def harita_sigdir(self):
        if self.sahne.items():
            self.harita.resetTransform()
            self.harita.fitInView(self.sahne.itemsBoundingRect().adjusted(-20, -20, 20, 20),
                                  Qt.AspectRatioMode.KeepAspectRatio)
            self.harita.etiketleri_guncelle()

    def _komsulari_vurgula(self):
        """Çoklu seçilen parselleri belirgin mavi, tekli seçim komşularını sarı gösterir."""
        if not hasattr(self, "sekil_kayitlari"):
            return
        secililer = {id(x) for x in self.sahne.selectedItems() if isinstance(x, KayitliParselSekli)}
        secili = self.secili_sekil
        hedef = secili.sceneBoundingRect() if secili else None
        if hedef and self.komsu_vurgula.isChecked():
            tx = max(hedef.width() * 0.08, 0.0001)
            ty = max(hedef.height() * 0.08, 0.0001)
            yakin_alan = hedef.adjusted(-tx, -ty, tx, ty)
        else:
            yakin_alan = None
        for sekil in self.sekil_kayitlari:
            r = sekil.kayit
            st = str(r.get("status") or "Bekliyor")
            zemin, kenar = self.DURUM_RENK.get(st, self.DURUM_RENK["Bekliyor"])
            if r.get("_hareket_parseli"):
                zemin, kenar = "#E7E0F7", "#7555A5"
            anahtar = self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))
            if anahtar in self._fen_etki_anahtarlar:
                zemin, kenar = "#C9E8FF", "#087E9B"
            if id(sekil) in secililer:
                zemin, kenar = "#B9D9FF", "#075DB5"
            elif yakin_alan and katla(str(r.get("mahalle") or "")) == katla(str(secili.kayit.get("mahalle") or "")) and yakin_alan.intersects(sekil.sceneBoundingRect()):
                zemin, kenar = "#FFF0A8", "#C28A00"
            sekil.setBrush(QBrush(QColor(zemin)))
            sekil.setPen(QPen(QColor(kenar), 2.8 if id(sekil) in secililer else 1))

    def parsel_secildi(self, r, oge=None):
        """Seçilen parsel için biçimlendirilmiş bilgi kartı ve ilişkili Fen kayıtlarını göster."""
        self.secili_kayit, self.secili_sekil = r, oge
        self._komsulari_vurgula()

        mahalle = html.escape(str(r.get("mahalle") or "Mahalle bilgisi yok"))
        ada = html.escape(str(r.get("ada") or "-"))
        parsel = html.escape(str(r.get("parsel") or "-"))
        durum = str(r.get("status") or "Bilinmiyor")
        renkler = {
            "Aktif": ("#DDF3E3", "#176B3A"),
            "Pasif": ("#FCE6D5", "#A94F13"),
            "Bekliyor": ("#E8EDF3", "#46596B"),
            "Belirsiz": ("#E8EDF3", "#46596B"),
            "Hata": ("#F8DEDE", "#A52D2D"),
        }
        arka, yazi = renkler.get(durum, ("#E8EDF3", "#46596B"))
        self.detay_baslik.setText(f"{mahalle} — {ada} ada {parsel} parsel")
        alan = r.get("alan")
        try:
            alan_metin = f"{float(alan):,.2f} m²".replace(",", "X").replace(".", ",").replace("X", ".") if alan not in (None, "") else "Belirtilmemiş"
        except (TypeError, ValueError):
            alan_metin = html.escape(str(alan))
        nitelik = html.escape(str(r.get("nitelik") or "Belirtilmemiş"))
        son_kontrol = html.escape(str(r.get("updated") or "Belirtilmemiş"))
        islem_turu = html.escape(str(r.get("islem_turu") or "Belirtilmemiş"))
        islem_tarihi = html.escape(str(r.get("islem_tarihi") or ""))
        il_ilce = html.escape(f"{r.get('il') or '-'} / {r.get('ilce') or '-'}")
        yeni = html.escape(str(r.get("yeni_parseller") or "Belirtilmemiş").replace("; ", ", "))
        hareket = " · Hareket zinciri parseli" if r.get("_hareket_parseli") else ""
        kart = [
            "<div style='font-family:Segoe UI,Arial;color:#263746;'>",
            f"<div style='margin:4px 0 10px;padding:7px 10px;border-radius:7px;background:{arka};color:{yazi};font-weight:700;'>{html.escape(durum)}{hareket}</div>",
            "<table width='100%' cellspacing='0' cellpadding='4' style='border-collapse:collapse;'>",
            f"<tr><td style='color:#718096;'>Parsel alanı</td><td align='right'><b>{alan_metin}</b></td></tr>",
            f"<tr><td style='color:#718096;'>Nitelik</td><td align='right'><b>{nitelik}</b></td></tr>",
            f"<tr><td style='color:#718096;'>İl / İlçe</td><td align='right'>{il_ilce}</td></tr>",
            f"<tr><td style='color:#718096;'>Son kontrol</td><td align='right'>{son_kontrol}</td></tr>",
            f"<tr><td style='color:#718096;'>İşlem türü</td><td align='right'>{islem_turu}</td></tr>",
            f"<tr><td style='color:#718096;'>İşlem tarihi</td><td align='right'>{islem_tarihi or 'Belirtilmemiş'}</td></tr>",
            f"<tr><td style='color:#718096;'>Yeni parseller</td><td align='right'>{yeni}</td></tr>",
            "</table>",
        ]
        isler = self._fen_islerini_bul(r)
        kart.append("<hr><div style='font-size:10pt;font-weight:700;margin:8px 0 5px;'>İLİŞKİLİ FEN KLASÖRÜ KAYITLARI</div>")
        if isler:
            for islem in isler[:10]:
                kimlik = f"Fen #{islem.get('work_id')}" if islem.get("work_id") else f"Kayıt #{islem.get('id') or '-'}"
                tur = html.escape(str(islem.get("tur") or "İşlem türü yok"))
                tarih = html.escape(str(islem.get("tarih") or "Tarih yok"))
                aciklama = html.escape(str(islem.get("aciklama") or islem.get("islem") or ""))
                eski = ", ".join(f"{a}/{p}" for a, p in (islem.get("eski") or [])) or "–"
                yeni_is = ", ".join(f"{a}/{p}" for a, p in (islem.get("yeni") or [])) or "–"
                ara = ", ".join(f"{a}/{p}" for a, p in (islem.get("ara") or []))
                kart.append(
                    "<div style='margin:5px 0;padding:7px;border:1px solid #D5DEE7;border-radius:6px;'>"
                    f"<b>{html.escape(kimlik)} · {tur}</b><br>"
                    f"<span style='color:#64748B;'>{tarih}</span><br>"
                    f"<b>Eski:</b> {html.escape(eski)}<br>"
                    f"<b>Yeni:</b> {html.escape(yeni_is)}"
                    + (f"<br><b>Ara:</b> {html.escape(ara)}" if ara else "")
                    + (f"<br><span style='color:#64748B;'>{aciklama}</span>" if aciklama else "")
                    + "</div>"
                )
            if len(isler) > 10:
                kart.append(f"<div style='color:#64748B;'>+ {len(isler)-10} ilişkili kayıt daha</div>")
        else:
            kart.append("<div style='color:#718096;'>Bu parsel için eşleşen Fen klasörü kaydı bulunamadı.</div>")
        kart.append("</div>")
        self.detay.setTextFormat(Qt.TextFormat.RichText)
        self.detay.setText("".join(kart))
        # Fen kayıtları için ayrı eylem düğmeleri; harita penceresinin sahibi FenSekmesi'ne döner.
        while self.fen_butonlar.count():
            item = self.fen_butonlar.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
        callback = getattr(self.parent(), "harita_fen_kaydini_ac", None)
        if callable(callback):
            gorulen = set()
            for islem in isler:
                kimlik = islem.get("work_id") or islem.get("id")
                if kimlik in (None, "") or kimlik in gorulen:
                    continue
                gorulen.add(kimlik)
                etiket = f"Fen işini aç  ·  #{islem.get('work_id') or islem.get('id')}"
                etki = QPushButton(f"Haritada etki alanını göster  ·  #{islem.get('work_id') or islem.get('id')}")
                etki.setToolTip("Bu Fen işinde yer alan eski, ara ve yeni parselleri haritada birlikte vurgular.")
                etki.clicked.connect(lambda _=False, kayit=islem: self.fen_etki_alani_goster(kayit))
                self.fen_butonlar.addWidget(etki)
                dugme = QPushButton(etiket)
                dugme.setToolTip("Fen Klasörü'nde ilgili işi bulur ve seçer.")
                dugme.clicked.connect(lambda _=False, wid=islem.get("work_id"), fid=islem.get("id"),
                                       mah=islem.get("mahalle"): callback(wid, fid, mah))
                self.fen_butonlar.addWidget(dugme)
        elif isler:
            uyari = QLabel("Fen kaydını açmak için haritayı Fen Klasörü sekmesinden açın.")
            uyari.setWordWrap(True)
            self.fen_butonlar.addWidget(uyari)

    def fen_etki_alani_goster(self, islem):
        """Fen kaydındaki eski/ara/yeni parsellerin kayıtlı geometrilerini birlikte vurgular."""
        if not isinstance(islem, dict):
            return
        anahtarlar = set()
        for ada, parsel in (list(islem.get("eski") or []) +
                            list(islem.get("ara") or []) +
                            list(islem.get("yeni") or [])):
            anahtarlar.add(self._anahtar(islem.get("mahalle"), ada, parsel))
        if not anahtarlar:
            QMessageBox.information(self, "Fen işi etki alanı", "Bu Fen kaydında haritada eşleştirilebilecek eski/ara/yeni parsel listesi bulunamadı.")
            return
        self._fen_etki_anahtarlar = anahtarlar
        no = islem.get("work_id") or islem.get("id") or "-"
        self._fen_etki_baslik = f"Fen #{no}"
        self.filtrele()
        self._komsulari_vurgula()
        bulunan = sum(
            1 for item in self.gosterilen
            if self._anahtar(item["kayit"].get("mahalle"), item["kayit"].get("ada"), item["kayit"].get("parsel")) in anahtarlar
        )
        if bulunan:
            # Etki alanındaki bütün geometrileri aynı görünümde göstermek için yakınlaştır.
            hedefler = [x for x in self.sekil_kayitlari
                        if self._anahtar(x.kayit.get("mahalle"), x.kayit.get("ada"), x.kayit.get("parsel")) in anahtarlar]
            if hedefler:
                alan = hedefler[0].sceneBoundingRect()
                for oge in hedefler[1:]:
                    alan = alan.united(oge.sceneBoundingRect())
                alan = alan.adjusted(-max(alan.width() * 0.12, 12), -max(alan.height() * 0.12, 12),
                                     max(alan.width() * 0.12, 12), max(alan.height() * 0.12, 12))
                self.harita.fitInView(alan, Qt.AspectRatioMode.KeepAspectRatio)
                self.harita.etiketleri_guncelle()
        QMessageBox.information(
            self, "Fen işi etki alanı",
            f"{self._fen_etki_baslik} için {len(anahtarlar)} parsel listelendi. "
            f"Haritada geometrisi bulunan {bulunan} parsel vurgulandı."
        )

    def fen_etki_vurgusunu_temizle(self):
        self._fen_etki_anahtarlar = set()
        self._fen_etki_baslik = ""
        self.filtrele()

    def parsel_hareket_zaman_cizelgesi(self):
        """Seçili parselden başlayarak bağlı Fen hareketlerini tarih sırasıyla izler."""
        r = self.secili_kayit
        if not r:
            QMessageBox.information(self, "Parsel hareket zinciri", "Önce haritadan bir parsel seçin.")
            return
        baslangic = self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))
        bagli = {baslangic}
        secilen_isler = {}
        degisti = True
        while degisti:
            degisti = False
            for islem in self.fen_kayitlari:
                kayit_anahtarlari = {
                    self._anahtar(islem.get("mahalle"), ada, parsel)
                    for ada, parsel in (list(islem.get("eski") or []) +
                                        list(islem.get("ara") or []) +
                                        list(islem.get("yeni") or []))
                }
                if not (bagli & kayit_anahtarlari):
                    continue
                kimlik = islem.get("id") or islem.get("work_id") or id(islem)
                if kimlik not in secilen_isler:
                    secilen_isler[kimlik] = islem
                yeni_bagli = kayit_anahtarlari - bagli
                if yeni_bagli:
                    bagli.update(yeni_bagli)
                    degisti = True
        if not secilen_isler:
            QMessageBox.information(
                self, "Parsel hareket zinciri",
                "Bu parseli eski, ara veya yeni parsel olarak içeren kayıtlı bir Fen hareketi bulunamadı."
            )
            return

        def tarih_sirala(islem):
            metin = str(islem.get("tarih") or "").strip()
            if not metin:
                return (1, datetime.max)
            try:
                return (0, datetime.fromisoformat(metin.replace("Z", "+00:00")).replace(tzinfo=None))
            except (TypeError, ValueError):
                pass
            for bicim in ("%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
                try:
                    return (0, datetime.strptime(metin, bicim))
                except (TypeError, ValueError):
                    continue
            return (1, datetime.max)

        sirali = sorted(secilen_isler.values(), key=tarih_sirala)
        satirlar = []
        for sira, islem in enumerate(sirali, 1):
            def parsel_listesi(anahtar):
                return ", ".join(f"{a}/{p}" for a, p in (islem.get(anahtar) or [])) or "—"
            kimlik = islem.get("work_id") or islem.get("id") or "-"
            satirlar.append(
                f"<tr><td>{sira}</td>"
                f"<td>{html.escape(str(islem.get('tarih') or 'Tarih belirtilmemiş'))}</td>"
                f"<td>#{html.escape(str(kimlik))}</td>"
                f"<td>{html.escape(str(islem.get('tur') or 'İşlem türü yok'))}</td>"
                f"<td>{html.escape(parsel_listesi('eski'))}</td>"
                f"<td>{html.escape(parsel_listesi('ara'))}</td>"
                f"<td>{html.escape(parsel_listesi('yeni'))}</td></tr>"
            )
        baslik = f"{r.get('mahalle') or '-'} · {r.get('ada') or '-'}/{r.get('parsel') or '-'}"
        metin = (
            "<h3>Parsel Hareket Zinciri · Kronolojik Sıralama</h3>"
            f"<b>Başlangıç parseli:</b> {html.escape(baslik)}<br>"
            f"<b>Bağlantılı parsel sayısı:</b> {len(bagli)} · "
            f"<b>Hareket kaydı:</b> {len(sirali)}"
            "<table width='100%' cellspacing='3'><tr><th>#</th><th>Tarih</th><th>Fen no</th>"
            "<th>İşlem</th><th>Eski parseller</th><th>Ara parseller</th><th>Yeni parseller</th></tr>"
            + "".join(satirlar) + "</table>"
            "<hr><span style='color:#64748B'>Sıralama, Fen kayıtlarında girilmiş işlem tarihlerine dayanır. "
            "Tarihi bulunmayan veya okunamayan kayıtlar listenin sonunda gösterilir; bağlantı, aynı mahalledeki "
            "eski/ara/yeni parsel numaraları üzerinden kurulur.</span>"
        )
        kutu = QMessageBox(self)
        kutu.setWindowTitle("Parsel hareket zinciri")
        kutu.setIcon(QMessageBox.Icon.Information)
        kutu.setTextFormat(Qt.TextFormat.RichText)
        kutu.setText(metin)
        kutu.setStandardButtons(QMessageBox.StandardButton.Ok)
        kutu.setMinimumWidth(1100)
        kutu.exec()

    def _fen_islerini_bul(self, r):
        hedef = self._anahtar(r.get("mahalle"), r.get("ada"), r.get("parsel"))
        sonuc, gorulen = [], set()
        for islem in self.fen_kayitlari:
            kimlik = islem.get("id") or islem.get("work_id")
            if kimlik in gorulen:
                continue
            anahtarlar = {
                self._anahtar(islem.get("mahalle"), a, p)
                for a, p in list(islem.get("eski") or []) + list(islem.get("yeni") or []) + list(islem.get("ara") or [])
            }
            if hedef in anahtarlar:
                sonuc.append(islem)
                gorulen.add(kimlik)
        return sonuc

    def parsel_yakinlas(self, r=None, oge=None):
        if oge is None and r is not None:
            oge = self.secili_sekil
        if oge is None:
            return
        rect = oge.sceneBoundingRect()
        if rect.isNull():
            return
        dx = max(rect.width() * 0.35, 0.0001)
        dy = max(rect.height() * 0.35, 0.0001)
        hedef = rect.adjusted(-dx, -dy, dx, dy)
        self.harita.resetTransform()
        self.harita.fitInView(hedef, Qt.AspectRatioMode.KeepAspectRatio)
        self.harita.yakinlastir(1.35)
        self.harita.centerOn(rect.center())
        self.harita.etiketleri_guncelle()
        self.parsel_secildi(r or oge.kayit, oge)




class ParselDurumSatirDelegate(QStyledItemDelegate):
    """Parsel hareket tablosunda zemin rengini Qt stilinden bağımsız çizer."""
    def paint(self, painter, option, index):
        renk = index.data(Qt.ItemDataRole.UserRole)
        if not renk:
            super().paint(painter, option, index)
            return
        painter.save()
        rect = option.rect
        painter.fillRect(rect, QColor(str(renk)))
        secili = bool(option.state & QStyle.StateFlag.State_Selected)
        if secili:
            painter.setPen(QPen(QColor("#2878C8"), 2))
            painter.drawRect(rect.adjusted(1, 1, -2, -2))
        yazi = index.data(Qt.ItemDataRole.DisplayRole) or ""
        on_plan = index.data(Qt.ItemDataRole.ForegroundRole)
        painter.setPen(on_plan.color() if isinstance(on_plan, QBrush) else QColor("#203020"))
        painter.setFont(option.font)
        hizalama = index.data(Qt.ItemDataRole.TextAlignmentRole)
        hizalama = Qt.AlignmentFlag(hizalama) if hizalama is not None else Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        painter.drawText(rect.adjusted(7, 4, -7, -4), hizalama | Qt.TextFlag.TextWordWrap, str(yazi))
        painter.restore()


class GrafikAlani(QWidget):
    def __init__(self, detay):
        super().__init__()
        self.d = detay
        self.setMinimumSize(700, 480)

    def paintEvent(self, _olay):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor(self.d.pal["cv_bg"]))
        self.d.grafik_ciz(p, max(self.width(), 700))
        p.end()


class Detay(QDialog):
    """Parsel Sorgu'daki 'hareket listesi' penceresi gibi: Özet / Tablo / Grafik / Ham veri."""

    def __init__(self, master, row, ilgili=None):
        super().__init__(master if isinstance(master, QWidget) else None)
        self.row = row
        self.pal = getattr(master, "pal", PALET_ACIK)
        self.ilgili = list(ilgili or [])  # aynı iş kaydında yazılı diğer parseller (sorgulanmamış)
        self.tahmin = self.birlesen_tahmin()
        parsel_baslik = (f"{row['ada']} ada {row['parsel']} parsel" if str(row.get("ada") or "").strip() not in ("", "0")
                         else f"{row['parsel']} parsel")
        mahalle_adi = str(row.get("mahalle") or row.get("tkgm_mahalle") or "").strip()
        pencere_baslik = f"{mahalle_adi} Mahallesi - {parsel_baslik} hareket listesi" if mahalle_adi else f"{parsel_baslik} hareket listesi"
        self.setWindowTitle(pencere_baslik)
        self.resize(900, 560)
        self.setObjectName("v3ParselHareketDetay")
        ana = QVBoxLayout(self)
        ana.setContentsMargins(12, 12, 12, 12)
        ana.setSpacing(10)
        baslik = QLabel(pencere_baslik)
        baslik.setObjectName("v3DetayBaslik")
        baslik.setStyleSheet(f"background:{self.pal['ust_bant']};color:white;font:15pt 'Segoe UI';padding:12px 16px;")
        ana.addWidget(baslik)
        self.nb = QTabWidget()
        self.nb.setObjectName("v3DetaySekmeler")
        ana.addWidget(self.nb, 1)
        self.ozet_tab, self.tablo_tab, self.grafik_tab, self.ham_tab = (QWidget() for _ in range(4))
        self.harita_tab = QWidget()
        for f, ad in ((self.ozet_tab, "Özet"), (self.harita_tab, "Parsel Haritası"),
                      (self.tablo_tab, "Parsel Hareketleri"),
                      (self.grafik_tab, "Grafik"), (self.ham_tab, "Ham veri")):
            self.nb.addTab(f, ad)
        self.satirlar = []
        self.devamlar = []
        try:
            self.satirlar = json.loads(row.get("hareketler") or "[]")
        except (TypeError, ValueError):
            pass
        try:
            self.devamlar = json.loads(row.get("devam_parseller") or "[]")
        except (TypeError, ValueError):
            pass
        self._ozet()
        self._harita()
        self._tablo()
        self._grafik()
        self._ham()

    def birlesen_tahmin(self):
        """Pasif parsel TEVHİT ile yeni parsele dönüştüyse, iş kaydında yazılı diğer parseller de aynı tevhide katılmış sayılır
        (örn. iş '727/2-3', sorgulanan 727/2 -> 727/13: 727/3 de 727/13'e birleşmiştir). Sorgulanmayan parseller '*' ile işaretlenir."""
        r = self.row
        yeni = [x.strip() for x in (r.get("yeni_parseller") or "").split(";") if x.strip()]
        kok = parsel_kimligi(r.get("ada"), r.get("parsel"))
        if r.get("status") == "Pasif" and yeni and "tevhit" in katla(r.get("islem_turu")):
            return [n for n in self.ilgili if n != kok]
        return []

    def _ozet(self):
        r = self.row
        durum = r.get("status") or "Bekliyor"
        renk, yazi = self.pal["mesaj"].get(durum, self.pal["mesaj"]["Bekliyor"])
        if durum == "Pasif":
            metin = r.get("pasif_mesaj") or "Bu taşınmaz pasife alınmıştır."
        elif durum == "Aktif":
            metin = "Bu parsel AKTİF görünüyor."
        elif durum == "Belirsiz":
            metin = "Aktif/pasif durumu belirlenemedi.\n" + (r.get("detail") or "")
        else:
            metin = r.get("detail") or durum
        ly = QVBoxLayout(self.ozet_tab)
        ly.setContentsMargins(18, 18, 18, 12)
        mesaj = QLabel(metin)
        mesaj.setWordWrap(True)
        mesaj.setAlignment(Qt.AlignmentFlag.AlignCenter)
        mesaj.setStyleSheet(f"background:{renk};color:{yazi};border:1px solid #888;padding:18px 16px;")
        ly.addWidget(mesaj)
        parsel_yeri = (f"{r['ada']} ada {r['parsel']} parsel" if str(r.get("ada") or "").strip() not in ("", "0")
                       else f"{r['parsel']} parsel")
        satirlar = [("Parsel", f"{r['mahalle']} / {parsel_yeri}"),
                    ("Alan (m²)", r.get("alan") or "-"), ("Nitelik", r.get("nitelik") or "-")]
        if durum == "Pasif":
            satirlar.insert(1, ("İşlem", f"{r.get('islem_turu') or '-'}  ({r.get('islem_tarihi') or '-'})"))
            if self.tahmin:
                yeni_s = ", ".join(x.strip() for x in (r.get("yeni_parseller") or "").split(";") if x.strip())
                satirlar.insert(2, ("Birleşen parseller (iş kaydına göre)", parsel_kimligi(r.get("ada"), r.get("parsel")) + ", " + ", ".join(self.tahmin) + f"  →  {yeni_s}"))
            son_aktif = self.son_aktif_parseller()
            satirlar.append((f"Zincir sonundaki aktif parseller ({len(son_aktif)} adet)",
                             ",  ".join(son_aktif) if son_aktif else "Belirlenemedi"))
        izgara = QGridLayout()
        izgara.setContentsMargins(6, 8, 6, 0)
        for i, (k, v) in enumerate(satirlar):
            ak = QLabel(k + ":")
            ak.setStyleSheet("font-weight:bold;")
            av = QLabel(v)
            av.setWordWrap(True)
            av.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            izgara.addWidget(ak, i, 0, Qt.AlignmentFlag.AlignTop)
            izgara.addWidget(av, i, 1)
        izgara.setColumnStretch(1, 1)
        izgara.setColumnMinimumWidth(0, 260)
        ly.addLayout(izgara)
        if durum == "Pasif":
            n = QLabel("Not: Pasif parselin alan/niteliği son kayıtlı bilgidir.")
            # Detay penceresinde 'master' yerel değişkeni yoktur; rengi pencerenin paletinden al.
            n.setStyleSheet(f"color:{self.pal.get('alt', '#777')};")
            ly.addWidget(n)
        ly.addStretch(1)

    def zaman_cizelgesi_kayitlari(self):
        """Zaman çizelgesi için aynı parsele ait farklı hareketleri de korur."""
        kayitlar, goruldu = [], set()

        def ekle(satir):
            if not isinstance(satir, dict):
                return
            no = str(satir.get("no") or "").strip()
            if not no:
                return
            durum = str(satir.get("durum") or "Belirsiz")
            aciklama = str(satir.get("aciklama") or "").strip()
            anahtar = (no, durum, aciklama)
            if anahtar not in goruldu:
                goruldu.add(anahtar)
                kayitlar.append(dict(satir))

        for satir in self.satirlar:
            ekle(satir)
        for parca in self.devamlar:
            try:
                alt_hareketler = json.loads(parca.get("hareketler") or "[]")
            except (TypeError, ValueError):
                alt_hareketler = []
            for satir in alt_hareketler:
                ekle(satir)
            no = parsel_kimligi(parca.get("ada"), parca.get("parsel"))
            ekle({"no": no, "durum": parca.get("durum") or "Belirsiz",
                  "aciklama": parca.get("pasif_mesaj") or "",
                  "islem_tarihi": parca.get("islem_tarihi") or "",
                  "islem_turu": parca.get("islem_turu") or ""})
        return kayitlar

    def tum_hareket_satirlari(self):
        """Kök ve ara parsellerin hareketlerini birleştirir; aynı parselde en güncel durumu tutar."""
        son = {}
        for satir in self.satirlar:
            no = str(satir.get("no") or "").strip()
            if no:
                son[no] = dict(satir)
        for parca in self.devamlar:
            try:
                alt_satirlar = json.loads(parca.get("hareketler") or "[]")
            except (TypeError, ValueError):
                alt_satirlar = []
            for satir in alt_satirlar:
                no = str(satir.get("no") or "").strip()
                if no:
                    son[no] = dict(satir)
            no = parsel_kimligi(parca.get("ada"), parca.get("parsel"))
            if no:
                onceki = son.get(no, {})
                # Alt parsel kaydındaki işlem tarihi/türü ve açıklamayı koru;
                # yalnızca güncel durum alanını kesin TKGM parsel yanıtından güncelle.
                birlesik = dict(onceki)
                birlesik.update({"no": no, "durum": parca.get("durum") or onceki.get("durum") or "Belirsiz"})
                for alan, kaynak in (("islem_tarihi", "islem_tarihi"),
                                     ("islem_turu", "islem_turu"),
                                     ("aciklama", "pasif_mesaj")):
                    if parca.get(kaynak) and not birlesik.get(alan):
                        birlesik[alan] = parca.get(kaynak)
                son[no] = birlesik
        return list(son.values())

    def son_aktif_parseller(self):
        """Ara aşamada aktif görünüp sonraki işlemde pasife düşenleri son listeden çıkarır."""
        durumlar = {}
        for satir in self.satirlar:
            no = str(satir.get("no") or "").strip()
            if no:
                durumlar[no] = satir.get("durum")
        for parca in self.devamlar:
            no = parsel_kimligi(parca.get("ada"), parca.get("parsel"))
            durumlar[no] = parca.get("durum")
        return sorted(no for no, durum in durumlar.items() if durum == "Aktif"
                      and no != parsel_kimligi(self.row.get("ada"), self.row.get("parsel")))

    def _tablo(self):
        """Kök parseli ve hareket zincirini tek, durum renkli tabloda birleştirir."""
        hareketler = self.tum_hareket_satirlari()
        by_no = {str(x.get("no") or "").strip(): dict(x) for x in hareketler if str(x.get("no") or "").strip()}
        kok = parsel_kimligi(self.row.get("ada"), self.row.get("parsel"))
        kok_kayit = dict(by_no.get(kok, {}))
        kok_kayit.update({
            "no": kok,
            "durum": self.row.get("status") or kok_kayit.get("durum") or "Belirsiz",
            "alan": self.row.get("alan") or "",
            "nitelik": self.row.get("nitelik") or "",
            "islem_turu": self.row.get("islem_turu") or kok_kayit.get("islem_turu") or "",
            "islem_tarihi": self.row.get("islem_tarihi") or kok_kayit.get("islem_tarihi") or "",
            "aciklama": self.row.get("pasif_mesaj") or kok_kayit.get("aciklama") or self.row.get("detail") or ""
        })
        kayitlar = [kok_kayit]
        for parca in self.devamlar:
            no = parsel_kimligi(parca.get("ada"), parca.get("parsel"))
            if not no:
                continue
            hareket = dict(by_no.get(no, {}))
            hareket.update({
                "no": no,
                "durum": parca.get("durum") or hareket.get("durum") or "Belirsiz",
                "alan": parca.get("alan") or "",
                "nitelik": parca.get("nitelik") or "",
                "islem_turu": parca.get("islem_turu") or hareket.get("islem_turu") or "",
                "islem_tarihi": parca.get("islem_tarihi") or hareket.get("islem_tarihi") or "",
                "aciklama": parca.get("pasif_mesaj") or hareket.get("aciklama") or ""
            })
            if no != kok:
                kayitlar.append(hareket)
        bilinen = {x["no"] for x in kayitlar}
        for no in self.tahmin:
            if no not in bilinen:
                kayitlar.append({"no": no, "durum": "Pasif*", "alan": "", "nitelik": "",
                                 "islem_turu": "Tevhit varsayımı", "islem_tarihi": "",
                                 "aciklama": "İş kaydında yazılı; TKGM'de ayrıca sorgulanmadı."})

        tablo = QTableWidget(len(kayitlar), 7, self.tablo_tab)
        tablo.setHorizontalHeaderLabels(["Ada / Parsel", "Durum", "Alan (m²)", "Nitelik",
                                         "İşlem Türü", "İşlem Tarihi", "Açıklama"])
        tablo.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tablo.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        tablo.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        tablo.setAlternatingRowColors(False)
        tablo.setWordWrap(True)
        tablo.setSortingEnabled(False)
        tablo.setShowGrid(False)
        tablo.setItemDelegate(ParselDurumSatirDelegate(tablo))
        tablo.setStyleSheet("QTableWidget { background: transparent; } QTableWidget::item { padding: 7px 6px; border: none; }")
        koyu = QColor(self.pal.get("cv_bg", "#FFFFFF")).lightness() < 115
        # Zaman çizelgesindeki belirgin kart renklerine yakın, tüm satıra uygulanan güçlü tonlar.
        renkler = {
            "Aktif": ("#174B32", "#E5FFF0") if koyu else ("#C9F0D5", "#174D2D"),
            "Pasif": ("#653719", "#FFF0DD") if koyu else ("#FFD8B8", "#71370F"),
            "Belirsiz": ("#3B4658", "#F0F4FA") if koyu else ("#DCE3ED", "#344256"),
            "Pasif*": ("#653719", "#FFF0DD") if koyu else ("#FFD8B8", "#71370F")
        }
        for i, kayit in enumerate(kayitlar):
            degerler = [
                str(kayit.get("no") or "-"),
                str(kayit.get("durum") or "Belirsiz"),
                str(kayit.get("alan") or "-"),
                str(kayit.get("nitelik") or "-"),
                str(kayit.get("islem_turu") or "-"),
                str(kayit.get("islem_tarihi") or "-"),
                str(kayit.get("aciklama") or "-")
            ]
            durum = degerler[1]
            durum_norm = katla(durum).strip().lower()
            if durum_norm.startswith("pasif"):
                renk_anahtari = "Pasif*" if durum_norm.endswith("*") else "Pasif"
            elif durum_norm.startswith("aktif"):
                renk_anahtari = "Aktif"
            else:
                renk_anahtari = "Belirsiz"
            arka, on = renkler.get(renk_anahtari, renkler["Belirsiz"])
            for j, deger in enumerate(degerler):
                oge = QTableWidgetItem(deger)
                # Renk bilgisini özel delegate'e de ver; böylece tema/QSS hücre zeminini ezemez.
                oge.setData(Qt.ItemDataRole.UserRole, arka)
                oge.setBackground(QBrush(QColor(arka)))
                oge.setForeground(QBrush(QColor(on)))
                if j in (0, 1, 2, 4, 5):
                    oge.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if j in (0, 1):
                    font = oge.font()
                    font.setBold(True)
                    if j == 1:
                        font.setPointSize(font.pointSize() + 1)
                    oge.setFont(font)
                tablo.setItem(i, j, oge)
            tablo.setRowHeight(i, 42)
        baslik = tablo.horizontalHeader()
        baslik.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        baslik.setSectionResizeMode(6, QHeaderView.ResizeMode.Stretch)
        tablo.verticalHeader().setVisible(False)
        ly = QVBoxLayout(self.tablo_tab)
        ly.setContentsMargins(8, 8, 8, 8)
        aciklama = QLabel("Aktif parseller yeşil, pasif parseller turuncu, belirsiz kayıtlar gri renkle gösterilir. Pasif* satırlar iş kaydından çıkarılmış tahmini bağlantılardır.")
        aciklama.setWordWrap(True)
        ly.addWidget(aciklama)
        ly.addWidget(tablo, 1)

    def _harita(self):
        ly = QVBoxLayout(self.harita_tab)
        ly.setContentsMargins(8, 8, 8, 8)
        bilgi = QLabel("Parsel sınırı, daha önce kaydedilmiş TKGM koordinatlarından çizilir. Harita için yeni servis isteği gönderilmez.")
        bilgi.setWordWrap(True)
        ly.addWidget(bilgi)
        ly.addWidget(ParselHaritaAlani(self.row, self.pal, self.devamlar), 1)

    def _zaman_cizelgesi(self):
        """Parsel hareketlerini tarih filtresi ve kronolojik kartlarla gösterir."""
        kayitlar = self.zaman_cizelgesi_kayitlari()
        if not kayitlar:
            kayitlar = [{"no": parsel_kimligi(self.row.get("ada"), self.row.get("parsel")),
                         "durum": self.row.get("status") or "Belirsiz",
                         "aciklama": self.row.get("pasif_mesaj") or self.row.get("detail") or "Kayıtlı hareket detayı bulunmuyor."}]

        def tarih_oku(kayit):
            for alan in ("islem_tarihi", "tarih", "date", "created_at", "updated",
                         "aciklama", "pasif_mesaj", "islem_turu"):
                deger = str(kayit.get(alan) or "").strip()
                if not deger:
                    continue
                adaylar = [deger]
                if alan in ("aciklama", "pasif_mesaj", "islem_turu"):
                    eslesme = re.search(r"(?<!\\d)(\\d{1,2}[./-]\\d{1,2}[./-]\\d{2,4})(?!\\d)", deger)
                    if eslesme:
                        adaylar.insert(0, eslesme.group(1))
                for aday in adaylar:
                    try:
                        return datetime.fromisoformat(aday.replace("Z", "+00:00"))
                    except (TypeError, ValueError):
                        for bicim in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y",
                                      "%d.%m.%Y %H:%M", "%d/%m/%Y %H:%M"):
                            try:
                                return datetime.strptime(aday, bicim)
                            except ValueError:
                                pass
            return None

        ly = QVBoxLayout(self.zaman_tab)
        filtre = QHBoxLayout()
        filtre.addWidget(QLabel("Başlangıç:"))
        baslangic = QLineEdit()
        baslangic.setPlaceholderText("GG/AA/YYYY")
        baslangic.setMaximumWidth(115)
        filtre.addWidget(baslangic)
        filtre.addWidget(QLabel("Bitiş:"))
        bitis = QLineEdit()
        bitis.setPlaceholderText("GG/AA/YYYY")
        bitis.setMaximumWidth(115)
        filtre.addWidget(bitis)
        uygula = QPushButton("Filtrele")
        temizle = QPushButton("Temizle")
        filtre.addWidget(uygula)
        filtre.addWidget(temizle)
        filtre.addStretch(1)
        ly.addLayout(filtre)
        bilgi = QLabel("Tarih aralığı boş bırakılırsa tüm hareketler gösterilir. Tarihi olmayan kayıtlar filtre açıkken gösterilmez.")
        bilgi.setWordWrap(True)
        ly.addWidget(bilgi)
        kaydirma = QScrollArea()
        kaydirma.setWidgetResizable(True)
        ly.addWidget(kaydirma, 1)

        def tarih_girdisi(metin):
            metin = metin.strip()
            if not metin:
                return None
            for bicim in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
                try:
                    return datetime.strptime(metin, bicim)
                except ValueError:
                    pass
            raise ValueError("Tarihleri GG/AA/YYYY biçiminde girin.")

        def ciz():
            try:
                ilk = tarih_girdisi(baslangic.text())
                son = tarih_girdisi(bitis.text())
                if ilk and son and ilk > son:
                    raise ValueError("Başlangıç tarihi bitiş tarihinden sonra olamaz.")
            except ValueError as hata:
                QMessageBox.warning(self, "Tarih filtresi", str(hata))
                return
            secilen = []
            for sira, kayit in enumerate(kayitlar):
                tarih = tarih_oku(kayit)
                if ilk or son:
                    if tarih is None:
                        continue
                    gun = tarih.replace(hour=0, minute=0, second=0, microsecond=0, tzinfo=None)
                    if ilk and gun < ilk:
                        continue
                    if son and gun > son:
                        continue
                secilen.append((sira, kayit, tarih))
            if any(x[2] is not None for x in secilen):
                secilen.sort(key=lambda x: (x[2] is None,
                                            x[2].replace(tzinfo=None) if x[2] else datetime.max,
                                            x[0]))
            govde = QWidget()
            govde_ly = QVBoxLayout(govde)
            govde_ly.setContentsMargins(18, 16, 18, 16)
            govde_ly.setSpacing(10)
            sayac = QLabel(f"Gösterilen hareket: {len(secilen)} / {len(kayitlar)}")
            sayac.setStyleSheet("font-weight:600;padding:4px;")
            govde_ly.addWidget(sayac)
            koyu_tema = QColor(self.pal["cv_bg"]).lightness() < 115
            for sira, kayit, tarih in secilen:
                durum = str(kayit.get("durum") or "Belirsiz")
                if durum == "Aktif":
                    arka, on = (("#203B2C", "#D9F5E2") if koyu_tema else ("#E5F4E8", "#245C35"))
                elif durum == "Pasif":
                    arka, on = (("#49301E", "#FFE5C9") if koyu_tema else ("#FCE9DC", "#85451F"))
                else:
                    arka, on = (("#303846", "#E3EAF3") if koyu_tema else ("#EEF1F5", "#3D4A59"))
                kart = QFrame()
                kart.setFrameShape(QFrame.Shape.StyledPanel)
                kart.setStyleSheet(f"QFrame {{ background:{arka}; border:1px solid #C8CED6; border-left:5px solid {on}; border-radius:7px; }}")
                kart_ly = QVBoxLayout(kart)
                kart_ly.setContentsMargins(12, 9, 12, 9)
                no = str(kayit.get("no") or kayit.get("parsel") or "Parsel bilgisi yok")
                bas = QLabel(f"{len([x for x in secilen if x[0] <= sira])}.  {no}   •   {durum}")
                bas.setStyleSheet(f"font-weight:700;color:{on};border:0;background:transparent;")
                kart_ly.addWidget(bas)
                tarih_metni = tarih.strftime("%d/%m/%Y %H:%M" if tarih and (tarih.hour or tarih.minute) else "%d/%m/%Y") if tarih else "Tarih bilgisi kayıtta yok"
                tarih_lbl = QLabel(tarih_metni)
                tarih_lbl.setStyleSheet(f"color:{on};border:0;background:transparent;font-size:9pt;")
                kart_ly.addWidget(tarih_lbl)
                tur = str(kayit.get("islem_turu") or "").strip()
                if not tur:
                    kaynak_metin = str(kayit.get("aciklama") or kayit.get("pasif_mesaj") or "")
                    _, tur = islem_ayikla_genis(kaynak_metin) if kaynak_metin else ("", "")
                if tur:
                    tur_lbl = QLabel(f"İŞLEM: {tur}")
                    tur_lbl.setStyleSheet(f"color:{on};background:transparent;border:1px solid {on};border-radius:9px;padding:3px 8px;font-weight:600;font-size:8pt;")
                    kart_ly.addWidget(tur_lbl, 0, Qt.AlignmentFlag.AlignLeft)
                aciklama = str(kayit.get("aciklama") or kayit.get("pasif_mesaj") or "Ek açıklama bulunmuyor.")
                aciklama_lbl = QLabel(aciklama)
                aciklama_lbl.setWordWrap(True)
                aciklama_lbl.setStyleSheet(f"color:{on};border:0;background:transparent;")
                kart_ly.addWidget(aciklama_lbl)
                govde_ly.addWidget(kart)
            if not secilen:
                govde_ly.addWidget(QLabel("Seçilen tarih aralığında hareket bulunamadı."))
            govde_ly.addStretch(1)
            eski = kaydirma.takeWidget()
            if eski is not None:
                eski.deleteLater()
            kaydirma.setWidget(govde)

        uygula.clicked.connect(ciz)
        temizle.clicked.connect(lambda: (baslangic.clear(), bitis.clear(), ciz()))
        ciz()

    def _grafik(self):
        ly = QVBoxLayout(self.grafik_tab)
        ly.setContentsMargins(0, 0, 0, 0)
        kaydirma = QScrollArea()
        kaydirma.setWidgetResizable(True)
        kaydirma.setWidget(GrafikAlani(self))
        ly.addWidget(kaydirma)

    def grafik_ciz(self, p, w):
        kok = parsel_kimligi(self.row.get("ada"), self.row.get("parsel"))
        cizgi = QColor(self.pal["cv_cizgi"])
        dugum_durum = {kok: self.row.get("status") or "Belirsiz"}
        kenarlar = []
        kok_yeniler = [x.strip() for x in (self.row.get("yeni_parseller") or "").split(";") if x.strip()]
        for yeni in kok_yeniler:
            kenarlar.append((kok, yeni))
            dugum_durum.setdefault(yeni, "Aktif")
        for no in self.tahmin:  # iş kaydında yazılı, sorgulanmamış parseller aynı yeni parsele birleşir
            dugum_durum[no] = "Pasif*"
            for yeni in kok_yeniler:
                kenarlar.append((no, yeni))
        for parca in self.devamlar:
            no = parsel_kimligi(parca.get("ada"), parca.get("parsel"))
            dugum_durum[no] = parca.get("durum") or "Belirsiz"
            for yeni in (parca.get("yeni_parseller") or "").split(";"):
                yeni = yeni.strip()
                if yeni:
                    kenarlar.append((no, yeni))
                    dugum_durum.setdefault(yeni, "Aktif")
        if not kenarlar:
            p.setPen(cizgi)
            p.setFont(QFont("Segoe UI", 10))
            p.drawText(QRectF(0, 88, w, 24), Qt.AlignmentFlag.AlignCenter, "Parsel hareket zinciri bulunamadı")
            return

        seviyeler = {kok: 0, **{n: 0 for n in self.tahmin}}
        for _ in range(20):
            degisti = False
            for kaynak, hedef in kenarlar:
                if kaynak in seviyeler and hedef not in seviyeler:
                    seviyeler[hedef] = seviyeler[kaynak] + 1
                    degisti = True
            if not degisti:
                break
        for no in dugum_durum:
            seviyeler.setdefault(no, 1)
        max_seviye = max(seviyeler.values()) if seviyeler else 1
        y_adim = max(85, min(125, 360 / max(max_seviye, 1)))
        konum = {}
        for seviye in range(max_seviye + 1):
            grup = [n for n, d in seviyeler.items() if d == seviye]
            for i, no in enumerate(grup):
                konum[no] = (w * (i + 1) / (len(grup) + 1), 55 + seviye * y_adim)
        kalem = QPen(cizgi)
        kalem.setWidth(2)
        for kaynak, hedef in kenarlar:
            if kaynak in konum and hedef in konum:
                x1, y1 = konum[kaynak]
                x2, y2 = konum[hedef]
                y1 += 18
                y2 -= 18
                p.setPen(kalem)
                p.drawLine(QPointF(x1, y1), QPointF(x2, y2))
                a = math.atan2(y2 - y1, x2 - x1)
                ok = QPolygonF([QPointF(x2, y2),
                                QPointF(x2 - 10 * math.cos(a - 0.4), y2 - 10 * math.sin(a - 0.4)),
                                QPointF(x2 - 10 * math.cos(a + 0.4), y2 - 10 * math.sin(a + 0.4))])
                p.setBrush(QBrush(cizgi))
                p.drawPolygon(ok)
        p.setFont(QFont("Segoe UI", 10))
        for no, (x, y) in konum.items():
            durum = dugum_durum.get(no, "Belirsiz")
            if durum == "Pasif":
                dolgu, yazi = self.pal["cv_pasif"]
            elif durum == "Pasif*":
                dolgu, yazi = self.pal["cv_tahmin"]
            elif durum == "Aktif":
                dolgu, yazi = self.pal["cv_aktif"]
            else:
                dolgu, yazi = "#fff1bf", "#000000"
            kutu_kalem = QPen(cizgi)
            if durum == "Pasif*":
                kutu_kalem.setStyle(Qt.PenStyle.DashLine)
            p.setPen(kutu_kalem)
            p.setBrush(QBrush(QColor(dolgu)))
            kutu = QRectF(x - 48, y - 17, 96, 34)
            p.drawRect(kutu)
            p.setPen(QColor(yazi))
            p.drawText(kutu, Qt.AlignmentFlag.AlignCenter, no + ("*" if durum == "Pasif*" else ""))
        if self.tahmin:
            p.setPen(cizgi)
            p.setFont(QFont("Segoe UI", 9))
            p.drawText(QRectF(0, 55 + max_seviye * y_adim + 36, w, 24), Qt.AlignmentFlag.AlignCenter,
                       "* iş kaydında yazılı, sorgulanmadı; tevhitle birleşmiş sayıldı")

    def _devam(self):
        """Alt parselleri durumlarına göre ayrı bölümlerde gösterir."""
        try:
            devam = json.loads(self.row.get("devam_parseller") or "[]")
        except (TypeError, ValueError):
            devam = []
        ly = QVBoxLayout(self.devam_tab)
        ly.setContentsMargins(10, 8, 10, 8)
        aciklama = QLabel("Kayıtlar TKGM'nin bildirdiği alt parsellerdir. Servis doğrudan üst-alt parsel eşleşmesini vermiyorsa kesin ebeveyn bağlantısı iddia edilmez.")
        aciklama.setWordWrap(True)
        aciklama.setStyleSheet(f"color:{self.pal['cv_yazi']};padding:6px 4px;")
        ly.addWidget(aciklama)
        if not devam:
            ly.addWidget(QLabel("Parsel hareket zinciri bilgisi bulunamadı."), 0, Qt.AlignmentFlag.AlignHCenter)
            return

        gruplar = {"Aktif": [], "Pasif": [], "Belirsiz": []}
        for p in devam:
            durum = str(p.get("durum") or "Belirsiz")
            if durum not in gruplar:
                durum = "Belirsiz"
            gruplar[durum].append(p)

        ozet = QLabel(
            f"Aktif: {len(gruplar['Aktif'])}    |    "
            f"Pasif: {len(gruplar['Pasif'])}    |    "
            f"Durumu belirsiz: {len(gruplar['Belirsiz'])}    |    "
            f"Toplam: {len(devam)}"
        )
        ozet.setWordWrap(True)
        ozet.setStyleSheet("font-weight:600;padding:7px 5px;")
        ly.addWidget(ozet)

        def baglanti_metni(p):
            tur = str(p.get("islem_turu") or "").strip()
            if not tur:
                sebep = str(p.get("pasif_mesaj") or "").strip()
                if sebep:
                    _, tur = islem_ayikla_genis(sebep)
            return f"{tur} sonrası zincir kaydı" if tur else "TKGM alt parsel kaydı"

        basliklar = ["Ada", "Parsel", "Alan (m²)", "Nitelik", "Bağlantı Bilgisi", "İşlem Tarihi", "İşlem Türü"]
        genislikler = [65, 75, 95, 160, 170, 95, 120]
        for durum in ("Aktif", "Pasif", "Belirsiz"):
            kayitlar = gruplar[durum]
            if not kayitlar:
                continue
            kutu = QGroupBox(f"{durum} parseller ({len(kayitlar)})")
            durum_renkleri = {
                "Aktif": ("#dff0d8", "#245b32"),
                "Pasif": ("#ffe2c6", "#78421d"),
                "Belirsiz": ("#fff2b8", "#65551a"),
            }
            acik_renk, koyu_renk = durum_renkleri[durum]
            if QColor(self.pal["cv_bg"]).lightness() < 115:
                acik_renk, koyu_renk = {
                    "Aktif": ("#244b35", "#d9f5e2"),
                    "Pasif": ("#65401f", "#ffe5c9"),
                    "Belirsiz": ("#554b1d", "#fff2bd"),
                }[durum]
            kutu.setStyleSheet(
                "QGroupBox { border:1px solid " + acik_renk +
                "; border-radius:7px; margin-top:13px; padding-top:9px; }"
                "QGroupBox::title { subcontrol-origin:margin; left:10px; padding:2px 8px;"
                " color:" + koyu_renk + "; font-weight:700; }"
            )
            kutu_ly = QVBoxLayout(kutu)
            satirlar = [
                ((p.get("ada"), p.get("parsel"), p.get("alan"), p.get("nitelik"),
                  baglanti_metni(p), p.get("islem_tarihi") or "-",
                  p.get("islem_turu") or "-"), durum == "Pasif")
                for p in kayitlar
            ]
            tablo = _tablo_yap(basliklar, genislikler, satirlar, self.pal["pasif_satir_fg"])
            # Durum rengini yalnız grup başlığında değil, satır hücrelerinde de göster.
            hucre_renkleri = {
                "Aktif": ("#edf7e9", "#203d25"),
                "Pasif": ("#fff0e3", "#56351f"),
                "Belirsiz": ("#fff9df", "#4d431e"),
            }
            if QColor(self.pal["cv_bg"]).lightness() < 115:
                hucre_renkleri = {
                    "Aktif": ("#203b2c", "#e2f4e7"),
                    "Pasif": ("#49301e", "#ffead7"),
                    "Belirsiz": ("#40391d", "#fff4c7"),
                }
            zemin, yazi = hucre_renkleri[durum]
            for satir_no in range(tablo.rowCount()):
                for sutun_no in range(tablo.columnCount()):
                    oge = tablo.item(satir_no, sutun_no)
                    if oge is not None:
                        oge.setBackground(QColor(zemin))
                        oge.setForeground(QColor(yazi))
            tablo.setAlternatingRowColors(False)
            tablo.setShowGrid(True)
            tablo.setStyleSheet(
                "QTableWidget { gridline-color:" + acik_renk +
                "; background:" + self.pal["cv_bg"] + "; }"
                "QHeaderView::section { font-weight:600; padding:5px; }"
            )
            kutu_ly.addWidget(tablo)
            ly.addWidget(kutu)
        ly.addStretch(1)

    def _ham(self):
        parca = []
        for ad, v in (("PARSEL YANITI", self.row.get("ham_parsel")), ("HAREKET YANITI", self.row.get("ham_hareket"))):
            try:
                parca.append(f"=== {ad} ===\n" + (json.dumps(json.loads(v), ensure_ascii=False, indent=2) if v else "(yok)"))
            except ValueError:
                parca.append(f"=== {ad} ===\n{v}")
        self.ham_metin = "\n\n".join(parca)
        ly = QVBoxLayout(self.ham_tab)
        t = QPlainTextEdit()
        t.setReadOnly(True)
        t.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        t.setFont(QFont("Consolas", 9))
        t.setStyleSheet(f"background:{self.pal['cv_bg']};color:{self.pal['cv_yazi']};")
        t.setPlainText(self.ham_metin)
        ly.addWidget(t)
        b = QPushButton("Panoya kopyala")
        b.clicked.connect(self.kopyala)
        ly.addWidget(b, 0, Qt.AlignmentFlag.AlignHCenter)

    def kopyala(self):
        QGuiApplication.clipboard().setText(self.ham_metin)


class HareketAyar(QDialog):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.setWindowTitle("Hareket servisini ayarla")
        self.resize(760, 470)
        self.setObjectName("v3HareketAyarDialog")
        yardim = ("Pasif parselin hareket listesini (yeni parselleri) getiren servis adresi bir kez tanımlanır.\n\n"
                  "1) Tarayıcıda parselsorgu.tkgm.gov.tr açın, F12 tuşuna basın, 'Ağ / Network' sekmesinde 'Fetch/XHR' seçin.\n"
                  "2) Pasif bir parseli sorgulayıp 'Parsel hareketlerini göster' bağlantısına tıklayın.\n"
                  "3) Listede yeni beliren isteğe tıklayın, 'Request URL' adresini kopyalayıp aşağıya yapıştırın.\n"
                  "4) Bu programda o parselin satırını seçip 'Örnek adresi şablona çevir'e basın, sonra Kaydet.\n"
                  "   (Adresteki mahalle kimliği, ada ve parsel değerleri {mahalle_id} {ada} {parsel} ile değiştirilir.)")
        ly = QVBoxLayout(self)
        ly.setContentsMargins(16, 14, 16, 14)
        y = QLabel(yardim)
        y.setWordWrap(True)
        y.setObjectName("v3DialogAciklama")
        ly.addWidget(y)
        self.var = QLineEdit(ayar_oku("hareket_url"))
        self.var.setObjectName("v3HareketAdres")
        self.var.setPlaceholderText("TKGM parsel hareket servisi adresi")
        self.var.setMinimumHeight(38)
        ly.addWidget(self.var)
        satir = QHBoxLayout()
        satir.addStretch(1)
        for ad, fn in (("Örnek adresi şablona çevir", self.cevir), ("Kaydet", self.kaydet),
                       ("Temizle (servisi kapat)", lambda: self.var.setText(""))):
            b = QPushButton(ad)
            b.setObjectName("v3HareketIslem")
            b.setMinimumHeight(36)
            b.clicked.connect(fn)
            satir.addWidget(b)
        satir.addStretch(1)
        ly.addLayout(satir)
        o = QLabel("Şablon örneği:  https://.../api/.../{mahalle_id}/{ada}/{parsel}")
        o.setStyleSheet(f"color:{(getattr(app, 'tk', None) or {}).get('SOLUK', '#666')};")
        ly.addWidget(o)
        ly.addStretch(1)

    def cevir(self):
        sec = self.app.secili_indeksler()
        if not sec:
            bilgi(self, "Bilgi", "Önce ana listede örnek parselin satırını seçin.")
            return
        self.var.setText(hareket_sablonu_yap(self.var.text(), self.app.rows[sec[0]]))

    def kaydet(self):
        ayar_yaz("hareket_url", self.var.text().strip())
        bilgi(self, "Kaydedildi", "Hareket servisi ayarı kaydedildi.")
        self.accept()


class MahalleEslestir(QDialog):
    """İş Takip'teki mahalle adı TKGM listesinde birebir bulunamazsa, TKGM'deki resmi adı bir kez seçtirir (hatırlanır).
    Kullanım: d = MahalleEslestir(master, adlar, tkgm_adlar); d.exec(); d.sonuc"""

    def __init__(self, master, adlar, tkgm_adlar):
        super().__init__(master if isinstance(master, QWidget) else None)
        self.setWindowTitle("Mahalle eşleştir")
        self.setObjectName("v3MahalleEslesmeDialog")
        self.setModal(True)
        self.resize(720, max(300, min(720, 110 + len(adlar) * 42)))
        self.sonuc, self.vars = {}, {}
        ly = QVBoxLayout(self)
        ly.setContentsMargins(18, 16, 18, 16)
        ly.setSpacing(12)
        a = QLabel("İş Takip'teki şu mahalle adları TKGM listesinde birebir bulunamadı. Doğru TKGM mahallesini seçin; seçim "
                   "hatırlanır, İş Takip'teki mahalle adı DEĞİŞMEZ. Emin olmadıklarınızı '(atla)' bırakın.")
        a.setWordWrap(True)
        a.setMinimumWidth(600)
        a.setObjectName("v3DialogAciklama")
        ly.addWidget(a)
        izgara = QGridLayout()
        for i, ad in enumerate(adlar):
            izgara.addWidget(QLabel(ad), i, 0)
            c = QComboBox()
            c.setObjectName("v3MahalleEslesmeSecim")
            c.addItems(["(atla)"] + list(tkgm_adlar))
            c.setMinimumWidth(300)
            c.setMinimumHeight(32)
            izgara.addWidget(c, i, 1)
            self.vars[ad] = c
        ly.addLayout(izgara)
        b = QPushButton("Eşleştirmeleri Uygula")
        b.setObjectName("v3MahalleEslesmeUygula")
        b.setMinimumHeight(38)
        b.clicked.connect(self._tamam)
        ly.addWidget(b, 0, Qt.AlignmentFlag.AlignRight)

    def _tamam(self):
        self.sonuc = {ad: c.currentText() for ad, c in self.vars.items() if c.currentText() != "(atla)"}
        self.accept()


class App(QMainWindow):
    _durum_sig = Signal(str)
    _ilerleme_sig = Signal(int)
    _yenile_sig = Signal()
    _sayac_sig = Signal()
    _geri_sig = Signal(object, object)
    _bitti_sig = Signal(str, str)
    _iller_sig = Signal(str)
    _aktarim_sig = Signal(object, str, str, object, str, bool)

    def __init__(self, master=None, kaynak=None, takip_db=None, sonuc_geri_cagir=None):
        t0 = time.perf_counter()
        qapp_hazirla()
        super().__init__(master if isinstance(master, QWidget) else None)
        if master is not None and not isinstance(master, QWidget) and hasattr(master, "after"):
            _tk_koprusu(master)  # eski Tk tabanlı İş Takip içinden açılma (geçiş dönemi)
        self.kaynak = kaynak_normalle(kaynak)  # İş Takip'teki AÇIK işler
        self.takip_db = str(takip_db) if takip_db else ""  # sonuçların yazılacağı İş Takip veritabanı (isteğe bağlı)
        self.sonuc_geri_cagir = sonuc_geri_cagir          # f(work_id, sonuc_sozlugu): İş Takip arayüzünü yenilemek için (isteğe bağlı)
        self.acik_idler = {k["id"] for k in self.kaynak} if kaynak is not None else None
        self.baglar = {}
        self.setWindowTitle("Toplu Parsel Sorgulama | TKGM")
        self.resize(1280, 780)
        self.setMinimumSize(1050, 650)
        self.rows = []
        self.busy = False
        self._aktarim_suruyor = False
        self._kapaniyor = False
        self._durdur = threading.Event()
        self.gizli_sayi = 0
        self._detaylar = []
        tk_koyu = takip_temasi_koyu(self.takip_db)
        self.koyu = koyu_mu(self) if tk_koyu is None else tk_koyu
        self.pal = PALET_KOYU if self.koyu else PALET_ACIK
        self.tk = _et.jetonlar(self.koyu) if _et else None
        if self.tk:  # yalnızca bu pencere (ve alt pencereleri) boyanır; uygulamanın geri kalanına dokunulmaz
            self.setPalette(_et.palet_yap(self.tk))
            self.setStyleSheet(_et.qss_yap(self.tk))
        self._ui()
        self._durum_sig.connect(lambda t: self.status.set(t))
        self._ilerleme_sig.connect(self.progress.setValue)
        self._yenile_sig.connect(self.refresh)
        self._sayac_sig.connect(self.sayac_goster)
        self._geri_sig.connect(self._geri_cagir_ui)
        self._bitti_sig.connect(self._sorgu_bitti)
        self._iller_sig.connect(self._illeri_yukle_ui)
        self._aktarim_sig.connect(self._aktarim_tamam)
        self.load_saved()
        self.sayac_goster()
        for alan, kutu in self.vars.items():
            kutu_metin = kutu.lineEdit() if isinstance(kutu, QComboBox) else kutu
            kutu_metin.textChanged.connect(lambda _t, k=alan, v=kutu: ayar_yaz("secim_" + k, v.get()))
        QTimer.singleShot(50, self.illeri_yukle)
        if self.kaynak:  # açık işler ARKA PLANDA parsel listesine işlenir; pencere beklemeden açılır
            QTimer.singleShot(100, lambda: self.is_listesinden_aktar(sessiz=True))
        self.status.set(f"Pencere {time.perf_counter() - t0:.1f} sn'de açıldı."
                        + (" Açık işler arka planda aktarılıyor..." if self.kaynak else ""))
        _ACIK_PENCERELER.add(self)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
        self.destroyed.connect(lambda _o=None, s=self: _ACIK_PENCERELER.discard(s))
        self.show()

    def _ui(self):
        merkez = QWidget()
        self.setCentralWidget(merkez)
        ana = QVBoxLayout(merkez)
        ana.setContentsMargins(0, 0, 0, 0)
        ana.setSpacing(0)
        band = QFrame()
        band.setObjectName("v3ParselHero")
        band.setStyleSheet(f"QFrame#bant{{background:{self.pal['ust_bant']};}}")
        bl = QHBoxLayout(band)   # başlık ve açıklama tek satırda: dikey alan tabloya kalsın
        bl.setContentsMargins(22, 9, 22, 9)
        bl.setSpacing(14)
        baslik = QLabel("Parsel Sorgulama")
        baslik.setObjectName("v3ParselHeroTitle")
        alt = QLabel("TKGM kayıtlarını yönetin, parselleri toplu sorgulayın ve değişim hareketlerini tek ekranda takip edin.")
        alt.setObjectName("v3ParselHeroSub")
        alt.setWordWrap(True)
        bl.addWidget(baslik)
        bl.addWidget(alt, 1)
        ana.addWidget(band)
        icerik = QWidget()
        ana.addWidget(icerik, 1)
        ana = QVBoxLayout(icerik)
        ana.setContentsMargins(18, 10, 18, 8)
        ana.setSpacing(8)

        # İşlemler tek uzun satıra sıkıştırılmasın: iki gruplu, nefes alan araç alanı.
        arac_karti = QFrame()
        arac_karti.setObjectName("v3ParselAracKarti")
        arac_izgara = AkisSatiri(arac_karti, bosluk=7)
        arac_izgara.setContentsMargins(10, 8, 10, 8)
        self.kapalilari_goster = QCheckBox("Kapanan işlerin parsellerini de göster")
        self.kapalilari_goster.setObjectName("v3ParselKapananGoster")
        self.kapalilari_goster.toggled.connect(lambda _v: self.refresh())
        araclar = [
            ("İş listesinden aktar", self.is_listesinden_aktar, True),
            ("Excel içe aktar", self.import_excel, False),
            ("Sonuçları İş Takip'e yaz", self.tum_sonuclari_takibe_yaz, False),
            ("Excel'e aktar", self.export_excel, False),
            ("Excel şablonu oluştur", self.template, False),
            ("Seçili satırları sil", self.delete_selected, False),
            ("Listeyi temizle", self.clear_rows, False),
            ("Hareket servisini ayarla", lambda: HareketAyar(self).exec(), False),
        ]
        for metin, komut, ana_eylem in araclar:
            dugme = self.btn(metin, komut)
            dugme.setFixedHeight(30)
            dugme.setCursor(Qt.CursorShape.PointingHandCursor)
            if ana_eylem:
                self.vurgu(dugme)
            arac_izgara.addWidget(dugme)
        arac_izgara.addWidget(self.kapalilari_goster)
        self.elle_ekle_dugme = QPushButton("＋ Elle parsel ekle")   # elle ekleme formunu açar/kapatır
        self.elle_ekle_dugme.setObjectName("v3ParselElleEkleDugme")
        self.elle_ekle_dugme.setCheckable(True)
        self.elle_ekle_dugme.setFixedHeight(30)
        self.elle_ekle_dugme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.elle_ekle_dugme.toggled.connect(lambda a: self.elle_ekle_degis(a))
        arac_izgara.addWidget(self.elle_ekle_dugme)
        ana.addWidget(arac_karti)

        form = QGroupBox("Yeni Parsel Kaydı  ·  Elle Ekle")
        form.setObjectName("v3ParselForm")
        izgara = QGridLayout(form)
        izgara.setContentsMargins(14, 16, 14, 10)
        izgara.setHorizontalSpacing(12)
        izgara.setVerticalSpacing(5)
        self.vars = {}
        for i, (etiket, key) in enumerate((("İl", "il"), ("İlçe", "ilce"), ("Mahalle", "mahalle"), ("Ada", "ada"), ("Parsel", "parsel"))):
            _e = QLabel(etiket)
            _e.setObjectName("v3ParselFormEtiket")
            _e.setStyleSheet(f"color:{self.tk['SOLUK']};font-size:8.5pt;" if self.tk else "")
            izgara.addWidget(_e, 0, i)
            if key in ("il", "ilce", "mahalle"):
                w = AramaliKutu()
                if key == "il":
                    w.secildi.connect(lambda: self.il_secildi())
                elif key == "ilce":
                    w.secildi.connect(lambda: self.ilce_secildi())
                setattr(self, key + "_combo", w)
            else:
                w = Metin()
            self.vars[key] = w
            w.setObjectName("v3ParselForm_" + key)
            w.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            izgara.addWidget(w, 1, i)
            izgara.setColumnStretch(i, 1)
        izgara.addWidget(self.vurgu(self.btn("Listeye ekle", self.add_manual)), 1, 5)
        izgara.addWidget(self.btn("Mahalle listesini yenile", self.mahalleleri_yenile), 1, 6)
        ana.addWidget(form)
        self.elle_ekle_form = form
        self.elle_ekle_degis(ayar_oku("v3_elle_ekle_acik", "0") == "1", animasyon=False, kaydet=False)

        # V2: filtrelerden bağımsız durum sayaçları, mevcut listeyi tek bakışta özetler.
        sayac_bar = QHBoxLayout()
        self.parsel_sayac_etiketleri = {}
        for anahtar, baslik in (("toplam", "Toplam"), ("aktif", "Aktif"), ("pasif", "Pasif"),
                                ("bekleyen", "Bekleyen"), ("gorunen", "Listelenen")):
            etiket = QLabel(f"{baslik}: 0")
            etiket.setObjectName("v3ParselSayac")
            etiket.setMinimumHeight(28)
            etiket.setAlignment(Qt.AlignmentFlag.AlignCenter)
            etiket.setStyleSheet("QLabel#v3ParselSayac{padding:3px 12px;border:1px solid palette(mid);border-radius:12px;font-weight:700;}")
            self.parsel_sayac_etiketleri[anahtar] = etiket
            sayac_bar.addWidget(etiket)
        sayac_bar.addStretch(1)
        ana.addLayout(sayac_bar)

        # V2: hızlı filtreler. Yalnızca ekranda gösterilen satırları süzer; kayıtları veya TKGM sorgu akışını değiştirmez.
        filtre_karti = QFrame()
        filtre_karti.setObjectName("v3ParselFiltreKarti")
        filtre_bar = QHBoxLayout(filtre_karti)
        filtre_bar.setContentsMargins(10, 7, 10, 7)
        filtre_bar.setSpacing(9)
        hizli_etiket = QLabel("HIZLI FİLTRE")
        hizli_etiket.setObjectName("v3ParselBolumEtiketi")
        filtre_bar.addWidget(hizli_etiket)
        self.parsel_filtre = QComboBox()
        self.parsel_filtre.setObjectName("v3ParselHizliFiltre")
        self.parsel_filtre.addItem("Tüm parseller", "tum")
        self.parsel_filtre.addItem("Sorgu bekleyenler", "bekleyen")
        self.parsel_filtre.addItem("Aktif parseller", "aktif")
        self.parsel_filtre.addItem("Pasif parseller", "pasif")
        self.parsel_filtre.addItem("Son 7 günde kontrol edilenler", "son7")
        self.parsel_filtre.addItem("15 gündür kontrol edilmeyenler", "eski15")
        self.parsel_filtre.addItem("İş kaydına bağlı parseller", "bagli")
        kayitli_filtre = ayar_oku("v2_parsel_filtre", "tum")
        kayitli_index = self.parsel_filtre.findData(kayitli_filtre)
        self.parsel_filtre.setCurrentIndex(kayitli_index if kayitli_index >= 0 else 0)
        self.parsel_filtre.currentIndexChanged.connect(
            lambda _i: (ayar_yaz("v2_parsel_filtre", self.parsel_filtre.currentData()), self.refresh()))
        filtre_bar.addWidget(self.parsel_filtre)
        self.parsel_ara = QLineEdit()
        self.parsel_ara.setObjectName("v3ParselArama")
        self.parsel_ara.setPlaceholderText("Mahalle, ada, parsel, nitelik veya iş kayıt no ara...")
        self.parsel_ara.setClearButtonEnabled(True)
        self.parsel_ara.setText(ayar_oku("v2_parsel_ara", ""))
        self.parsel_ara.textChanged.connect(lambda _t: self.refresh())
        self.parsel_ara.editingFinished.connect(lambda: ayar_yaz("v2_parsel_ara", self.parsel_ara.text().strip()))
        filtre_bar.addWidget(self.parsel_ara, 1)
        # V2: Ctrl+F ile arama alanına hızlı geçiş.
        self.parsel_ara_kisayol = QShortcut(QKeySequence("Ctrl+F"), self)
        self.parsel_ara_kisayol.activated.connect(self.parsel_arama_odakla)
        temizle_filtre = self.btn("Filtreyi temizle", self.parsel_filtre_temizle)
        temizle_filtre.setMinimumHeight(34)
        filtre_bar.addWidget(temizle_filtre)
        ana.addWidget(filtre_karti)

        self.model = ParselModel(self.pal)
        self.tree = QTableView()
        self.tree.setObjectName("v3ParselTablo")
        self.tree.setModel(self.model)
        # V2: sütun başlıklarına tıklayarak sıralama; sayısal alanlar sayısal sıralanır.
        self.tree.setSortingEnabled(True)
        # QSS stillerinin model BackgroundRole rengini ezmesini önlemek için özel satır çizici.
        self._satir_delege = ParselSatirDelegate(self.tree)
        self.tree.setItemDelegate(self._satir_delege)
        self._satir_hover = SatirHover(self.tree, self._satir_delege)
        self.tree.setAlternatingRowColors(False)
        self.tree.setAutoFillBackground(True)
        self.tree.setShowGrid(False)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tree.verticalHeader().setVisible(False)
        self.tree.verticalHeader().setDefaultSectionSize(36)
        self.tree.setWordWrap(False)
        bs = self.tree.horizontalHeader()
        bs.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        bs.setStretchLastSection(True)
        # V2: kullanıcı sağ tık menüsünden görmek istediği sütunları seçebilir.
        bs.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        bs.customContextMenuRequested.connect(self.sutun_menusu_ac)
        for j, w in enumerate(ParselModel.GENISLIK):
            self.tree.setColumnWidth(j, w)
        # V2: gizlenen sütunları uygulama yeniden açıldığında da hatırla.
        try:
            gizli_sutunlar = json.loads(ayar_oku("v2_parsel_gizli_sutunlar", "[]"))
            if not isinstance(gizli_sutunlar, list):
                gizli_sutunlar = []
        except (TypeError, ValueError):
            gizli_sutunlar = []
        for sutun in gizli_sutunlar:
            if isinstance(sutun, int) and 0 <= sutun < len(ParselModel.BASLIK):
                self.tree.setColumnHidden(sutun, True)
        if _et:
            bs.setFont(_et.font_yap(8.5, kalin=True, aralik=0.5))
        self.tree.doubleClicked.connect(lambda _i: self.detay_ac())
        # V2: tablo odaktayken klavye kısayolları.
        self.kopyala_kisayol = QShortcut(QKeySequence("Ctrl+C"), self.tree)
        self.kopyala_kisayol.activated.connect(self.secili_satirlari_kopyala)
        self.detay_kisayol = QShortcut(QKeySequence("Ctrl+Return"), self.tree)
        self.detay_kisayol.activated.connect(self.detay_ac)
        self.detay_kisayol_yedek = QShortcut(QKeySequence("Ctrl+Enter"), self.tree)
        self.detay_kisayol_yedek.activated.connect(self.detay_ac)

        # V2: tablo yanında seçili parsele ait canlı özet paneli.
        self.parsel_panel = QFrame()
        self.parsel_panel.setObjectName("v3ParselDetayPanel")
        self.parsel_panel.setMinimumWidth(250)
        self.parsel_panel.setMaximumWidth(410)
        self.parsel_panel.setFrameShape(QFrame.Shape.StyledPanel)
        panel_ly = QVBoxLayout(self.parsel_panel)
        panel_ly.setContentsMargins(14, 14, 14, 14)
        panel_ly.setSpacing(9)
        self.panel_baslik = QLabel("Seçili Parsel")
        self.panel_baslik.setObjectName("v3ParselPanelTitle")
        self.panel_baslik.setStyleSheet("font-size:14pt;font-weight:750;")
        panel_ly.addWidget(self.panel_baslik)
        self.panel_durum = QLabel("Listeden bir parsel seçin")
        self.panel_durum.setWordWrap(True)
        self.panel_durum.setStyleSheet("font-weight:700;padding:7px;border-radius:5px;")
        panel_ly.addWidget(self.panel_durum)
        self.panel_metin = QLabel("Seçilen parselin konumu, alanı, niteliği, son kontrolü ve varsa işlem zinciri burada gösterilir.")
        self.panel_metin.setWordWrap(True)
        self.panel_metin.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.panel_metin.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        panel_ly.addWidget(self.panel_metin, 1)
        self.panel_zincir = QLabel("")
        self.panel_zincir.setWordWrap(True)
        self.panel_zincir.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        panel_ly.addWidget(self.panel_zincir)
        self.panel_detay_btn = QPushButton("Hareket zincirini ve ayrıntıları aç")
        self.panel_detay_btn.clicked.connect(self.detay_ac)
        panel_ly.addWidget(self.panel_detay_btn)
        self.panel_kopya_btn = QPushButton("Parsel bilgisini kopyala")
        self.panel_kopya_btn.clicked.connect(self.parsel_bilgisini_kopyala)
        panel_ly.addWidget(self.panel_kopya_btn)

        self.parsel_splitter = QSplitter(Qt.Orientation.Horizontal)
        self.parsel_splitter.setChildrenCollapsible(True)
        self.parsel_splitter.setCollapsible(0, False)
        self.parsel_splitter.setCollapsible(1, True)
        self.tree.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.parsel_splitter.addWidget(self.tree)
        self.parsel_splitter.addWidget(self.parsel_panel)
        self.parsel_splitter.setStretchFactor(0, 1)
        self.parsel_splitter.setStretchFactor(1, 0)
        self.parsel_splitter.setSizes([930, 340])
        self.parsel_panel_toggle = QPushButton("Bilgi panelini gizle")
        self.parsel_panel_toggle.setCheckable(True)
        self.parsel_panel_toggle.setChecked(True)
        self.parsel_panel_toggle.setToolTip("Sağdaki seçili parsel bilgi kartını açıp kapatır.")
        self.parsel_panel_toggle.toggled.connect(self.parsel_panel_gorunurlugu)
        self.parsel_panel_toggle.setFixedHeight(28)
        sayac_bar.addWidget(self.parsel_panel_toggle)   # sayaçlarla aynı satır: ayrı satır harcamaz
        ana.addWidget(self.parsel_splitter, 1)
        self.tree.selectionModel().currentRowChanged.connect(self.parsel_panel_guncelle)
        self.tree.selectionModel().selectionChanged.connect(lambda *_: self.secim_sayaci_guncelle())
        self.parsel_panel_guncelle()
        self.secim_sayaci_guncelle()

        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(6)
        ana.addWidget(self.progress)
        self.status = DurumEtiketi("Hazır. Excel şablonundaki sütunlar: İl, İlçe, Mahalle, Ada, Parsel.")
        ana.addWidget(self.status)   # durum yazısı kendi satırında: dar pencerede kırpılmaz
        alt_bar = QHBoxLayout()
        alt_bar.addStretch(1)
        alt_bar.addWidget(QLabel("Günlük üst sınır:"))
        self.limit_spin = QSpinBox()
        self.limit_spin.setRange(1, 100)
        self.limit_spin.setKeyboardTracking(False)
        self.limit_spin.setValue(limit_degeri())
        self.limit_spin.valueChanged.connect(lambda _v: self.limit_degisti())
        alt_bar.addWidget(self.limit_spin)
        self.sayac_etiket = QLabel()
        self.sayac_etiket.setStyleSheet("color:#18334d;font-weight:bold;" if (not self.koyu and not self.tk) else "font-weight:bold;")
        alt_bar.addSpacing(14)
        alt_bar.addWidget(self.sayac_etiket)
        self.secim_etiket = QLabel("Seçili: 0")
        self.secim_etiket.setObjectName("v3ParselSecimSayaci")
        self.secim_etiket.setMinimumWidth(105)
        self.secim_etiket.setAlignment(Qt.AlignmentFlag.AlignCenter)
        alt_bar.addWidget(self.secim_etiket)
        alt_bar.addWidget(self.btn("Seçilileri kopyala", self.secili_satirlari_kopyala))
        alt_bar.addWidget(self.btn("Seçili satırları sorgula", lambda: self.start_queries(secili=True)))
        alt_bar.addWidget(self.vurgu(self.btn("Bekleyenleri sorgula", self.start_queries)))
        ana.addLayout(alt_bar)
        # V3: TKGM ekranını ana belediye arayüzüyle aynı kart/başlık diline yaklaştır.
        v3_qss = """
            QGroupBox#v3ParselForm { border:1px solid palette(mid); border-radius:10px; margin-top:10px; padding-top:8px; font-weight:700; }
            QGroupBox#v3ParselForm::title { subcontrol-origin:margin; left:14px; padding:0 6px; }
            QLabel#v3ParselSayac { background:palette(base); }
            QFrame#v3ParselDetayPanel { background:palette(alternate-base); border:1px solid palette(mid); border-radius:12px; }
            QFrame#v3ParselAracKarti, QFrame#v3ParselFiltreKarti { background:palette(alternate-base); border:1px solid palette(mid); border-radius:12px; }
            QLabel#v3ParselBolumEtiketi { font-size:8pt; font-weight:800; letter-spacing:1px; color:palette(mid); }
            QLabel#v3ParselSecimSayaci { background:#1769D2; color:white; border-radius:8px; padding:7px 10px; font-weight:800; }
            QLabel#v3ParselPanelTitle { padding-bottom:5px; }
            QTableView#v3ParselTablo { border:1px solid palette(mid); border-radius:9px; gridline-color:palette(mid); padding:3px; }
            QTableView#v3ParselTablo::item:selected { background-color:#1769D2; color:#FFFFFF; }
            QTableView#v3ParselTablo::item:focus { outline:1px solid #8FC2FF; }
            QTableView#v3ParselTablo QHeaderView::section { padding:8px 7px; border:0; border-bottom:1px solid palette(mid); font-weight:700; }
            QLineEdit, QComboBox, QSpinBox { min-height:29px; padding:3px 8px; border-radius:6px; }
            QPushButton { min-height:30px; padding:4px 11px; border-radius:7px; }
            QPushButton#v3ParselElleEkleDugme:checked { background:#E3ECFF; color:#1F5BFF; border:1px solid #1F5BFF; font-weight:700; }
        """
        self.setStyleSheet(self.styleSheet() + v3_qss)
        # V3: tema/QSS uygulanmasından sonra da klasik çoklu satır seçimi açık kalsın.
        # Ctrl: tek tek ekle/çıkar, Shift: aralık seçimi, fareyle sürükleme: arka arkaya satırlar.
        # Klasik çoklu satır seçimi: fareyle aralık sürükleme, Ctrl ile
        # tek tek ekle/çıkar, Shift ile aralık seçimi.
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tree.setAutoScroll(True)
        self.tree.setDragEnabled(False)  # Satır taşıma yok; seçim davranışı ExtendedSelection'da.
        QTimer.singleShot(0, self._tablo_genisliklerini_ayarla)

    def sutun_menusu_ac(self, konum):
        menu = QMenu(self)
        menu.addSection("Görüntülenecek sütunlar")
        for i, baslik in enumerate(ParselModel.BASLIK):
            eylem = QAction(baslik, menu)
            eylem.setCheckable(True)
            eylem.setChecked(not self.tree.isColumnHidden(i))
            eylem.toggled.connect(lambda gorunur, sutun=i: self.sutun_gorunurlugunu_degistir(sutun, gorunur))
            menu.addAction(eylem)
        menu.addSeparator()
        tumunu_goster = menu.addAction("Tüm sütunları göster")
        tumunu_goster.triggered.connect(self.tum_sutunlari_goster)
        menu.exec(self.tree.horizontalHeader().mapToGlobal(konum))

    def sutun_gorunurlugunu_degistir(self, sutun, gorunur):
        self.tree.setColumnHidden(sutun, not gorunur)
        gizliler = [i for i in range(len(ParselModel.BASLIK)) if self.tree.isColumnHidden(i)]
        ayar_yaz("v2_parsel_gizli_sutunlar", json.dumps(gizliler))

    def tum_sutunlari_goster(self):
        for i in range(len(ParselModel.BASLIK)):
            self.tree.setColumnHidden(i, False)
        ayar_yaz("v2_parsel_gizli_sutunlar", "[]")

    def _tablo_genisliklerini_ayarla(self):
        """Tablo sütunlarını pencerenin güncel genişliğine orantılı biçimde yay."""
        if not hasattr(self, "tree") or self.tree.viewport().width() <= 0:
            return
        toplam = sum(ParselModel.GENISLIK)
        oran = max(0.75, self.tree.viewport().width() / toplam)
        for j, taban in enumerate(ParselModel.GENISLIK):
            self.tree.setColumnWidth(j, max(48, int(taban * oran)))

    def resizeEvent(self, olay):
        super().resizeEvent(olay)
        self._tablo_genisliklerini_ayarla()

    @staticmethod
    def vurgu(b):
        b.setObjectName("vurgu")
        return b

    def btn(self, parent_veya_metin, metin_veya_komut, komut=None):
        """btn(metin, komut) biçiminde de çağrılabilir (eski btn(parent, metin, komut) imzası korunur)."""
        if komut is None:
            metin, komut = parent_veya_metin, metin_veya_komut
        else:
            metin = metin_veya_komut
        b = QPushButton(metin)
        b.clicked.connect(lambda _c=False: komut())
        return b

    def secim_sayaci_guncelle(self):
        """Çoklu seçimin görünür ve anlaşılır sayacı."""
        if not hasattr(self, "secim_etiket"):
            return
        adet = len(self.secili_indeksler())
        self.secim_etiket.setText(f"Seçili: {adet}")
        self.secim_etiket.setToolTip(
            "Seçili satırlar toplu sorgulama/kopyalama işlemlerinde kullanılır."
            if adet else "Tablodan bir veya daha fazla satır seçin. Ctrl ve Shift ile çoklu seçim yapabilirsiniz."
        )

    def secili_indeksler(self):
        """Seçili görünür satırların kaynak rows indekslerini güvenilir biçimde döndür."""
        sm = self.tree.selectionModel()
        if sm is None:
            return []
        # selectedRows() bazı Qt görünüm/delegate durumlarında eksik kalabiliyor.
        # SelectRows açıkken selectedIndexes() üzerinden satırları tekilleştir.
        secilen = {}
        for ix in sm.selectedIndexes():
            if not ix.isValid():
                continue
            kaynak_indeks = ix.data(Qt.ItemDataRole.UserRole)
            if isinstance(kaynak_indeks, int):
                secilen[kaynak_indeks] = None
        return sorted(secilen)

    def closeEvent(self, olay):
        self._kapaniyor = True
        self._durdur.set()  # çalışan sorgu güvenle durur (bekleme süresi beklenmez)
        for th in list(_ARKA_PLAN):
            th.wait(8000)
        super().closeEvent(olay)

    @staticmethod
    def liste_adlari(veri):
        alanlar = ("text", "ad", "name", "ilAdi", "ilceAdi", "mahalleAdi")
        sonuc = []
        for item in feature_items(veri):
            if isinstance(item, dict):
                ad = next((str(item[k]).strip() for k in alanlar if item.get(k) not in (None, "")), "")
                if ad and ad not in sonuc:
                    sonuc.append(ad)
        return sorted(sonuc, key=norm_ad)

    def idari_liste(self, tur, ust_id=None):
        if tur == "il":
            return {"type": "FeatureCollection", "features": [
                {"type": "Feature", "properties": {"text": "Bursa", "id": 16}}
            ]}
        if tur == "ilce":
            return {"type": "FeatureCollection", "features": [
                {"type": "Feature", "properties": {"text": "Mustafakemalpaşa", "id": 1}}
            ]}
        return {"type": "FeatureCollection", "features": [
            {"type": "Feature", "properties": dict(x)} for x in MUSTAFAKEMALPASA_MAHALLELER
        ]}

    def _arka_plan(self, fn):
        th = _Is(fn)
        th.start()
        return th

    def illeri_yukle(self):
        """İl/ilçe/mahalle listelerini ARKA PLANDA önbelleğe alır (ağ yavaşsa pencere donmaz), sonra arayüzü doldurur."""
        def isci():
            # Bursa / Mustafakemalpaşa konum listeleri yerel kayıttan yüklenir.
            if not self._kapaniyor:
                self._iller_sig.emit("")
        self._arka_plan(isci)

    def _illeri_yukle_ui(self, hata=""):
        if hata:  # ağda sorun varsa arayüz iş parçacığında tekrar ağ isteği ATILMAZ
            self.status.set("Konum listeleri alınamadı (TKGM yanıt vermiyor olabilir): " + hata[:110])
            return
        try:
            iller = self.idari_liste("il")
            self.il_combo.listeyi_ata(self.liste_adlari(iller))
            kayitli_il = ayar_oku("secim_il")
            kayitli_ilce = ayar_oku("secim_ilce")
            kayitli_mahalle = ayar_oku("secim_mahalle")
            if kayitli_il in self.il_combo._tam:
                self.vars["il"].set(kayitli_il)
                self.il_secildi(restore=True, ilce=kayitli_ilce, mahalle=kayitli_mahalle)
        except Exception as e:
            self.status.set("İl listesi alınamadı: " + str(e))

    def il_secildi(self, _event=None, restore=False, ilce="", mahalle=""):
        try:
            iller = self.idari_liste("il")
            il_id = find_id(feature_items(iller), ["text", "ad", "name", "ilAdi"], self.vars["il"].get())
            ilceler = self.idari_liste("ilce", il_id)
            self.ilce_combo.listeyi_ata(self.liste_adlari(ilceler))
            self.mahalle_combo.listeyi_ata([])
            if restore:
                if ilce in self.ilce_combo._tam:
                    self.vars["ilce"].set(ilce)
                    self.mahalleleri_yenile(restore_mahalle=mahalle)
            else:
                self.vars["ilce"].set("")
                self.vars["mahalle"].set("")
        except Exception as e:
            hata_kutusu(self, "İlçe listesi alınamadı", str(e))

    def ilce_secildi(self, _event=None):
        self.mahalleleri_yenile()

    def mahalleleri_yenile(self, restore_mahalle=""):
        try:
            iller = self.idari_liste("il")
            il_id = find_id(feature_items(iller), ["text", "ad", "name", "ilAdi"], self.vars["il"].get())
            ilceler = self.idari_liste("ilce", il_id)
            ilce_id = find_id(feature_items(ilceler), ["text", "ilceAdi", "ad", "name"], self.vars["ilce"].get())
            mahalleler = self.idari_liste("mahalle", ilce_id)
            self.mahalle_combo.listeyi_ata(self.liste_adlari(mahalleler))
            if restore_mahalle in self.mahalle_combo._tam:
                self.vars["mahalle"].set(restore_mahalle)
            self.status.set(str(len(self.mahalle_combo._tam)) + " mahalle listelendi.")
        except Exception as e:
            hata_kutusu(self, "Mahalle listesi alınamadı", str(e))

    # ---- sayaç / limit
    def limit_degisti(self):
        v = max(1, min(int(self.limit_spin.value()), 100))
        self.limit_spin.blockSignals(True)
        self.limit_spin.setValue(v)
        self.limit_spin.blockSignals(False)
        ayar_yaz("gunluk_limit", v)
        self.sayac_goster()

    def sayac_goster(self):
        self.sayac_etiket.setText(f"Bugün: {sayac_oku()} / {limit_degeri()} istek")

    # ---- liste işlemleri
    def is_listesinden_aktar(self, sessiz=False, bekle=False):
        """İş Takip'teki AÇIK işleri parsel listesine aktarır ve her satırı iş kayıt numarasıyla ilişkilendirir.
        Ağ ve hazırlık işi arka planda yapılır (pencere donmaz); veritabanına tek işlemde yazılır. bekle=True: aynı iş parçacığında çalıştırır."""
        if not self.kaynak:
            if not sessiz:
                bilgi(self, "İş listesinden aktar", "Aktarılacak açık iş kaydı bulunamadı.")
            return
        if getattr(self, "_aktarim_suruyor", False):
            return
        self._aktarim_suruyor = True
        il = self.vars["il"].get().strip() or ayar_oku("secim_il") or VARSAYILAN_IL
        ilce = self.vars["ilce"].get().strip() or ayar_oku("secim_ilce") or VARSAYILAN_ILCE
        self.status.set("Açık işler parsel listesine aktarılıyor...")
        kaynak = list(self.kaynak)

        def isci():
            hata, sonuc, mahalleler = "", None, []
            try:
                mahalleler = mahalle_listesi_getir(il, ilce)
                sonuc = aktarim_hazirla(kaynak, il, ilce, mahalleler, esleme_hafizasi(il, ilce))
            except Exception as e:
                hata = str(e)
            if not self._kapaniyor:
                self._aktarim_sig.emit(sonuc, il, ilce, mahalleler, hata, sessiz)

        if bekle:
            isci()
        else:
            self._arka_plan(isci)

    def _aktarim_tamam(self, sonuc, il, ilce, mahalleler, hata, sessiz):
        """(Arayüz iş parçacığı) hazırlanan aktarımı uygular."""
        self._aktarim_suruyor = False
        if hata:
            self.status.set("İş aktarımı yapılamadı: TKGM mahalle listesi alınamadı - " + hata[:120])
            if not sessiz:
                hata_kutusu(self, "TKGM listesi alınamadı", hata)
            return
        if sonuc["eslesmeyen"] and not sessiz:
            secilen = self.mahalle_eslestir_sor(sorted(sonuc["eslesmeyen"]), mahalleler)
            if secilen:
                for ad, (tkgm_ad, mid) in secilen.items():
                    esleme_kaydet(il, ilce, ad, tkgm_ad, mid)
                sonuc = aktarim_hazirla(self.kaynak, il, ilce, mahalleler, esleme_hafizasi(il, ilce))
        mevcut = {norm_anahtar(r): r for r in self.rows}  # tek geçişte dizinlenir (eskiden her iş için tüm liste taranıyordu)
        yeni_satirlar, guncellenen, baglar = [], [], []
        for s in sonuc["satirlar"]:
            satir = {k: s[k] for k in ("il", "ilce", "mahalle", "tkgm_mahalle", "mahalle_id", "ada", "parsel")}
            satir.update({"status": "Bekliyor", "detail": f"İş Takip kaydı #{s['work_id']} üzerinden aktarıldı."})
            hedef = mevcut.get(norm_anahtar(satir))
            if hedef is None:
                self.rows.append(satir)
                mevcut[norm_anahtar(satir)] = satir
                yeni_satirlar.append(satir)
                hedef = satir
            elif not hedef.get("mahalle_id") or not hedef.get("tkgm_mahalle"):
                hedef["mahalle_id"] = hedef.get("mahalle_id") or satir["mahalle_id"]
                hedef["tkgm_mahalle"] = hedef.get("tkgm_mahalle") or satir["tkgm_mahalle"]
                guncellenen.append(hedef)
            baglar.append((s["work_id"], satir_anahtari(hedef), s["kaynak_metin"]))
        zaman = datetime.now().isoformat(timespec="seconds")
        yer = ",".join("?" * len(SUTUNLAR))
        guncelle_sql = ",".join(f"{k}=excluded.{k}" for k in SUTUNLAR[5:])
        con = db()
        try:
            with con:  # TEK işlem: yüzlerce ayrı kayıt/fsync yerine bir kez
                for r in yeni_satirlar:
                    r["updated"] = zaman
                    con.execute(f"INSERT INTO parcels({','.join(SUTUNLAR)}) VALUES({yer}) ON CONFLICT(il,ilce,mahalle,ada,parsel) "
                                f"DO UPDATE SET {guncelle_sql}", [r.get(k) for k in SUTUNLAR])
                for r in guncellenen:
                    con.execute("UPDATE parcels SET mahalle_id=?, tkgm_mahalle=? WHERE il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?",
                                (r["mahalle_id"], r["tkgm_mahalle"], *satir_anahtari(r)))
                for wid, anahtar, metin in baglar:
                    con.execute("DELETE FROM is_parsel_bag WHERE work_id=? AND NOT (il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?)",
                                (wid, *anahtar))
                    con.execute("INSERT OR REPLACE INTO is_parsel_bag VALUES (?,?,?,?,?,?,?,?)", (wid, *anahtar, metin, zaman))
        finally:
            con.close()
        self.baglar = baglantilari_oku()
        self.refresh()
        mesaj = [f"İş Takip'teki açık iş: {len(self.kaynak)}",
                 f"İş numarasıyla bağlanan: {len(sonuc['satirlar'])} (yeni parsel satırı: {len(yeni_satirlar)})"]
        if self.gizli_sayi:
            mesaj.append(f"Bağlı işi kapanmış parsel: {self.gizli_sayi} (listede gizli, sorgulanmaz, limit harcanmaz)")
        if sonuc["coklu"]:
            mesaj.append("Birden fazla parsel yazılı olduğu için yalnızca İLK parsel sorgulanacak: " + ", ".join(sonuc["coklu"][:12])
                         + (" ..." if len(sonuc["coklu"]) > 12 else ""))
        if sonuc["eslesmeyen"]:
            mesaj.append("TKGM'de mahalle eşleşmeyen işler (eklenmedi): " + "; ".join(
                f"{ad} ({', '.join('#' + str(i) for i in ids[:5])})" for ad, ids in sorted(sonuc["eslesmeyen"].items())))
        if sonuc["hatali"]:
            mesaj.append("Okunamayan kayıtlar: " + "; ".join(sonuc["hatali"][:10]))
        self.status.set("İş listesinden aktarım: " + " | ".join(mesaj[:2]) + (
            " | Eşleşmeyen mahalle var: 'İş listesinden aktar' ile eşleştirin." if sonuc["eslesmeyen"] and sessiz else ""))
        if not sessiz:
            bilgi(self, "İş listesinden aktarım", "\n\n".join(mesaj))

    def mahalle_eslestir_sor(self, adlar, mahalleler):
        """{kaynak_mahalle: (tkgm_ad, mahalle_id)} döndürür."""
        harita = {}
        for item in mahalleler:
            ad, kod = mahalle_adi_ve_id(item)
            if ad and kod:
                harita[ad] = kod
        d = MahalleEslestir(self, adlar, sorted(harita, key=norm_ad))
        d.exec()
        return {k: (v, harita[v]) for k, v in d.sonuc.items() if v in harita}

    def _geri_cagir_ui(self, wid, ozet):
        """(Arayüz iş parçacığı) İş Takip'e sonuç bildirimi."""
        if self.sonuc_geri_cagir:
            try:
                self.sonuc_geri_cagir(wid, ozet)
            except Exception as e:
                self.status.set(f"İş Takip bildirimi başarısız (#{wid}): {e}")

    def takibe_yaz(self, row):
        """Sorgu sonucunu bu parsele bağlı her İş Takip kaydına yazar (iş kaydının kendisi değiştirilmez)."""
        for wid in self.baglar.get(satir_anahtari(row), []):
            try:
                if self.takip_db:
                    takip_sonuc_yaz(self.takip_db, wid, row)
                if self.sonuc_geri_cagir:
                    self._geri_sig.emit(wid, sonuc_ozeti(row))  # arayüz iş parçacığında çalışsın
            except Exception as e:
                self._durum_sig.emit(f"İş Takip'e yazılamadı (#{wid}): {e}")

    def tum_sonuclari_takibe_yaz(self):
        if not (self.takip_db or self.sonuc_geri_cagir):
            bilgi(self, "İş Takip bağlantısı", "Bu pencere İş Takip veritabanına bağlı açılmamış (takip_db verilmemiş).")
            return
        n = 0
        for r in self.rows:
            if (r.get("status") in ("Aktif", "Pasif", "Belirsiz")) and self.baglar.get(satir_anahtari(r)):
                self.takibe_yaz(r)
                n += len(self.baglar[satir_anahtari(r)])
        self.status.set(f"{n} iş kaydının parsel sonucu İş Takip'e yazıldı.")
        bilgi(self, "İş Takip bağlantısı", f"{n} iş kaydının parsel sonucu İş Takip'e yazıldı.")

    def add_manual(self):
        row = {k: v.get().strip() for k, v in self.vars.items()}
        if not all(row.values()):
            uyari(self, "Eksik bilgi", "İl, ilçe, mahalle, ada ve parsel alanlarının tamamını doldurun.")
            return
        self.add_row(row)
        # Parsel eklenince il/ilçe/mahalle sabit kalsın; yalnız ada ve parsel temizlensin.
        self.vars["ada"].set("")
        self.vars["parsel"].set("")

    def add_row(self, row):
        key = tuple(str(row.get(k, "")).strip() for k in ("il", "ilce", "mahalle", "ada", "parsel"))
        if any(tuple(str(x.get(k, "")).strip() for k in ("il", "ilce", "mahalle", "ada", "parsel")) == key for x in self.rows):
            return
        row.setdefault("status", "Bekliyor")
        self.rows.append(row)
        self.refresh()
        self.save_row(row)

    def kapali_mi(self, r):
        """Bağlı TÜM işleri kapanmış (tescillendi/askıda/iptal) parsel: sorgu listesinde gerek yok."""
        ids = self.baglar.get(satir_anahtari(r))
        return bool(ids) and self.acik_idler is not None and not any(i in self.acik_idler for i in ids)

    def gorunen_satirlar(self):
        return [r for r in self.rows if self.kapalilari_goster.isChecked() or not self.kapali_mi(r)]

    def filtrelenmis_satirlar(self):
        """Ekranda gerçekten listelenen satırları, arama ve hızlı filtrelerle aynı kapsamda döndürür."""
        try:
            indeksler = [kayit[0] for kayit in self.model.satirlar]
            return [self.rows[i] for i in indeksler if isinstance(i, int) and 0 <= i < len(self.rows)]
        except (AttributeError, IndexError, TypeError):
            return self.gorunen_satirlar()

    def parsel_arama_odakla(self):
        self.parsel_ara.setFocus()
        self.parsel_ara.selectAll()

    def parsel_filtre_temizle(self):
        self.parsel_filtre.setCurrentIndex(0)
        self.parsel_ara.clear()
        ayar_yaz("v2_parsel_ara", "")

    @staticmethod
    def _kontrol_tarihi(row):
        deger = str(row.get("updated") or "").strip()
        if not deger:
            return None
        try:
            return datetime.fromisoformat(deger.replace("Z", "+00:00")).date()
        except (TypeError, ValueError):
            for bicim in ("%d.%m.%Y %H:%M", "%d/%m/%Y %H:%M", "%d.%m.%Y", "%d/%m/%Y"):
                try:
                    return datetime.strptime(deger, bicim).date()
                except ValueError:
                    pass
        return None

    def refresh(self):
        goster = self.kapalilari_goster.isChecked()
        gizli = 0
        satirlar = []
        filtre = self.parsel_filtre.currentData() if hasattr(self, "parsel_filtre") else "tum"
        aranan = katla(self.parsel_ara.text().strip()) if hasattr(self, "parsel_ara") else ""
        bugun = date.today()
        for i, r in enumerate(list(self.rows)):
            if not goster and self.kapali_mi(r):
                gizli += 1
                continue
            st = r.get("status") or "Bekliyor"
            ids = self.baglar.get(satir_anahtari(r), [])
            if filtre == "bekleyen" and st not in ("Bekliyor", "Belirsiz", "Hata"):
                continue
            if filtre == "aktif" and st != "Aktif":
                continue
            if filtre == "pasif" and st != "Pasif":
                continue
            if filtre == "son7":
                kontrol_tarihi = self._kontrol_tarihi(r)
                if kontrol_tarihi is None or not (bugun - timedelta(days=6) <= kontrol_tarihi <= bugun):
                    continue
            if filtre == "eski15":
                kontrol_tarihi = self._kontrol_tarihi(r)
                if kontrol_tarihi is None or (bugun - kontrol_tarihi).days <= 15:
                    continue
            if filtre == "bagli" and not ids:
                continue
            islem = f"{r.get('islem_turu') or ''} {r.get('islem_tarihi') or ''}".strip()
            hucreler = [
                r.get("il", ""), r.get("ilce", ""), r.get("mahalle", ""), r.get("ada", ""), r.get("parsel", ""),
                ", ".join(f"#{k}" for k in ids), st, r.get("alan", "") or "", r.get("nitelik", "") or "",
                (r.get("yeni_parseller") or "").replace("; ", ", "), islem, son_kontrol_bicim(r.get("updated"))
            ]
            if aranan and aranan not in katla(" ".join(str(x or "") for x in hucreler)):
                continue
            satirlar.append((i, st, hucreler))
        self.model.yukle(satirlar)
        self.gizli_sayi = gizli
        if hasattr(self, "parsel_sayac_etiketleri"):
            temel = [r for r in self.rows if goster or not self.kapali_mi(r)]
            sayilar = {
                "toplam": len(temel),
                "aktif": sum(1 for r in temel if (r.get("status") or "Bekliyor") == "Aktif"),
                "pasif": sum(1 for r in temel if (r.get("status") or "Bekliyor") == "Pasif"),
                "bekleyen": sum(1 for r in temel if (r.get("status") or "Bekliyor") in ("Bekliyor", "Belirsiz", "Hata")),
                "gorunen": len(satirlar),
            }
            for anahtar, sayi in sayilar.items():
                etiket = self.parsel_sayac_etiketleri.get(anahtar)
                if etiket:
                    baslik = {"toplam": "Toplam", "aktif": "Aktif", "pasif": "Pasif",
                              "bekleyen": "Bekleyen", "gorunen": "Listelenen"}[anahtar]
                    etiket.setText(f"{baslik}: {sayi}")
        if hasattr(self, "parsel_panel"):
            self.parsel_panel_guncelle()

    def ilgili_parseller(self, row):
        """Bu parsele bağlı iş kayıtlarında yazılı TÜM parseller (sorgulanan hariç): '727/2-3' -> ['727/3']."""
        kok = parsel_kimligi(row.get("ada"), row.get("parsel"))
        con = db()
        metinler = [r[0] for r in con.execute(
            "SELECT kaynak_metin FROM is_parsel_bag WHERE il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?",
            satir_anahtari(row))]
        con.close()
        out = []
        for metin in metinler:
            for ada, parsel in parselleri_coz(metin):
                no = parsel_kimligi(ada, parsel)
                if no and no != kok and no not in out:
                    out.append(no)
        return out


    def elle_ekle_degis(self, ac, animasyon=True, kaydet=True):
        """Elle parsel ekleme formunu QPropertyAnimation ile açar/kapatır; formdaki kutular ve 'Listeye ekle' işlevi değişmez."""
        form = self.elle_ekle_form
        self.elle_ekle_dugme.blockSignals(True)
        self.elle_ekle_dugme.setChecked(bool(ac))
        self.elle_ekle_dugme.blockSignals(False)
        self.elle_ekle_dugme.setText("－ Elle parsel ekle" if ac else "＋ Elle parsel ekle")
        if kaydet:
            ayar_yaz("v3_elle_ekle_acik", "1" if ac else "0")
        eski = getattr(self, "_elle_anim", None)
        if eski is not None:
            eski.stop()
        SINIRSIZ = 16777215
        if not animasyon or not self.isVisible():
            form.setMaximumHeight(SINIRSIZ)
            form.setVisible(bool(ac))
            return
        an = QPropertyAnimation(form, b"maximumHeight", self)
        an.setDuration(200)
        an.setEasingCurve(QEasingCurve.Type.OutCubic)
        if ac:
            form.setMaximumHeight(0)
            form.setVisible(True)
            an.setStartValue(0)
            an.setEndValue(max(form.sizeHint().height(), 90))
            an.finished.connect(lambda: form.setMaximumHeight(SINIRSIZ))
        else:
            an.setStartValue(form.height())
            an.setEndValue(0)
            def kapandi():
                form.setVisible(False)
                form.setMaximumHeight(SINIRSIZ)
            an.finished.connect(kapandi)
        self._elle_anim = an
        an.start()

    def parsel_panel_gorunurlugu(self, gorunur):
        """Panel kapanınca tabloyu kalan alanın tamamına yayar."""
        self.parsel_panel.setVisible(gorunur)
        self.parsel_panel_toggle.setText("Bilgi panelini gizle" if gorunur else "Bilgi panelini göster")
        self.parsel_splitter.setCollapsible(1, True)

        def genisligi_uygula():
            toplam = max(self.parsel_splitter.width(), 600)
            if gorunur:
                panel = min(340, max(270, int(toplam * 0.23)))
                self.parsel_splitter.setSizes([toplam - panel, panel])
            else:
                self.parsel_splitter.setSizes([toplam, 0])
            self.tree.horizontalHeader().setStretchLastSection(True)
            self.tree.updateGeometry()
            self.parsel_splitter.updateGeometry()

        # Qt yerleşimi tamamlandıktan sonra gerçek splitter genişliğini uygula.
        QTimer.singleShot(0, genisligi_uygula)

    def parsel_panel_guncelle(self, current=None, previous=None):
        """Seçili satırın özetini tablo yanında gösterir; TKGM'ye yeni istek göndermez."""
        if current is None or not current.isValid():
            sec = self.secili_indeksler()
            idx = sec[0] if sec else None
        else:
            idx = current.data(Qt.ItemDataRole.UserRole)
        if idx is None or not isinstance(idx, int) or not (0 <= idx < len(self.rows)):
            self.panel_baslik.setText("Parsel Detayı")
            self.panel_durum.setText("Listeden bir parsel seçin")
            self.panel_durum.setStyleSheet("font-weight:700;padding:7px;")
            self.panel_metin.setText("Seçilen parselin bilgileri burada gösterilir.")
            self.panel_zincir.setText("")
            self.panel_detay_btn.setEnabled(False)
            self.panel_kopya_btn.setEnabled(False)
            return
        row = self.rows[idx]
        no = parsel_kimligi(row.get("ada"), row.get("parsel"))
        baslik = f"{row.get('ada')} ada {row.get('parsel')} parsel" if str(row.get("ada") or "").strip() not in ("", "0") else f"{row.get('parsel')} parsel"
        self.panel_baslik.setText(baslik)
        durum = row.get("status") or "Bekliyor"
        renk, yazi = self.pal["mesaj"].get(durum, self.pal["mesaj"]["Bekliyor"])
        self.panel_durum.setText(durum.upper())
        self.panel_durum.setStyleSheet(f"background:{renk};color:{yazi};font-weight:700;padding:7px;border-radius:5px;")
        baglar = self.baglar.get(satir_anahtari(row), [])
        alanlar = [
            ("İl / İlçe", f"{row.get('il') or '-'} / {row.get('ilce') or '-'}"),
            ("Mahalle", row.get("mahalle") or "-"),
            ("Parsel no", no or "-"),
            ("Alan", (str(row.get("alan")) + " m²") if row.get("alan") else "-"),
            ("Nitelik", row.get("nitelik") or "-"),
            ("Son kontrol", son_kontrol_bicim(row.get("updated")) or "-"),
            ("TKGM mahalle", row.get("tkgm_mahalle") or "-"),
            ("Bağlı iş kayıtları", ", ".join("#" + str(x) for x in baglar) if baglar else "İş kaydı bağlantısı yok"),
        ]
        if durum == "Pasif":
            alanlar.extend([
                ("Pasife alınma", row.get("pasif_mesaj") or "Pasif"),
                ("İşlem", " ".join(x for x in (row.get("islem_turu"), row.get("islem_tarihi")) if x) or "-"),
                ("Yeni parseller", (row.get("yeni_parseller") or "").replace("; ", ", ") or "-"),
            ])
        metin = "<br>".join(f"<b>{html.escape(k)}:</b> {html.escape(str(v))}" for k, v in alanlar)
        self.panel_metin.setText(metin)
        try:
            zincir = json.loads(row.get("devam_parseller") or "[]")
        except (TypeError, ValueError):
            zincir = []
        sonlar = [f"{p.get('ada','')}/{p.get('parsel','')} ({p.get('durum','')})" for p in zincir if p.get("parsel")]
        if sonlar:
            self.panel_zincir.setText("<b>Hareket zinciri</b><br>" + html.escape("  →  ".join(sonlar)))
        elif row.get("yeni_parseller"):
            self.panel_zincir.setText("<b>Yeni parseller</b><br>" + html.escape(row.get("yeni_parseller", "").replace("; ", ", ")))
        else:
            self.panel_zincir.setText("Bu parsel için kayıtlı hareket zinciri yok.")
        self.panel_detay_btn.setEnabled(True)
        self.panel_kopya_btn.setEnabled(True)

    def parsel_bilgisini_kopyala(self):
        sec = self.secili_indeksler()
        if not sec:
            return
        row = self.rows[sec[0]]
        no = parsel_kimligi(row.get("ada"), row.get("parsel"))
        metin = f"{row.get('il','')} / {row.get('ilce','')} / {row.get('mahalle','')} / {no}"
        QGuiApplication.clipboard().setText(metin)

    def secili_satirlari_kopyala(self):
        """Seçili parselleri Excel'e doğrudan yapıştırılabilecek sekme ayrımlı biçimde panoya alır."""
        sec = self.secili_indeksler()
        if not sec:
            bilgi(self, "Bilgi", "Önce tablodan bir veya daha fazla parsel seçin.")
            return
        basliklar = ["İl", "İlçe", "Mahalle", "Ada", "Parsel", "Durum", "Alan (m²)",
                     "Nitelik", "İşlem Türü", "İşlem Tarihi", "Yeni Parseller", "Son Kontrol"]
        satirlar = ["\\t".join(basliklar)]
        for i in sec:
            if i < 0 or i >= len(self.rows):
                continue
            r = self.rows[i]
            degerler = [r.get("il"), r.get("ilce"), r.get("mahalle"), r.get("ada"), r.get("parsel"),
                        r.get("status"), r.get("alan"), r.get("nitelik"), r.get("islem_turu"),
                        r.get("islem_tarihi"), (r.get("yeni_parseller") or "").replace("; ", ", "),
                        son_kontrol_bicim(r.get("updated"))]
            satirlar.append("\\t".join(str(v or "").replace("\\t", " ").replace("\\r", " ").replace("\\n", " ") for v in degerler))
        QGuiApplication.clipboard().setText("\\n".join(satirlar))
        self.status.setText(f"{len(satirlar)-1} parsel panoya kopyalandı. Excel'e yapıştırabilirsiniz.")

    def detay_ac(self):
        sec = self.secili_indeksler()
        if sec:
            row = self.rows[sec[0]]
            d = Detay(self, row, self.ilgili_parseller(row))
            d.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
            self._detaylar.append(d)
            d.destroyed.connect(lambda _o=None, x=d: self._detaylar.remove(x) if x in self._detaylar else None)
            d.show()

    def template(self):
        path, _ = QFileDialog.getSaveFileName(self, "Excel şablonu", "Parsel_Sorgu_Sablonu.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Parsel Listesi"
        ws.append(["İl", "İlçe", "Mahalle", "Ada", "Parsel"])
        ws.append(["Bursa", "Mustafakemalpaşa", "Atatürk", "727", "2"])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="244766")
        for col, w in zip("ABCDE", [22, 25, 28, 14, 14]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        wb.save(path)
        bilgi(self, "Tamamlandı", "Excel şablonu oluşturuldu.")

    def import_excel(self):
        path, _ = QFileDialog.getOpenFileName(self, "Excel içe aktar", "", "Excel (*.xlsx *.xlsm)")
        if not path:
            return
        try:
            ws = load_workbook(path, data_only=True).active
            headers = [str(c.value or "").strip().casefold() for c in ws[1]]
            aliases = {"il": ["il", "şehir", "sehir"], "ilce": ["ilçe", "ilce"], "mahalle": ["mahalle", "köy", "koy"],
                       "ada": ["ada", "ada no", "ada no."], "parsel": ["parsel", "parsel no", "parsel no."]}
            idx = {}
            for k, names in aliases.items():
                for j, h in enumerate(headers):
                    if h in names:
                        idx[k] = j
                        break
            if len(idx) != 5:
                raise ValueError("İlk satırda İl, İlçe, Mahalle, Ada ve Parsel sütunları bulunmalı.")
            count = 0
            for vals in ws.iter_rows(min_row=2, values_only=True):
                row = {k: str(vals[j]).strip() if j < len(vals) and vals[j] is not None else "" for k, j in idx.items()}
                if all(row.values()):
                    before = len(self.rows)
                    self.add_row(row)
                    count += len(self.rows) - before
            self.status.set(f"{count} yeni parsel eklendi.")
        except Exception as e:
            hata_kutusu(self, "Excel okunamadı", str(e))

    def delete_selected(self):
        selected = self.secili_indeksler()
        if not selected:
            return
        for i in sorted(selected, reverse=True):
            r = self.rows.pop(i)
            con = db()
            con.execute("DELETE FROM parcels WHERE il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?",
                        (r["il"], r["ilce"], r["mahalle"], r["ada"], r["parsel"]))
            con.execute("DELETE FROM is_parsel_bag WHERE il=? AND ilce=? AND mahalle=? AND ada=? AND parsel=?",
                        (r["il"], r["ilce"], r["mahalle"], r["ada"], r["parsel"]))
            con.commit()
            con.close()
        self.baglar = baglantilari_oku()
        self.refresh()

    def clear_rows(self):
        if self.busy:
            return
        if sor(self, "Onay", "Ekrandaki liste temizlensin mi? Kayıtlı sonuç veritabanı korunur."):
            self.rows = []
            self.refresh()

    # ---- veritabanı
    def save_row(self, r):
        con = db()
        r["updated"] = datetime.now().isoformat(timespec="seconds")
        deger = [r.get(k) for k in SUTUNLAR]
        yer = ",".join("?" * len(SUTUNLAR))
        guncelle = ",".join(f"{k}=excluded.{k}" for k in SUTUNLAR[5:])
        con.execute(f"INSERT INTO parcels({','.join(SUTUNLAR)}) VALUES({yer}) ON CONFLICT(il,ilce,mahalle,ada,parsel) DO UPDATE SET {guncelle}", deger)
        con.commit()
        con.close()

    def load_saved(self):
        self.baglar = baglantilari_oku()
        con = db()
        veri = con.execute(f"SELECT {','.join(SUTUNLAR)} FROM parcels ORDER BY id").fetchall()
        con.close()
        for x in veri:
            r = dict(zip(SUTUNLAR, x))
            if r.get("status") in (None, "", "Başarılı"):  # eski sürümde pasif/aktif ayrımı yoktu: yeniden sorgulanmalı
                r["status"] = "Bekliyor"
            self.rows.append(r)
        self.refresh()

    # ---- sorgulama
    def bekleyenler(self):
        sinir = datetime.now() - timedelta(days=VARSAYILAN_YENILE_GUN)
        out = []
        for r in self.rows:
            ids = self.baglar.get(satir_anahtari(r), [])
            if ids and self.acik_idler is not None and not any(i in self.acik_idler for i in ids):
                continue  # bağlı tüm işler kapanmış (tescillendi/askıda/iptal): günlük limit boşa harcanmasın
            st = r.get("status") or "Bekliyor"
            if st in ("Bekliyor", "Hata", "Belirsiz") or (st == "Aktif" and son_kontrol(r) < sinir):
                out.append(r)  # Pasif olanlar tekrar sorgulanmaz (işlem tamamlanmış)
        return out

    def start_queries(self, secili=False):
        if self.busy:
            return
        if secili:
            pending = [self.rows[i] for i in self.secili_indeksler()]
        else:
            pending = self.bekleyenler()
        if not pending:
            bilgi(self, "Bilgi", "Sorgulanacak parsel yok. (Pasif olanlar ve yakın zamanda kontrol edilen aktif parseller atlanır; "
                                 "belirli satırları sorgulamak için seçip 'Seçili satırları sorgula'ya basın.)")
            return
        kalan = max(limit_degeri() - sayac_oku(), 0)
        if kalan <= 0:
            uyari(self, "Günlük sınır", "Bugünkü istek üst sınırına ulaşıldı. Yarın devam edin ya da sınırı artırın.")
            return
        if not sor(self, "Toplu sorgu", f"{len(pending)} parsel sorgulanacak (bugün kalan istek hakkı: {kalan}). "
                                        "İstekler arası bekleme uygulanır. Başlatılsın mı?"):
            return
        self.busy = True
        self._durdur.clear()
        self.progress.setMaximum(len(pending))
        self.progress.setValue(0)
        self._arka_plan(lambda: self.worker(pending))

    def worker(self, pending):
        sayim = {"Aktif": 0, "Pasif": 0, "Belirsiz": 0, "Hata": 0}
        durdu = ""
        for n, row in enumerate(pending, 1):
            if self._durdur.is_set():
                durdu = "Pencere kapatıldı."
                break
            try:
                self._durum_sig.emit(f"Sorgulanıyor: {row['mahalle']} {row['ada']}/{row['parsel']}")
                query_one(row)
                row.pop("geometry", None)
                # Harita PNG dosyası üretilmez veya diske kaydedilmez.
                sayim[row["status"]] = sayim.get(row["status"], 0) + 1
            except (LimitHatasi, ErisimHatasi) as e:
                durdu = str(e)
                row["detail"] = durdu
                self.save_row(row)
                break
            except Exception as e:
                row["status"] = "Hata"
                row["detail"] = str(e)
                sayim["Hata"] += 1
            self.save_row(row)
            self.takibe_yaz(row)
            self._yenile_sig.emit()
            self._sayac_sig.emit()
            self._ilerleme_sig.emit(n)
            self._durdur.wait(BEKLEME_SN)
        self.busy = False
        ozet = f"Aktif: {sayim['Aktif']} | Pasif: {sayim['Pasif']} | Belirsiz: {sayim['Belirsiz']} | Hatalı: {sayim['Hata']}"
        self._bitti_sig.emit(durdu, ozet)

    def _sorgu_bitti(self, durdu, ozet):
        self.refresh()
        self.sayac_goster()
        self.status.set(("Durduruldu: " + durdu + "  " if durdu else "Tamamlandı. ") + ozet)
        if not self._kapaniyor:
            bilgi(self, "Sorgu bitti", ("DURDURULDU: " + durdu + "\n\n" if durdu else "") + ozet)

    def export_excel(self):
        aktarilacaklar = self.filtrelenmis_satirlar()
        if not aktarilacaklar:
            bilgi(self, "Bilgi", "Mevcut filtre ve arama sonucunda aktarılacak kayıt yok.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Filtrelenen parselleri Excel'e aktar", "Parsel_Sorgu_Sonuclari.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Sorgu Sonuçları"
        ws.append(["İl", "İlçe", "Mahalle", "Ada", "Parsel", "Parsel durumu", "Alan (m²)", "Nitelik", "Pasif ibaresi", "İşlem türü",
                   "İşlem tarihi", "Yeni parseller", "Son kontrol", "Açıklama", "Koordinatlar (Enlem, Boylam)"])
        for r in aktarilacaklar:
            ws.append([r.get("il"), r.get("ilce"), r.get("mahalle"), r.get("ada"), r.get("parsel"), r.get("status"), r.get("alan"),
                       r.get("nitelik"), r.get("pasif_mesaj"), r.get("islem_turu"), r.get("islem_tarihi"),
                       (r.get("yeni_parseller") or "").replace("; ", ", "), son_kontrol_bicim(r.get("updated")),
                       r.get("detail"), r.get("koordinatlar")])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="244766")
            c.alignment = Alignment(wrap_text=True)
        for i, w in enumerate([14, 20, 20, 10, 10, 14, 12, 16, 50, 12, 13, 24, 17, 50, 40], 1):
            ws.column_dimensions[chr(64 + i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        devam_ws = wb.create_sheet("Parsel Hareket Zinciri")
        devam_ws.append(["Kaynak İl", "Kaynak İlçe", "Kaynak Mahalle", "Başlangıç Ada", "Başlangıç Parsel", "İşlem Türü", "İşlem Tarihi", "Alt Ada", "Alt Parsel", "Durum", "Alan (m²)", "Nitelik", "Koordinatlar (Enlem, Boylam)"])
        for kaynak in aktarilacaklar:
            try:
                altlar = json.loads(kaynak.get("devam_parseller") or "[]")
            except (TypeError, ValueError):
                altlar = []
            for alt in altlar:
                devam_ws.append([kaynak.get("il"), kaynak.get("ilce"), kaynak.get("mahalle"), kaynak.get("ada"), kaynak.get("parsel"),
                                 kaynak.get("islem_turu"), kaynak.get("islem_tarihi"), alt.get("ada"), alt.get("parsel"), alt.get("durum"),
                                 alt.get("alan"), alt.get("nitelik"), alt.get("koordinatlar")])
        for c in devam_ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="244766")
            c.alignment = Alignment(wrap_text=True)
        for i, w in enumerate([14, 20, 20, 10, 10, 14, 13, 10, 10, 12, 12, 22, 42], 1):
            devam_ws.column_dimensions[chr(64 + i)].width = w
        devam_ws.freeze_panes = "A2"
        devam_ws.auto_filter.ref = devam_ws.dimensions
        wb.save(path)
        bilgi(self, "Tamamlandı", f"{len(aktarilacaklar)} parsel Excel dosyasına aktarıldı. Hareket zinciri ayrı sayfaya eklendi.")


if __name__ == "__main__":
    qapp = qapp_hazirla()
    pencere = App()
    kod = qapp.exec()
    for _th in list(_ARKA_PLAN):
        _th.wait(30000)
    sys.exit(kod)
