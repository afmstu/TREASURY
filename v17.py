# ===== evds_apko | SÜRÜM v17 | 2026-12-16 =====
"""
EVDS 3 -> Excel güncelleme (APKO)

Kullanım:
    python evds_apko.py            -> tüm sayfaları günceller (Book1.xlsx)
    python evds_apko.py --test     -> sadece bağlantı + ayrıştırma testi
    python evds_apko.py --debug    -> her isteğin URL'sini ve ham yanıtını yazdırır
    python evds_apko.py --kesif    -> anahtar kelimelere göre seri kataloğu çıkarır
    python evds_apko.py --bddk-kesif -> BDDK haftalık bülten sayfasının yapısını çıkarır
Spyder'da: Run > Configuration per file > Command line options kısmına --test vb. yazın.
"""
import os
import sys
import warnings
from datetime import datetime, timedelta

import pandas as pd
import requests

warnings.filterwarnings("ignore")

# ==============================================================================
# 1. AYARLAR
# ==============================================================================
# Anahtar: EVDS_API_KEY veya EVDS_KEY ortam değişkeni ya da doğrudan buraya yazın.
API_KEY = os.environ.get("EVDS_API_KEY") or os.environ.get("EVDS_KEY") or "BURAYA_YENI_ANAHTAR"
EXCEL_DOSYASI = r"C:\Users\mozkoca\Desktop\Book1.xlsx"
KATALOG_DOSYASI = r"C:\Users\mozkoca\Desktop\evds_seri_katalog.xlsx"

BASE_URL = "https://evds3.tcmb.gov.tr/igmevdsms-dis/"
HEADERS = {"key": API_KEY}
DEBUG = "--debug" in sys.argv
SURUM = "2026-12-16 / v17"

# ==============================================================================
# 1b. KURUM PROXY'Sİ (tcmb.gov.tr ve bddk.org.tr için; evds3 doğrudan çalışıyor)
#     Boş bırakılırsa Windows'taki AutoConfigURL (PAC, ör. http://ktproxy:81)
#     okunup içindeki ilk "PROXY host:port" kullanılır. Elle vermek için ör.:
#     DIS_PROXY = "http://ktproxy:8080"
# ==============================================================================
DIS_PROXY = ""
_proxy_onbellek = None


_ca_onbellek = None


def dis_verify():
    """Kurum proxy'si HTTPS'i kendi sertifikasıyla yeniden imzalıyor. Python'un
    sertifika listesine Windows sertifika deposundaki (ROOT + CA) sertifikaları
    ekleyip birleşik bir PEM dosyası oluşturur; doğrulama KAPATILMAZ."""
    global _ca_onbellek
    if _ca_onbellek is not None:
        return _ca_onbellek
    _ca_onbellek = True
    try:
        import ssl, certifi
        pemler = [open(certifi.where(), encoding="utf-8").read()]
        adet = 0
        for depo in ("ROOT", "CA"):
            for sert, kodlama, amac in ssl.enum_certificates(depo):   # yalnızca Windows
                if kodlama == "x509_asn":
                    pemler.append(ssl.DER_cert_to_PEM_cert(sert))
                    adet += 1
        yol = os.path.join(os.path.dirname(os.path.abspath(__file__)), "kurum_ca_paketi.pem")
        with open(yol, "w", encoding="utf-8") as f:
            f.write("\n".join(pemler))
        _ca_onbellek = yol
        print(f"   [BİLGİ] Windows sertifika deposundan {adet} sertifika eklendi.")
    except Exception as e:
        print(f"   [UYARI] Windows sertifikaları okunamadı ({e}); varsayılan sertifikalar kullanılacak.")
    return _ca_onbellek


def dis_proxies():
    """tcmb.gov.tr / bddk.org.tr istekleri için requests 'proxies' sözlüğü."""
    global _proxy_onbellek
    if _proxy_onbellek is not None:
        return _proxy_onbellek
    adres = DIS_PROXY.strip()
    if not adres:
        try:
            import re, winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Internet Settings") as k:
                pac_url = winreg.QueryValueEx(k, "AutoConfigURL")[0]
            pac = requests.get(pac_url, timeout=(5, 15), proxies={"http": None, "https": None}).text
            bulunan = re.findall(r"PROXY\s+([A-Za-z0-9._-]+:\d+)", pac)
            if bulunan:
                adres = "http://" + bulunan[0]
                print(f"   [BİLGİ] PAC ({pac_url}) içinden proxy bulundu: {adres}")
                if DEBUG:
                    print(f"   PAC'teki tüm proxy'ler: {sorted(set(bulunan))}")
            else:
                print(f"   [UYARI] PAC ({pac_url}) okundu ama PROXY satırı bulunamadı.")
        except Exception as e:
            print(f"   [UYARI] Proxy otomatik bulunamadı: {e}")
    _proxy_onbellek = {"http": adres, "https": adres} if adres else {}
    return _proxy_onbellek


# ==============================================================================
# 2. MEVCUT SERİLER
# ==============================================================================
KREDI_MEVDUAT_SERILERI = {
    "TP.KTF10": "Sektör İhtiyaç (TL)",
    "TP.KTF101": "Sektör İhtiyaç (TL) (KMH Dahil)",
    "TP.KTF11": "Sektör Taşıt (TL)",
    "TP.KTF12": "Sektör Konut (TL)",
    "TP.KTF17": "Sektör Ticari (TL)",
    "TP.KTF17.EUR": "Sektör Ticari (EUR)",
    "TP.KTF17.USD": "Sektör Ticari (USD)",
    "TP.KTF171": "Sektör Ticari (TL) (KMH & Kurumsal KK Hariç)",
    "TP.KTF18": "Sektör Tüketici (TL)",
    "TP.KTF181": "Sektör Tüketici (TL) (KMH Dahil)",
    "TP.EUR.MT06": "Sektör Mevduat (EUR) (Toplam)",
    "TP.TRY.MT01": "Sektör Mevduat (TL) (1 Aya Kadar)",
    "TP.TRY.MT02": "Sektör Mevduat (TL) (3 Aya Kadar)",
    "TP.TRY.MT03": "Sektör Mevduat (TL) (6 Aya Kadar)",
    "TP.TRY.MT04": "Sektör Mevduat (TL) (1 Yıla Kadar)",
    "TP.TRY.MT05": "Sektör Mevduat (TL) (1 Yıldan Uzun)",
    "TP.TRY.MT06": "Sektör Mevduat (TL) (Toplam)",
    "TP.USD.MT06": "Sektör Mevduat (USD) (Toplam)",
}

# EVDS 3'te kodu değişen kredi serileri: eski kod -> grup ve seri adı (çalışma anında
# "Kredi Faiz Oranları (Akım)" grubunun seri listesinden yeni kod bulunur).
KREDI_GRUBU = "bie_kt100h"
# Her kredi sütunu, EVDS 3 grubundaki seri ADININ başıyla eşlenir (kodlara güvenilmez:
# ör. EVDS 3'te TP.KTF18 = "Ticari Krediler (Tüzel Kişi KMH ... Hariç)").
KREDI_AD_ESLEME = {
    "Sektör İhtiyaç (TL)": "İhtiyaç Kredisi (TL",
    "Sektör İhtiyaç (TL) (KMH Dahil)": "İhtiyaç Kredisi (KMH Dahil)",
    "Sektör Taşıt (TL)": "Taşıt Kredisi (TL",
    "Sektör Konut (TL)": "Konut Kredisi (TL",
    "Sektör Ticari (TL)": "Ticari Krediler (TL",
    "Sektör Ticari (EUR)": "Ticari Krediler (Euro",
    "Sektör Ticari (USD)": "Ticari Krediler (ABD",
    "Sektör Ticari (TL) (KMH & Kurumsal KK Hariç)": "Ticari Krediler (Tüzel Kişi KMH",
    "Sektör Tüketici (TL)": "Tüketici Kredisi (İhtiyaç",
    "Sektör Tüketici (TL) (KMH Dahil)": "Tüketici Kredisi (KMH Dahil)",
}


ACIK_POZISYON_HAFTALIK = {
    "TP.DOVVARNC.K15": "Toplam Açık Pozisyonlar ( - )",
    "TP.DOVVARNC.K16": "0-1 Ay (Milyon USD)",
    "TP.DOVVARNC.K17": "2-3 Ay (Milyon USD)",
    "TP.DOVVARNC.K18": "4-12 Ay (Milyon USD)",
    "TP.DOVVARNC.K19": "Altın (Milyon USD)",
}

KUR_SERISI = {"TP.DK.USD.A.YTL": "TCMB USD Alış Kur"}

PIYASA_SWAP_SERILERI = {
    "TP.APIFON3": "Net Fonlama*",
    "TP.APIFON4": "A.O.F.M",
    "TP.AOFOBAP": "Gecelik Repo",
    "TP.SWAPTEKTAR.SWAPXSATIMSTOKUSDTUTAR": "Ters Swap Altın**",
    "TP.SWAPTEKTAR.SWAPPSATIMSTOKUSDTUTAR": "Ters Swap Döviz**",
    "TP.TLUZVADDOV.S3": "NDF***",
}

TCMB_FONLAMA_SERILERI = {
    "TP.APIFON1.TOP": "Toplam Fonlama",
    "TP.APIFON2.TOP": "Toplam Sterilizasyon",
    "TP.APIFON3": "Net Fonlama",
    "TP.APIFON4": "A.O.F.M",
}

NUR_VERILERI = {
    "TP.AB.C1": "Altın(Milyon ABD Doları)-Düzey",
    "TP.AB.C2": "Merkez Bankası Brüt Döviz Rezervleri(Milyon ABD Doları)-Düzey",
    "TP.AB.TOPLAM": "AB Toplam (Bin TL)-Düzey",
    "TP.AB.N06": "2A-Net Uluslararası Rezervler (1+2+3)(Bin TL)-Düzey",
    # Kodlar sıradan çıkarıldı (1=N01 ... 2A=N06 doğrulanmış sırayla); geçersizse script uyarır
    "TP.AB.N10": "2A2b-IMF(Bin TL)-Düzey",
    "TP.AB.N13": "2A2c-Diğer Yükümlülükler(Bin TL)-Düzey",
    "TP.BL084": "P32.Bankacılık Sektörü Mevduatı YP(Bin TL)-Düzey",
    "TP.BL085": "P321.Yurt İçi Bankalar YP(Bin TL)-Düzey",   # kod tahmini: geçersizse script uyarır
    "TP.BL087": "P323.Zorunlu Karşılıklar Bloke Hesabı YP(Bin TL)-Düzey",
    "TP.BL088": "P3231.Nakit YP(Bin TL)-Düzey",
    "TP.BL089": "P3232.Altın YP(Bin TL)-Düzey",
    "TP.BL0891": "P3232.Altın (Safi Gram)-Düzey",
}

FON_DETAY_SERILERI = {
    "TP.APIFON1.IHA": "İhale Yoluyla Fonlama (11.25)",
    "TP.APIFON1.KOT.A": "BIST ON Repo/ Kotasyon Repo/PY Repo (12.75-10.25)",
    "TP.APIFON1.KOT.B": "TL Depo (12.75)",
    "TP.APIFON1.KOT.C": "GLP Depo, Repo (%14.25)",
    "TP.APIFON1.KOT.T": "Kotasyon Yoluyla Toplam Fonlama",
    "TP.APIFON1.TOP": "Toplam Fonlama",
    "TP.APIFON4": "Ağırlıklı Fonlama Maliyeti",
}

# ==============================================================================
# 3. YENİ SERİLER
#    [✓] = kod büyük ihtimalle doğru   [?] = önce --kesif ile doğrulayın
# ==============================================================================

# 3a. Kur & Altın (günlük)  [✓]
#     Not: EVDS 3'te TP.DK.USD.A (".YTL" eksiz) çalıştığı doğrulandı. ".YTL"li
#     kodlar reddedilirse script bunları "Geçersiz kodlar" olarak raporlar;
#     o durumda sonlarındaki ".YTL"yi silin.
KUR_ALTIN_SERILERI = {
    "TP.DK.USD.A.YTL": "USD Alış",
    "TP.DK.USD.S.YTL": "USD Satış",
    "TP.DK.EUR.A.YTL": "EUR Alış",
    "TP.DK.EUR.S.YTL": "EUR Satış",
    "TP.MK.KUL.YTL": "Külçe Altın Satış (TL/gr)",
}

# 3a-2. Yurt dışı yerleşikler menkul kıymet portföyü – TÜM seriler (haftalık, milyon USD)
#     EVDS veri grubu: bie_mknethar. Açıklamalar çalışma anında EVDS'ten alınır
#     (seri adları ör. "1.1.1. Hisse Senedi" = stok, "2.1.1. Hisse Senedi" = net değişim).
MENKUL_KIYMET_GRUBU = "bie_mknethar"
MENKUL_KIYMET_KODLARI = [
    "TP.MKNETHAR.M13", "TP.MKNETHAR.M20", "TP.MKNETHAR.M14", "TP.MKNETHAR.M15",
    "TP.MKNETHAR.M1", "TP.MKNETHAR.M2", "TP.MKNETHAR.M18", "TP.MKNETHAR.M17",
    "TP.MKNETHAR.M16", "TP.MKNETHAR.M19", "TP.MKNETHAR.M80", "TP.MKNETHAR.M6",
    "TP.MKNETHAR.M81", "TP.MKNETHAR.M84", "TP.MKNETHAR.M3", "TP.MKNETHAR.M4",
    "TP.MKNETHAR.M5", "TP.MKNETHAR.M85", "TP.MKNETHAR.M9", "TP.MKNETHAR.M10",
    "TP.MKNETHAR.M11", "TP.MKNETHAR.M21", "TP.MKNETHAR.M22", "TP.MKNETHAR.M7",
    "TP.MKNETHAR.M8", "TP.MKNETHAR.M82", "TP.MKNETHAR.M12", "TP.MKNETHAR.M23",
    "TP.MKNETHAR.M83", "TP.MKNETHAR.M24", "TP.MKNETHAR.M25", "TP.MKNETHAR.M26",
]
# EVDS'ten ad alınamazsa kullanılacak, doğrulanmış adlar
MENKUL_KIYMET_BILINEN = {
    "TP.MKNETHAR.M7": "2.1.1. Hisse Senedi (Net Değişim)",
    "TP.MKNETHAR.M8": "2.1.2. DİBS (Kesin Alım) (Net Değişim)",
}

# 3b. Yurt dışı yerleşikler portföy hareketleri (haftalık, milyon USD)  [✓]
PORTFOY_SERILERI = {
    "TP.MKNETHAR.M7": "Hisse Senedi Net Hareketler",
    "TP.MKNETHAR.M8": "DİBS Net Hareketler",
}

# 3c. Enflasyon (aylık)
#     DİKKAT: TP.FG.J0 Ocak 2026'dan sonra güncellenmiyor (baz yılı değişmiş
#     olabilir). EVDS 3'te güncel TÜFE kodunu bulup buraya ekleyin.
ENFLASYON_SERILERI = {
    "TP.FG.J0": "TÜFE (2003=100)",
    "TP.TUFE1YI.T1": "Yİ-ÜFE (2003=100)",
}

# 3d. Para arzı (haftalık, bin TL). EVDS veri grubu: bie_hpbitablo1.
#     Eski TP.PR.ARZ kodları EVDS 3'te veri döndürmüyor; gruptaki TÜM seriler
#     (M1, M2, M3 ve alt kalemleri) kod ve adlarıyla çalışma anında alınır.
PARA_ARZI_GRUBU = "bie_hpbitablo1"
PARA_ARZI_YEDEK_ADLAR = [
    "1.M1", "1.1.Dolaşımdaki Para", "1.2.Vadesiz Mevduat (TL)", "1.2.1.Bankalar",
    "1.2.2.Elektronik Para Kuruluşları", "1.2.3.TCMB", "1.3.Vadesiz Mevduat (YP)",
    "1.3.1.Bankalar", "1.3.2.TCMB", "2.M2", "2.1.Vadeli Mevduat (TL)", "2.1.1.Bankalar",
    "2.1.2.TCMB", "2.2.Vadeli Mevduat (YP)", "2.2.1.Bankalar", "2.2.2.TCMB", "3.M3",
    "3.1.Repo", "3.2.Para Piyasası Fonları", "3.3.İhraç Edilen Menkul Kıymetler",
]

# 3e. Katılma hesabı kâr payı oranları (AKIM, haftalık, ağırlıklı ortalama, %)
#     EVDS veri grubu: bie_mt200h ("Katılma Hesabı Kâr Oranları (Akım)").
#     Gerçek seri kodları ve adları çalışma anında grubun seri listesinden alınır.
KATILMA_GRUBU = "bie_mt200h"
_VADELER = [("1", "1 Aya Kadar Vadeli"), ("6", "3 Aya Kadar Vadeli"),
            ("12", "6 Aya Kadar Vadeli"), ("17", "1 Yıla Kadar Vadeli"),
            ("2128", "1 Yıl ve Daha Uzun Vadeli"), ("30", "Toplam")]
_PB = [("EUR", "Euro"), ("TRY", "TL"), ("USD", "ABD doları")]
# Anahtar: JSON kolon adı (TP_KBH_EUR_1 ...). Değer: EVDS'ten ad gelmezse kullanılacak ad.
KATILMA_KOLONLARI = {
    f"TP_KBH_{pb}_{v}": f"{ad} ({pbad} Katılma Hesapları, Akım, %)"
    for pb, pbad in _PB for v, ad in _VADELER
}

# 3f. BDDK haftalık – katılım bankaları  [?]  --kesif: "katılım bankaları"
KATILIM_HAFTALIK_SERILERI = {
    # "TP.XXX.YYY": "Katılım Bankaları Toplam Krediler",
}

# 3g. DTH – Bankacılık Sektörü Yabancı Para Mevduatı (Yurt İçi Şubeler)
#     Haftalık, milyon ABD doları. EVDS veri grubu: bie_hpbitablo4 (19 seri).
#     Gruptaki TÜM seriler, kodları ve adlarıyla çalışma anında EVDS'ten alınır.
#     Seri listesi alınamazsa aşağıdaki yedek kodlar (TP.HPBITABLO4.1..19, sırayla) denenir.
DTH_GRUBU = "bie_hpbitablo4"
DTH_YEDEK_ADLAR = [
    "1.TOPLAM YP MEVDUAT",
    "1.1.Yurt İçi Yerleşikler",
    "1.1.1.Gerçek Kişiler",
    "1.1.1.a.ABD Doları",
    "1.1.1.b.Euro - ABD Doları Karşılığı",
    "1.1.1.c.Diğer - ABD Doları Karşılığı",
    "1.1.1.d.Kıymetli Maden Depo Hesapları - ABD Doları Karşılığı",
    "1.1.2.Tüzel Kişiler",
    "1.1.2.a.ABD Doları",
    "1.1.2.b.Euro - ABD Doları Karşılığı",
    "1.1.2.c.Diğer - ABD Doları Karşılığı",
    "1.1.2.d.Kıymetli Maden Depo Hesapları - ABD Doları Karşılığı",
    "1.2.Yurt İçi Yerleşik Bankalar",
    "1.3.Yurt Dışı Yerleşikler",
    "1.3.1.ABD Doları",
    "1.3.2.Euro - ABD Doları Karşılığı",
    "1.3.3.Diğer - ABD Doları Karşılığı",
    "1.3.4.Kıymetli Maden Depo Hesapları - ABD Doları Karşılığı",
    "1.4.Yurt Dışı Yerleşik Bankalar",
]
DTH_SERILERI = {}   # çalışma anında doldurulur (dth_serileri)

KESIF_KELIMELERI = [
    "kâr payı", "kar payı", "katılım", "döviz tevdiat",
    "kıymetli maden", "yurt içi yerleşik", "politika faizi",
    "kira sertifika", "zorunlu karşılık", "piyasa katılımcıları",
    "tüketici fiyat",
]

# ==============================================================================
# 4. SAYFA KONFİGÜRASYONU: sayfa adı -> (seri sözlüğü, geriye kaç gün)
# ==============================================================================
SAYFA_KONFIG = {
    "kredi_mevduat": (KREDI_MEVDUAT_SERILERI, 35),
    "acik_pozisyon": (ACIK_POZISYON_HAFTALIK, 400),   # seri AYLIK, ~1 ay gecikmeli
    "acik_pozisyon_haftalik": ({"PDF": "TCMB haftalık URDL tablosu"}, 7),  # EVDS dışı, PDF
    "piyasa_swap": (PIYASA_SWAP_SERILERI, 10),
    "tcmb_fonlama": (TCMB_FONLAMA_SERILERI, 10),
    "NUR": (NUR_VERILERI, 35),
    "FonDetay": (FON_DETAY_SERILERI, 35),
    "kur_altin": (KUR_ALTIN_SERILERI, 10),
    "Portfoy": (PORTFOY_SERILERI, 35),
    "menkul kiymet": ({}, 400),   # seriler çalışma anında doldurulur (menkul_kiymet_seriler)
    "enflasyon": (ENFLASYON_SERILERI, 400),
    "para_arzi": ({}, 400),   # seriler çalışma anında doldurulur (para_arzi_serileri)
    "katilma payi akim": ({}, 400),   # seriler çalışma anında doldurulur (grup_serileri)
    "katilim_haftalik": (KATILIM_HAFTALIK_SERILERI, 35),
    "dth": ({}, 400),   # seriler çalışma anında doldurulur (dth_serileri)
}

# Farklı frekansta seri içeren sayfalar: EVDS toplu istekte hepsini en düşük
# frekansa (ör. aylık) indirger. Bu sayfalarda seriler tek tek çekilip birleştirilir.
TEK_TEK_SAYFALAR = {"kur_altin"}

SABIT_SUTUNLU_SAYFALAR = {"piyasa_swap", "acik_pozisyon", "acik_pozisyon_haftalik"}


def _kolon(kod):
    """EVDS JSON'unda seri kodunun kolon adı: nokta ve tire alt çizgi olur."""
    return kod.replace(".", "_").replace("-", "_")


def _benzersiz(liste):
    return list(dict.fromkeys(liste))


# ==============================================================================
# 5. TARİH AYRIŞTIRMA (pandas sürümünden bağımsız)
#    01-12-2026 (günlük/haftalık), 2026-11 (aylık), 2026-Q3 (çeyreklik),
#    2026 (yıllık), Excel'den gelen 2026-12-01 / datetime değerleri
# ==============================================================================
def _tarih(deger):
    if pd.isna(deger):
        return pd.NaT
    if isinstance(deger, (pd.Timestamp, datetime)):
        return pd.Timestamp(deger)
    s = str(deger).strip()
    if "-Q" in s:
        y, q = s.split("-Q")
        return pd.Timestamp(int(y), int(q) * 3, 1)
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d.%m.%Y", "%Y-%m", "%Y"):
        try:
            return pd.to_datetime(s, format=fmt)
        except ValueError:
            pass
    return pd.to_datetime(s, dayfirst=True, errors="coerce")


def _tarih_sutunu(seri):
    return seri.map(_tarih).dt.strftime("%Y-%m-%d")


# ==============================================================================
# 6. VERİ ÇEKME
# ==============================================================================
def _istek(seri_kodlari, baslangic_str, bitis_str):
    """Başarılıysa items listesi, başarısızsa None döner (nedenini yazdırır)."""
    url = (
        f"{BASE_URL}series={'-'.join(seri_kodlari)}"
        f"&startDate={baslangic_str}&endDate={bitis_str}&type=json"
    )
    try:
        yanit = requests.get(url, headers=HEADERS, timeout=60)
    except requests.RequestException as e:
        print(f"   [HATA] Bağlantı sorunu: {e}")
        return None

    if DEBUG:
        print(f"   URL: {yanit.url}")
        print(f"   {yanit.status_code} {yanit.headers.get('Content-Type')} {yanit.text[:200]}")

    if yanit.status_code != 200:
        if DEBUG or len(seri_kodlari) > 1:
            print(f"   [HTTP {yanit.status_code}] {yanit.text[:120]}")
        return None
    if "json" not in (yanit.headers.get("Content-Type") or ""):
        print(f"   [HATA] JSON yerine başka yanıt geldi: {yanit.text[:120]}")
        return None
    try:
        return yanit.json().get("items", [])
    except ValueError:
        print("   [HATA] Yanıt JSON olarak okunamadı.")
        return None


def _items_df(items, kodlar):
    """items -> Tarih + seri kolonları (TP_X_Y adlarıyla). UNIXTIME, YEARWEEK vb. atılır."""
    df = pd.DataFrame(items)
    if df.empty or "Tarih" not in df.columns:
        return pd.DataFrame()
    kolonlar = ["Tarih"] + [_kolon(k) for k in kodlar if _kolon(k) in df.columns]
    return df[kolonlar]


def evds_veri_cek(seri_sozlugu, baslangic_str, bitis_str, tek_tek=False):
    """Önce toplu çeker; EVDS tek hatalı kod yüzünden isteği reddederse
    (ya da tek_tek=True ise) serileri tek tek çekip birleştirir."""
    if not seri_sozlugu:
        return pd.DataFrame()

    kodlar = list(seri_sozlugu.keys())
    items = None if tek_tek else _istek(kodlar, baslangic_str, bitis_str)

    if items is None:
        if not tek_tek:
            print("   Toplu istek başarısız, seriler tek tek deneniyor...")
        parcalar, hatali = [], []
        for kod in kodlar:
            tek = _istek([kod], baslangic_str, bitis_str)
            if tek is None:
                hatali.append(kod)
                continue
            p = _items_df(tek, [kod])
            if not p.empty and len(p.columns) > 1:
                parcalar.append(p.drop_duplicates("Tarih").set_index("Tarih"))
        if hatali:
            print(f"   [UYARI] Geçersiz/erişilemeyen kodlar: {', '.join(hatali)}")
        if not parcalar:
            return pd.DataFrame()
        df = pd.concat(parcalar, axis=1).reset_index()
    else:
        df = _items_df(items, kodlar)
        if df.empty:
            return pd.DataFrame()
        eksik = [k for k in kodlar if _kolon(k) not in df.columns]
        if eksik:
            print(f"   [UYARI] Yanıtta olmayan seriler: {', '.join(eksik)}")

    df = df.rename(columns={_kolon(k): v for k, v in seri_sozlugu.items()})
    df = df.loc[:, ~df.columns.duplicated()]
    df["Tarih"] = _tarih_sutunu(df["Tarih"])
    df = df.dropna(subset=["Tarih"])

    veri_sutunlari = [c for c in df.columns if c != "Tarih"]
    for col in veri_sutunlari:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    if not veri_sutunlari:
        return pd.DataFrame()
    return df.dropna(subset=veri_sutunlari, how="all").reset_index(drop=True)


def acik_pozisyon_cek(baslangic_str, bitis_str):
    df_poz = evds_veri_cek(ACIK_POZISYON_HAFTALIK, baslangic_str, bitis_str)
    if df_poz.empty:
        return pd.DataFrame()
    # Seri aylık (Tarih = ayın 1'i) ama veri ay sonu itibarıyla -> ay sonundaki
    # (ya da ondan önceki son iş günündeki) TCMB USD alış kuru kullanılır.
    df_kur = evds_veri_cek(KUR_SERISI, baslangic_str, bitis_str)
    if df_kur.empty:
        df_poz["TCMB USD Alış Kur"] = pd.NA
        return df_poz
    poz = df_poz.copy()
    poz["_ay_sonu"] = pd.to_datetime(poz["Tarih"]) + pd.offsets.MonthEnd(0)
    kur = df_kur.copy()
    kur["_kur_tarih"] = pd.to_datetime(kur["Tarih"])
    kur = kur.drop(columns="Tarih").dropna().sort_values("_kur_tarih")
    poz = pd.merge_asof(poz.sort_values("_ay_sonu"), kur,
                        left_on="_ay_sonu", right_on="_kur_tarih", direction="backward")
    return poz.drop(columns=["_ay_sonu", "_kur_tarih"])


# ==============================================================================
# 6b. HAFTALIK AÇIK POZİSYON (EVDS'te yok -> TCMB'nin haftalık PDF tablosundan)
#     EVDS 3'te "Uluslararası Rezervler ve Döviz Likiditesi Tablosu" sadece AYLIK.
#     Haftalık tablo yalnızca PDF olarak yayımlanıyor; bu fonksiyon en güncel
#     haftalık PDF'i indirip II.2 (forward/swap) "Açık pozisyonlar (-)" satırını okur.
#     Her çalıştırmada son hafta eklenir; geçmiş Excel'de birikir.
#     Gerekli paket: pip install pypdf
# ==============================================================================
URDL_HAFTALIK_PDF = ("https://www.tcmb.gov.tr/wps/wcm/connect/"
                     "cc755e33-b5c0-4632-bfe4-2434d35da011/RT{tarih}TR.pdf?MOD=AJPERES")
HAFTALIK_POZ_SUTUNLARI = ["Toplam Açık Pozisyonlar ( - )", "0-1 Ay (Milyon USD)",
                          "2-3 Ay (Milyon USD)", "4-12 Ay (Milyon USD)"]


def _tr_sayi(s):
    return float(s.replace(".", "").replace(",", "."))


def _pdf_metin_stdlib(pdf):
    """pypdf olmadan PDF'ten metin çıkarır (yalnızca Python standart kütüphanesi: re, zlib).
    FlateDecode akışlarını açar, ToUnicode CMap'lerini okur, Tj/TJ/'/" operatörlerindeki
    metni sırayla birleştirir. Basit tablo PDF'leri (TCMB URDL) için yeterlidir."""
    import re, zlib
    nesneler = re.findall(rb"\d+\s+\d+\s+obj(.*?)endobj", pdf, re.S)

    def akis(govde):
        m = re.search(rb"stream\r?\n(.*?)endstream", govde, re.S)
        if not m:
            return None
        veri = m.group(1).rstrip(b"\r\n")
        sozluk = govde[:m.start()]
        if b"ASCII85Decode" in sozluk:
            import base64
            try:
                ham = veri.strip()
                ham = ham[2:] if ham.startswith(b"<~") else ham
                ham = ham[:-2] if ham.endswith(b"~>") else ham
                veri = base64.a85decode(re.sub(rb"\s", b"", ham))
            except ValueError:
                return None
        if b"FlateDecode" in sozluk:
            try:
                return zlib.decompress(veri)
            except zlib.error:
                try:
                    return zlib.decompressobj().decompress(veri)
                except zlib.error:
                    return None
        return veri

    akislar = [a for a in (akis(g) for g in nesneler) if a]

    # ToUnicode eşlemeleri (tüm fontlar birleşik)
    cmap, kod_uzunluk = {}, {}
    def hx(t):
        return bytes.fromhex(t.decode())
    for a in akislar:
        if b"begincmap" not in a:
            continue
        for blok in re.findall(rb"beginbfchar(.*?)endbfchar", a, re.S):
            for src, dst in re.findall(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blok):
                cmap[hx(src)] = hx(dst).decode("utf-16-be", "ignore")
                kod_uzunluk[len(hx(src))] = kod_uzunluk.get(len(hx(src)), 0) + 1
        for blok in re.findall(rb"beginbfrange(.*?)endbfrange", a, re.S):
            for lo, hi, dst in re.findall(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blok):
                n, b0 = len(hx(lo)), int(lo, 16)
                d0 = int(dst, 16)
                for k in range(int(hi, 16) - b0 + 1):
                    cmap[(b0 + k).to_bytes(n, "big")] = chr(d0 + k)
                kod_uzunluk[n] = kod_uzunluk.get(n, 0) + 1
    n_kod = max(kod_uzunluk, key=kod_uzunluk.get) if kod_uzunluk else 1

    def coz(b):
        if cmap:
            out, i = [], 0
            while i < len(b):
                parca = b[i:i + n_kod]
                if parca in cmap:
                    out.append(cmap[parca]); i += n_kod
                elif b[i:i + 1] in cmap:
                    out.append(cmap[b[i:i + 1]]); i += 1
                else:
                    out.append(b[i:i + 1].decode("cp1254", "ignore")); i += 1
            return "".join(out)
        return b.decode("cp1254", "ignore")

    def literal(ham):
        kacis = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f",
                 b"(": b"(", b")": b")", b"\\": b"\\"}
        out, i = bytearray(), 0
        while i < len(ham):
            c = ham[i:i + 1]
            if c == b"\\" and i + 1 < len(ham):
                nx = ham[i + 1:i + 2]
                if nx in kacis:
                    out += kacis[nx]; i += 2; continue
                m = re.match(rb"[0-7]{1,3}", ham[i + 1:i + 4])
                if m:
                    out.append(int(m.group(0), 8) & 0xFF); i += 1 + len(m.group(0)); continue
                i += 2; continue
            out += c; i += 1
        return bytes(out)

    belirtec = re.compile(rb"\((?:\\.|[^\\)])*\)|<[0-9A-Fa-f\s]*>|\[|\]|-?\d*\.?\d+|/[^\s/\[\]()<>]+|[A-Za-z'\"*]+")
    parcalar = []
    for a in akislar:
        if b"BT" not in a or (b"Tj" not in a and b"TJ" not in a):
            continue
        yigin, dizi = [], None
        for t in belirtec.findall(a):
            if t == b"[":
                dizi = []
            elif t == b"]":
                yigin.append(dizi); dizi = None
            elif t.startswith(b"("):
                (dizi if dizi is not None else yigin).append(coz(literal(t[1:-1])))
            elif t.startswith(b"<") and not t.startswith(b"<<"):
                h = re.sub(rb"\s", b"", t[1:-1])
                (dizi if dizi is not None else yigin).append(coz(bytes.fromhex(h.decode() + ("0" if len(h) % 2 else ""))))
            elif re.fullmatch(rb"-?\d*\.?\d+", t):
                if dizi is not None and float(t) < -250:
                    dizi.append(" ")
                else:
                    yigin.append(t)
            elif t in (b"Tj", b"'", b'"'):
                metin = next((x for x in reversed(yigin) if isinstance(x, str)), "")
                parcalar.append(metin + " ")
                yigin = []
            elif t == b"TJ":
                d = next((x for x in reversed(yigin) if isinstance(x, list)), [])
                parcalar.append("".join(x for x in d if isinstance(x, str)) + " ")
                yigin = []
            elif t in (b"Td", b"TD", b"T*", b"ET", b"Tm"):
                parcalar.append("\n" if t in (b"T*", b"ET") else " ")
                yigin = []
            else:
                yigin = [] if t.isalpha() and t not in (b"Tf",) else yigin
    return " ".join("".join(parcalar).split(" "))


def _urdl_pdfleri():
    """[(metin, kaynak)]: internetten en güncel haftalık PDF (proxy ile) + İndirilenler'deki RT*TR.pdf.
    pypdf varsa onu, yoksa standart kütüphaneyle yazılmış okuyucuyu kullanır."""
    import io, glob
    try:
        from pypdf import PdfReader
        def oku(b):
            return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(b)).pages)
    except ImportError:
        oku = _pdf_metin_stdlib
    sonuc = []
    gun = datetime.today()
    gun -= timedelta(days=(gun.weekday() - 4) % 7)
    for _ in range(2):
        url = URDL_HAFTALIK_PDF.format(tarih=gun.strftime("%Y%m%d"))
        try:
            r = requests.get(url, timeout=(15, 60), proxies=dis_proxies(), verify=dis_verify())
            if DEBUG:
                print(f"   PDF {r.status_code} {url}")
            if r.status_code == 200 and r.content[:4] == b"%PDF":
                sonuc.append((oku(r.content), "internet"))
                break
        except requests.RequestException:
            break
        gun -= timedelta(days=7)
    for yol in sorted(glob.glob(os.path.join(URDL_KLASOR, "RT*TR*.pdf"))):
        try:
            with open(yol, "rb") as f:
                sonuc.append((oku(f.read()), yol))
        except Exception as e:
            print(f"   [UYARI] {yol} okunamadı: {e}")
    return sonuc


def _urdl_pdf_vadeler(metin, kaynak=""):
    """PDF metninden II.2 'Açık pozisyonlar (-)' satırının 4 değeri (toplam, 1 aya kadar,
    1-3 ay, 3 ay-1 yıl) ve tablo tarihi. Döner: (Timestamp, [4 sayı]) ya da (None, None)."""
    import re
    duz = _tr_kucuk(metin)
    sayi = r"(-?\d{1,3}(?:\.\d{3})*|0)"
    # 'Açık' kelimesi bazı fontlarda bozuk çıkabildiği için '(-)' işaretli 'pozisyonlar' aranır
    m = re.search(r"pozisyonlar\s*\(\s*[-–]\s*\)\s*" + r"\s+".join([sayi] * 4), duz)
    tarihler = [datetime.strptime(t, "%d.%m.%Y") for t in re.findall(r"\b(\d{2}\.\d{2}\.\d{4})\b", metin)]
    tarihler = [t for t in tarihler if t <= datetime.today()]
    if not m or not tarihler:
        ad = f"urdl_pdf_metin_{len(metin)}.txt"
        with open(ad, "w", encoding="utf-8") as f:
            f.write(metin)
        print(f"   [UYARI] PDF ({kaynak}): açık pozisyon satırı/tarih bulunamadı; metin {ad} dosyasına yazıldı.")
        return None, None
    if DEBUG:
        bas = max(0, m.start() - 600)
        print("   [DEBUG] PDF II. bölüm metni:\n      " + metin[bas:m.end() + 600].replace("\n", "\n      "))
    degerler = [_tr_sayi(x) for x in m.groups()]
    # Altın sütunu = II.3 'Diğer' satırının Toplam'ı (APKO Swap(URDL): Toplam = vadeler + Altın;
    # 04.12.2026: 3. Diğer = 1.572). Dipnot rakamı ('Diğer 3') metne karışabilir: 5 sayı varsa ilki atılır.
    altin = None
    m2 = re.search(r"\b3\s*\.\s*di.{0,6}?er\s*((?:-?\d{1,3}(?:\.\d{3})*\s+){3,4}-?\d{1,3}(?:\.\d{3})*)",
                   duz[m.end():])
    if m2:
        sayilar = m2.group(1).split()
        if len(sayilar) == 5:
            sayilar = sayilar[1:]
        altin = _tr_sayi(sayilar[0])
    else:
        print(f"   [UYARI] PDF ({kaynak}): '3. Diğer' (Altın) satırı bulunamadı; --debug ile metni gönderin.")
    return pd.Timestamp(max(tarihler)), degerler + [altin]


# Kurum ağı tcmb.gov.tr'ye erişimi engelliyorsa: ZIP'i tarayıcıyla bu klasöre indirin,
# script en yeni URDL_*.zip dosyasını buradan okur.
URDL_KLASOR = os.path.join(os.path.expanduser("~"), "Downloads")

URDL_SAYFA = ("https://www.tcmb.gov.tr/wps/wcm/connect/TR/TCMB+TR/Main+Menu/Istatistikler/"
              "Odemeler+Dengesi+ve+Ilgili+Istatistikler/Uluslararasi+Rezervler+ve+Doviz+Likiditesi")
URDL_HAFTALIK_ZIP = ("https://www.tcmb.gov.tr/wps/wcm/connect/"
                     "56d7f52a-27b1-43d7-989f-a105ee5fdd9d/URDL_{tarih}.zip?MOD=AJPERES")


def _urdl_ziplari():
    """[(zip_bytes, tarih, kaynak)] listesi: internetten en güncel ZIP (proxy ile)
    + İndirilenler klasöründeki TÜM URDL_YYYYMMDD.zip dosyaları (geçmiş haftalar)."""
    import re, glob
    sonuc = []

    # 1) İnternet (kurum proxy'si üzerinden; erişilemezse hızlıca geçer)
    adaylar = []
    try:
        r = requests.get(URDL_SAYFA, timeout=(15, 30), proxies=dis_proxies(), verify=dis_verify())
        for yol, t in re.findall(r'(/wps/wcm/connect/[^"\'\s]*?URDL_(\d{8})\.zip[^"\'\s]*)', r.text):
            adaylar.append(("https://www.tcmb.gov.tr" + yol.replace("&amp;", "&"), t))
    except requests.RequestException:
        print("   [BİLGİ] TCMB rezerv sayfası açılamadı; ZIP doğrudan adresinden deneniyor.")
    gun = datetime.today()
    gun -= timedelta(days=(gun.weekday() - 4) % 7)
    for _ in range(3):
        adaylar.append((URDL_HAFTALIK_ZIP.format(tarih=gun.strftime("%Y%m%d")), gun.strftime("%Y%m%d")))
        gun -= timedelta(days=7)
    zaman_asimi = 0
    for url, t in adaylar:
        if zaman_asimi >= 2:          # site cevap vermiyorsa uzun süre beklemeyelim
            print(f"   [BİLGİ] tcmb.gov.tr cevap vermiyor; {URDL_KLASOR} klasöründeki ZIP'ler kullanılacak.")
            break
        try:
            r = requests.get(url, timeout=(15, 60), proxies=dis_proxies(), verify=dis_verify())
            if DEBUG:
                print(f"   ZIP {r.status_code} {url}")
            if r.status_code == 200 and r.content[:2] == b"PK":
                sonuc.append((r.content, datetime.strptime(t, "%Y%m%d"), "internet"))
                print(f"   ZIP internetten indirildi (URDL_{t}).")
                break
        except requests.RequestException:
            zaman_asimi += 1

    # 2) Yerel klasördeki tüm URDL_*.zip dosyaları
    for yol in sorted(glob.glob(os.path.join(URDL_KLASOR, "URDL_*.zip"))):
        m = re.search(r"URDL_(\d{8})", os.path.basename(yol))
        if m:
            with open(yol, "rb") as f:
                sonuc.append((f.read(), datetime.strptime(m.group(1), "%Y%m%d"), yol))
    return sonuc


def _tr_kucuk(metin):
    """Türkçe harfleri sadeleştirip küçültür: 'AÇIK POZİSYONLAR' -> 'acik pozisyonlar'."""
    tablo = str.maketrans("İIıÇçŞşĞğÜüÖö", "iiiccssgguuoo")
    return " ".join(str(metin).translate(tablo).lower().split())


def _sayi_mi(h):
    import re
    if isinstance(h, bool):
        return None
    if isinstance(h, (int, float)) and not pd.isna(h):
        return float(h)
    if isinstance(h, str):
        t = h.strip().replace("\u2212", "-").replace("–", "-")
        if t in ("-", "–"):
            return 0.0
        if re.fullmatch(r"\(?-?[\d.,]+\)?", t):
            neg = t.startswith("(") and t.endswith(")")
            v = _tr_sayi(t.strip("()"))
            return -v if neg else v
    return None


def _hucre_tarih(h):
    """Excel hücresini tarihe çevirir (datetime, '27.11.2026', '27/11/2026', '27 Kasım 2026')."""
    import re
    if isinstance(h, datetime):
        return pd.Timestamp(h).normalize()
    if not isinstance(h, str):
        return None
    t = h.strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%y"):
        try:
            return pd.Timestamp(datetime.strptime(t[:10], fmt))
        except ValueError:
            pass
    m = re.search(r"(\d{1,2})\s+([A-Za-zÇçĞğİıÖöŞşÜü]+)\s+(\d{4})", t)
    if m and _tr_kucuk(m.group(2)) in _AYLAR:
        return pd.Timestamp(int(m.group(3)), _AYLAR[_tr_kucuk(m.group(2))], int(m.group(1)))
    return None


def _urdl_zipten_satir(zip_bytes, etiket="", dosya_tarihi=None):
    """ZIP'teki Excel'de 'II.2.a Açık pozisyonlar ( - )' satırını bulur.
    Bu satırdaki sayılar VADE DİLİMİ DEĞİL, farklı tarihlerin TOPLAM değerleridir;
    tarihler üstteki başlık satırından okunur. Döner: ({Timestamp: toplam}, dosya_adı)."""
    import io, zipfile
    tani = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as z:
        tani.append("ZIP içeriği: " + ", ".join(z.namelist()))
        for ad in z.namelist():
            uz = ad.lower().rsplit(".", 1)[-1]
            veri = z.read(ad)
            try:
                if uz in ("xlsx", "xlsm"):
                    from openpyxl import load_workbook
                    wb = load_workbook(io.BytesIO(veri), read_only=True, data_only=True)
                    sayfalar = {ws.title: [list(r) for r in ws.iter_rows(values_only=True)]
                                for ws in wb.worksheets}
                elif uz == "xls":
                    sayfalar = {k: v.values.tolist() for k, v in pd.read_excel(
                        io.BytesIO(veri), sheet_name=None, header=None, dtype=object).items()}
                else:
                    continue
            except Exception as e:
                tani.append(f"{ad} okunamadı: {e}")
                continue
            for sayfa_adi, satirlar in sayfalar.items():
                tani.append(f"--- {ad} / {sayfa_adi}: {len(satirlar)} satır")
                for i, hucreler in enumerate(satirlar):
                    etiket_i = next((j for j, h in enumerate(hucreler) if isinstance(h, str)
                                     and "acik pozisyon" in _tr_kucuk(h)), None)
                    if etiket_i is None or "( - )" not in hucreler[etiket_i].replace("(-)", "( - )"):
                        continue
                    sutunlar = [(j, _sayi_mi(h)) for j, h in enumerate(hucreler) if j > etiket_i]
                    sutunlar = [(j, v) for j, v in sutunlar if v is not None]
                    # Başlık: yukarıda, bu sütunlarda tarih olan en yakın satır
                    tarihler = {}
                    for k in range(i - 1, -1, -1):
                        bulunan = {j: _hucre_tarih(satirlar[k][j]) for j, _ in sutunlar
                                   if j < len(satirlar[k])}
                        bulunan = {j: t for j, t in bulunan.items() if t is not None}
                        # 'Kasım 2026' gibi ay etiketli sütun aylık değerdir; haftalık seriye alınmaz
                        if bulunan and len(bulunan) >= len(sutunlar) - 1:
                            tarihler = bulunan
                            tani.append(f"başlık satırı {k}: " + ", ".join(
                                f"{t:%d.%m.%Y}" for t in bulunan.values()))
                            break
                    tani.append(f"satır {i}: " + " | ".join(str(h) for h in hucreler))
                    if tarihler:
                        return {tarihler[j]: v for j, v in sutunlar if j in tarihler}, ad
                    if dosya_tarihi is not None and sutunlar:
                        tani.append("başlıkta tarih bulunamadı; son sütun dosya tarihine yazıldı")
                        if DEBUG:
                            print(f"   [DEBUG] {ad} ilk satırlar (başlık tarihleri bulunamadı):")
                            for k in range(min(i, 10)):
                                print("      ", " | ".join(str(h) for h in satirlar[k]))
                        return {pd.Timestamp(dosya_tarihi): sutunlar[-1][1]}, ad
    yol = f"urdl_tani_{etiket or 'zip'}.txt"
    with open(yol, "w", encoding="utf-8") as f:
        f.write("\n".join(tani))
    print(f"   [BİLGİ] ZIP içeriği özeti {yol} dosyasına yazıldı.")
    return None, None


def haftalik_acik_pozisyon_cek():
    import re
    satirlar = {}

    # 1) ZIP'ler (Excel): her dosya birkaç tarihin TOPLAM açık pozisyonunu verir
    #    (vade dilimleri ZIP'te yok; yalnızca PDF'te var)
    for zip_bytes, zip_tarih, kaynak in _urdl_ziplari():
        degerler, dosya = _urdl_zipten_satir(zip_bytes, etiket=zip_tarih.strftime("%Y%m%d"),
                                             dosya_tarihi=zip_tarih)
        if not degerler:
            print(f"   [UYARI] {kaynak}: açık pozisyon satırı bulunamadı.")
            continue
        for t, v in degerler.items():
            satirlar[t.strftime("%Y-%m-%d")] = {HAFTALIK_POZ_SUTUNLARI[0]: v}
        if DEBUG:
            print(f"   {kaynak}: " + ", ".join(f"{t:%d.%m.%Y}={v:,.0f}" for t, v in degerler.items()))
    if satirlar:
        print(f"   Haftalık açık pozisyon (toplam) {len(satirlar)} tarih için ZIP'ten okundu "
              f"({min(satirlar)} – {max(satirlar)}).")

    # 2) PDF: vade kırılımı (1 aya kadar / 1-3 ay / 3 ay-1 yıl) yalnızca PDF'te var
    for metin, kaynak in _urdl_pdfleri():
        tarih, degerler = _urdl_pdf_vadeler(metin, kaynak)
        if tarih is None:
            continue
        t = tarih.strftime("%Y-%m-%d")
        satir = satirlar.setdefault(t, {})
        satir.update(dict(zip(HAFTALIK_POZ_SUTUNLARI, degerler[:4])))
        if degerler[4] is not None:
            satir["Altın (Milyon USD)"] = degerler[4]
        print(f"   PDF'ten vade kırılımı okundu ({tarih:%d.%m.%Y}, {'internet' if kaynak == 'internet' else os.path.basename(kaynak)}).")
    if not satirlar:
        return pd.DataFrame()

    df = pd.DataFrame([{"Tarih": t, **v} for t, v in sorted(satirlar.items())])

    # Her tarih için o gün (ya da önceki son iş günü) TCMB USD alış kuru
    ilk, son = pd.Timestamp(df["Tarih"].min()), pd.Timestamp(df["Tarih"].max())
    df_kur = evds_veri_cek(KUR_SERISI, (ilk - timedelta(days=10)).strftime("%d-%m-%Y"),
                           son.strftime("%d-%m-%Y"))
    if not df_kur.empty:
        kur = df_kur.assign(_t=pd.to_datetime(df_kur["Tarih"]))[["_t", "TCMB USD Alış Kur"]] \
                    .dropna().sort_values("_t")
        df = pd.merge_asof(df.assign(_t=pd.to_datetime(df["Tarih"])).sort_values("_t"),
                           kur, on="_t", direction="backward").drop(columns="_t")
    else:
        df["TCMB USD Alış Kur"] = pd.NA
    return df


def _grup_meta(grup):
    """Veri grubundaki serilerin {kolon_adı: (gerçek_kod, ad)} sözlüğü."""
    sonuc = {}
    meta = _meta_get(f"serieList/type=json&code={grup}") or []
    for m in meta if isinstance(meta, list) else []:
        kod = m.get("SERIE_CODE")
        ad = m.get("SERIE_NAME") or m.get("SERIE_NAME_TR")
        if kod:
            sonuc[_kolon(kod)] = (kod, str(ad).strip() if ad else None)
    return sonuc


def grup_serileri(grup, kolonlar, yedek_adlar=None):
    """kolonlar: istenen seriler (kod ya da JSON kolon adı biçiminde).
    Döner: {gerçek_kod: açıklama}. Gerçek kod ve ad EVDS seri listesinden alınır;
    alınamazsa kolon adı noktalı koda çevrilir ve yedek ad kullanılır."""
    yedek_adlar = yedek_adlar or {}
    meta = _grup_meta(grup)
    if not meta:
        print(f"   [UYARI] {grup} seri listesi EVDS'ten alınamadı; yedek kod/adlar kullanılacak.")
    sonuc, gorulen = {}, set()
    for k in kolonlar:
        kol = _kolon(k)
        kod, ad = meta.get(kol, (None, None))
        kod = kod or (k if "." in k else k.replace("_", "."))
        ad = ad or yedek_adlar.get(k) or yedek_adlar.get(kol) or kod
        if ad in gorulen:
            ad = f"{ad} [{kod}]"
        gorulen.add(ad)
        sonuc[kod] = ad
    return sonuc


def menkul_kiymet_seriler():
    return grup_serileri(MENKUL_KIYMET_GRUBU, MENKUL_KIYMET_KODLARI, MENKUL_KIYMET_BILINEN)


def grup_tum_serileri(grup, yedek_adlar):
    """Gruptaki tüm seriler (kod -> ad), EVDS'teki sırayla. Seri listesi
    alınamazsa TP.<GRUP>.1..n yedek kodları sırayla denenir (geçersizler raporlanır)."""
    meta = _grup_meta(grup)
    if meta:
        return {kod: (ad or kod) for kod, ad in meta.values()}
    onek = "TP." + grup.replace("bie_", "").upper()
    print(f"   [UYARI] {grup} seri listesi alınamadı; yedek kodlar ({onek}.n) deneniyor.")
    return {f"{onek}.{i}": ad for i, ad in enumerate(yedek_adlar, start=1)}


def kredi_mevduat_serileri():
    """Kredi sütunlarını EVDS 3 'Kredi Faiz Oranları (Akım)' grubundaki seri adlarına
    göre güncel kodlarla eşler. Sütun adları aynı kalır. Mevduat serileri değişmez."""
    meta = _grup_meta(KREDI_GRUBU)
    if not meta:
        print(f"   [UYARI] {KREDI_GRUBU} seri listesi alınamadı; kredi serileri eski kodlarla deneniyor.")
        return dict(KREDI_MEVDUAT_SERILERI)
    eski_kod = {ad: kod for kod, ad in KREDI_MEVDUAT_SERILERI.items()}
    sonuc = {}
    for kod, ad in KREDI_MEVDUAT_SERILERI.items():
        if ad not in KREDI_AD_ESLEME:
            sonuc[kod] = ad                       # mevduat serileri
            continue
        aranan = KREDI_AD_ESLEME[ad].lower()
        bulunan = [k for k, sad in meta.values() if sad and sad.lower().startswith(aranan)]
        if not bulunan:
            print(f"   [UYARI] '{ad}' için EVDS 3'te seri bulunamadı; {kod} deneniyor.")
            sonuc[kod] = ad
            continue
        yeni = bulunan[0]
        if yeni != eski_kod[ad]:
            print(f"   [BİLGİ] {ad}: {eski_kod[ad]} -> {yeni}")
        sonuc[yeni] = ad
    return sonuc


def dth_serileri():
    return grup_tum_serileri(DTH_GRUBU, DTH_YEDEK_ADLAR)


def para_arzi_serileri():
    return grup_tum_serileri(PARA_ARZI_GRUBU, PARA_ARZI_YEDEK_ADLAR)


def katilma_serileri():
    return grup_serileri(KATILMA_GRUBU, list(KATILMA_KOLONLARI), KATILMA_KOLONLARI)


# ==============================================================================
# 7. TEST MODU  ->  python evds_apko.py --test
# ==============================================================================
def test():
    bugun = datetime.today()
    bas = (bugun - timedelta(days=15)).strftime("%d-%m-%Y")
    bit = bugun.strftime("%d-%m-%Y")
    df = evds_veri_cek({"TP.DK.USD.A": "USD Alış"}, bas, bit)
    print(df.tail())
    print("TEST BAŞARILI" if not df.empty else "TEST: tablo boş! --debug ile çalıştırın.")


# ==============================================================================
# 8. SERİ KEŞİF MODU  ->  python evds_apko.py --kesif
# ==============================================================================
def _meta_get(yol):
    for kok in (BASE_URL, "https://evds2.tcmb.gov.tr/service/evds/"):
        try:
            r = requests.get(kok + yol, headers=HEADERS, timeout=40)
            if DEBUG:
                print(f"   META {r.status_code} {kok + yol} {r.text[:150]}")
            if r.status_code == 200:
                return r.json()
        except (requests.RequestException, ValueError):
            pass
    return None


def seri_kesif():
    gruplar = _meta_get("datagroups/mode=0&type=json")
    if not gruplar:
        print("[HATA] Veri grubu listesi alınamadı. --kesif --debug ile yanıtı görün.")
        return
    df_g = pd.DataFrame(gruplar)
    ad_sutun = next((c for c in ("DATAGROUP_NAME", "DATAGROUP_NAME_TR") if c in df_g.columns), None)
    if ad_sutun is None:
        print("[HATA] Beklenmeyen yanıt biçimi:", df_g.columns.tolist())
        return

    desen = "|".join(KESIF_KELIMELERI)
    eslesen = df_g[df_g[ad_sutun].str.lower().str.contains(desen, na=False)]
    print(f"{len(eslesen)} veri grubu eşleşti, seriler listeleniyor...")

    satirlar = []
    for _, g in eslesen.iterrows():
        seriler = _meta_get(f"serieList/type=json&code={g['DATAGROUP_CODE']}") or []
        for s in seriler:
            satirlar.append({
                "Grup Kodu": g["DATAGROUP_CODE"],
                "Grup Adı": g[ad_sutun],
                "Seri Kodu": s.get("SERIE_CODE"),
                "Seri Adı": s.get("SERIE_NAME") or s.get("SERIE_NAME_TR"),
                "Frekans": s.get("FREQUENCY_STR"),
                "Başlangıç": s.get("START_DATE"),
                "Bitiş": s.get("END_DATE"),
            })

    if not satirlar:
        print("Seri bulunamadı.")
        return
    pd.DataFrame(satirlar).to_excel(KATALOG_DOSYASI, index=False)
    print(f"Katalog yazıldı: {KATALOG_DOSYASI} ({len(satirlar)} seri)")


# ==============================================================================
# 8b. KATILMA PAYI – MEVDUAT FAİZİ FARKI (puan)
#     Aynı hafta, aynı vade: katılma hesabı kâr oranı − mevduat faizi (akım).
#     TL için tüm vadeler, EUR ve USD için yalnızca toplam (kredi_mevduat'ta
#     YP mevduat sadece toplam olarak var).
# ==============================================================================
FARK_ESLESMELERI = [
    # (katılma kodu, sadeleştirilmiş)  (mevduat kodu)       (etiket)
    ("TPKBHTRY1",    "TP.TRY.MT01", "TL 1 Aya Kadar"),
    ("TPKBHTRY6",    "TP.TRY.MT02", "TL 3 Aya Kadar"),
    ("TPKBHTRY12",   "TP.TRY.MT03", "TL 6 Aya Kadar"),
    ("TPKBHTRY17",   "TP.TRY.MT04", "TL 1 Yıla Kadar"),
    ("TPKBHTRY2128", "TP.TRY.MT05", "TL 1 Yıl ve Üzeri"),
    ("TPKBHTRY30",   "TP.TRY.MT06", "TL Toplam"),
    ("TPKBHEUR30",   "TP.EUR.MT06", "EUR Toplam"),
    ("TPKBHUSD30",   "TP.USD.MT06", "USD Toplam"),
]


def katilma_mevduat_farki(tum_sayfalar):
    kat = tum_sayfalar.get("katilma payi akim")
    mev = tum_sayfalar.get("kredi_mevduat")
    if kat is None or mev is None or kat.empty or mev.empty:
        print("[fark] katilma payi akim veya kredi_mevduat sayfası boş, fark hesaplanmadı.")
        return
    kat_adlari = {_kolon(k).replace("_", ""): v for k, v in SAYFA_KONFIG["katilma payi akim"][0].items()}

    kat = kat.copy()
    kat["Tarih"] = _tarih_sutunu(kat["Tarih"])
    mev = mev.copy()
    mev.columns = [str(c).strip() for c in mev.columns]
    mev["Tarih"] = _tarih_sutunu(mev["Tarih"])
    mev = mev.dropna(subset=["Tarih"]).drop_duplicates("Tarih", keep="last").set_index("Tarih")

    eklenen = 0
    for kat_kisa, mev_kod, etiket in FARK_ESLESMELERI:
        kat_col = kat_adlari.get(kat_kisa)
        mev_col = KREDI_MEVDUAT_SERILERI.get(mev_kod)
        if kat_col not in kat.columns or mev_col not in mev.columns:
            continue
        mevduat = kat["Tarih"].map(pd.to_numeric(mev[mev_col], errors="coerce"))
        kat[f"Fark {etiket} (Katılma − Mevduat, puan)"] = (
            pd.to_numeric(kat[kat_col], errors="coerce") - mevduat)
        eklenen += 1
    tum_sayfalar["katilma payi akim"] = kat
    print(f"[fark] Katılma − mevduat farkı: {eklenen} sütun eklendi/güncellendi.")


# ==============================================================================
# 8c. CARRY TRADE (yabancı yatırımcı swap stoku tahmini, haftalık, milyon USD)
#     B = BDDK bilanço dışı YP pozisyonu haftalık değişimi  -> 'bddk_giris' sayfasına ELLE
#     C = TCMB ters swap (FX + altın) stokunun haftalık değişimi -> EVDS'ten otomatik
#     D = B - C                     E = önceki hafta E + D (CARRY_CAPA'dan zincirlenir)
# ==============================================================================
BDDK_GIRIS_SAYFASI = "bddk_giris"
BDDK_SUTUN = "Bilanço Dışı YP Pozisyonu (Haftalık Değişim)"
# Excel'inizdeki CarryTrade sayfasından alınan başlangıç değerleri (bir kerelik tohum)
BDDK_TOHUM = {
    "2026-07-24": 2299, "2026-07-31": 228, "2026-08-07": 2396, "2026-08-14": 1341,
    "2026-08-21": 710, "2026-08-28": -2270, "2026-09-04": -908, "2026-09-11": 210,
    "2026-09-18": -1611, "2026-09-25": 978, "2026-10-02": -124, "2026-10-09": 1283,
    "2026-10-16": -3650, "2026-10-23": -3670, "2026-10-30": -2355, "2026-11-06": 3607,
    "2026-11-13": 1752, "2026-11-20": -6945, "2026-11-27": 10838,
}
# Excel'inizdeki C sütunu: EVDS'ten hesaplanan değerin işaret/birimini kalibre etmek için
TCMB_SWAP_REFERANS = {
    "2026-07-24": -806, "2026-07-31": -50, "2026-08-07": -843, "2026-08-14": -1050,
    "2026-08-21": -2260, "2026-08-28": -947, "2026-09-04": 1097, "2026-09-11": -217,
    "2026-09-18": 270, "2026-09-25": 770, "2026-10-02": 2409, "2026-10-09": -2382,
    "2026-10-16": -1336, "2026-10-23": -137, "2026-10-30": 1621, "2026-11-06": -733,
    "2026-11-13": -316, "2026-11-20": -201, "2026-11-27": 19795,
}
CARRY_CAPA = ("2026-11-27", 41143)          # bilinen bir haftanın swap stoku (E)
SWAP_GRUBU = "bie_swaptektarf"      # EVDS: TCMB Taraflı Swap İşlemleri (iş günü, milyon USD)
CARRY_SWAP_KODLARI = ["TP.SWAPTEKTAR.SWAPXSATIMSTOKUSDTUTAR",   # ters swap altın
                      "TP.SWAPTEKTAR.SWAPPSATIMSTOKUSDTUTAR"]   # ters swap döviz


def _haftalik_cuma(seri, gun="FRI"):
    """Günlük seri -> her hafta seçilen gün (varsayılan cuma) için o güne kadarki son değer.
    Sonuç her zaman o haftanın CUMA tarihiyle etiketlenir (BDDK haftasıyla eşleşsin diye)."""
    seri = seri.dropna().sort_index()
    if seri.empty:
        return seri
    gunler = pd.date_range(seri.index.min(), seri.index.max(), freq=f"W-{gun}")
    sonuc = seri.reindex(seri.index.union(gunler)).ffill().reindex(gunler).dropna()
    kayma = {"MON": 4, "TUE": 3, "WED": 2, "THU": 1, "FRI": 0}[gun]
    sonuc.index = sonuc.index + pd.Timedelta(days=kayma)
    return sonuc


# --- BDDK haftalık bülten: Bilanço Dışı YP Pozisyonu (Sektör, USD) otomatik çekme ---
BDDK_KOK = "https://www.bddk.org.tr"
BDDK_TABLO_YP_POZISYONU = "297"      # 'Yabancı Para Pozisyonu' tablosu
BDDK_TARAF_SEKTOR = "10001"
BDDK_STOK_SAYFASI = "bddk_bdypp"
BDDK_STOK_SUTUN = "BDYPP Stok (Milyon USD)"
BDDK_HAFTA_SAYISI = 30               # her çalıştırmada geriye kaç hafta kontrol edilsin
_AYLAR = {"ocak": 1, "subat": 2, "mart": 3, "nisan": 4, "mayis": 5, "haziran": 6, "temmuz": 7,
          "agustos": 8, "eylul": 9, "ekim": 10, "kasim": 11, "aralik": 12}


def _bddk_token(html, action):
    """Verilen action'a sahip formun içindeki __RequestVerificationToken."""
    import re
    m = re.search(r'<form[^>]*action="' + re.escape(action) + r'"[^>]*>(.*?)</form>', html, re.S | re.I)
    govde = m.group(1) if m else html
    t = re.search(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"', govde)
    return t.group(1) if t else ""


def _bddk_donemler(html):
    """[(donemId, tarih)] – sayfadaki yıl/hafta listesinden."""
    import re
    sonuc = []
    for did, yil, etiket in re.findall(
            r'<option value="(\d+)" class="Yil-(\d{4}) YilDonem"[^>]*>\s*([^<]+?)\s*</option>', html):
        m = re.match(r"([^/]+)/(\d{1,2})", etiket.strip())
        if m and _tr_kucuk(m.group(1)) in _AYLAR:
            try:
                sonuc.append((did, datetime(int(yil), _AYLAR[_tr_kucuk(m.group(1))], int(m.group(2)))))
            except ValueError:
                pass
    return sonuc


def _bddk_bdypp_oku(html):
    """Tablo HTML'inden 'Bilanço Dışı Yabancı Para Pozisyonu (5-6)' TOPLAM değeri.
    Döner: (değer|None, birim_usd, teşhis_metni)."""
    import re
    import html as _html
    duz = " ".join(_html.unescape(re.sub(r"<[^>]+>", " ", html)).split())   # &#231; -> ç
    kucuk = _tr_kucuk(duz)
    birim_usd = "milyon usd" in kucuk
    m = re.search(r"bilanco disi yabanci para pozisyonu \(5-6\)\s+(?:toplam\s+)?(-?[\d.]+(?:,\d+)?)", kucuk)
    basliklar = re.findall(r"<h4[^>]*>(.*?)</h4>", html, re.S)
    tani = ("başlıklar: " + " / ".join(" ".join(re.sub(r"<[^>]+>", "", b).split()) for b in basliklar[:4])
            + f" | birim USD: {birim_usd} | 'pozisyon' geçen yer: "
            + (kucuk[kucuk.find("bilanco disi yabanci") - 40: kucuk.find("bilanco disi yabanci") + 160]
               if "bilanco disi yabanci" in kucuk else "yok"))
    return (_tr_sayi(m.group(1)) if m else None), birim_usd, tani


def bddk_bdypp_cek(mevcut_tarihler=()):
    """Son BDDK_HAFTA_SAYISI haftanın BDYPP stokunu çeker (zaten olan haftalar atlanır).
    Döner: {Timestamp: değer}."""
    oturum = requests.Session()
    oturum.headers["User-Agent"] = "Mozilla/5.0"
    oturum.proxies.update(dis_proxies())
    oturum.verify = dis_verify()
    try:
        ana = oturum.get(BDDK_KOK + "/BultenHaftalik/tr/Home/Index", timeout=(15, 60)).text
        # Taraf: Sektör, Tablo: Yabancı Para Pozisyonu
        ana = oturum.post(BDDK_KOK + "/BultenHaftalik/tr/Home/TarafSec", timeout=(15, 60), data={
            "__RequestVerificationToken": _bddk_token(ana, "/BultenHaftalik/tr/Home/TarafSec"),
            "tarafKodu": BDDK_TARAF_SEKTOR}).text
        ana = oturum.post(BDDK_KOK + "/BultenHaftalik/", timeout=(15, 60), data={
            "__RequestVerificationToken": _bddk_token(ana, "/BultenHaftalik/"),
            "tabloId": BDDK_TABLO_YP_POZISYONU}).text
    except requests.RequestException as e:
        print(f"   [UYARI] BDDK'ya bağlanılamadı: {str(e)[:150]}")
        return {}

    donemler = sorted(_bddk_donemler(ana), key=lambda x: x[1], reverse=True)[:BDDK_HAFTA_SAYISI]
    if not donemler:
        print("   [UYARI] BDDK dönem listesi okunamadı.")
        return {}
    mevcut = {pd.Timestamp(t) for t in mevcut_tarihler}
    sonuc, html = {}, ana
    for did, tarih in donemler:
        if pd.Timestamp(tarih) in mevcut:
            continue
        try:
            html = oturum.post(BDDK_KOK + "/BultenHaftalik/tr/Home/DonemDegistir", timeout=(15, 60), data={
                "__RequestVerificationToken": _bddk_token(html, "/BultenHaftalik/tr/Home/DonemDegistir"),
                "yil": tarih.year, "donemId": did, "para": "USD"}).text
            deger, usd, tani = _bddk_bdypp_oku(html)
            if deger is None:        # dönem değişince tablo sıfırlandıysa tabloyu yeniden seç
                html = oturum.post(BDDK_KOK + "/BultenHaftalik/", timeout=(15, 60), data={
                    "__RequestVerificationToken": _bddk_token(html, "/BultenHaftalik/"),
                    "tabloId": BDDK_TABLO_YP_POZISYONU}).text
                deger, usd, tani = _bddk_bdypp_oku(html)
        except requests.RequestException as e:
            print(f"   [UYARI] BDDK {tarih:%d.%m.%Y} alınamadı: {str(e)[:120]}")
            continue
        if deger is None:
            with open("bddk_tani.html", "w", encoding="utf-8") as f:
                f.write(html)
            print(f"   [UYARI] BDDK {tarih:%d.%m.%Y}: BDYPP satırı bulunamadı (bddk_tani.html yazıldı).")
            print(f"   [TEŞHİS] {tani}")
            break
        if not usd:
            print(f"   [UYARI] BDDK {tarih:%d.%m.%Y}: birim USD görünmüyor, değer atlandı.")
            continue
        sonuc[pd.Timestamp(tarih)] = deger
    if sonuc:
        print(f"   [BİLGİ] BDDK'dan {len(sonuc)} hafta BDYPP çekildi "
              f"({min(sonuc):%d.%m.%Y} – {max(sonuc):%d.%m.%Y}).")
    return sonuc


def carry_trade_hesapla(tum_sayfalar):
    # --- B: BDDK girişleri (yoksa tohum değerlerle oluştur) ---
    giris = tum_sayfalar.get(BDDK_GIRIS_SAYFASI)
    if giris is None or giris.empty or BDDK_SUTUN not in giris.columns:
        giris = pd.DataFrame({"Tarih": list(BDDK_TOHUM), BDDK_SUTUN: list(BDDK_TOHUM.values())})
        print(f"[carry] '{BDDK_GIRIS_SAYFASI}' sayfası oluşturuldu. Her hafta BDDK verisini bu sayfaya ekleyin.")
    giris = giris.copy()
    giris["Tarih"] = _tarih_sutunu(giris["Tarih"])
    giris = giris.dropna(subset=["Tarih"]).drop_duplicates("Tarih", keep="last").sort_values("Tarih")
    tum_sayfalar[BDDK_GIRIS_SAYFASI] = giris[["Tarih", BDDK_SUTUN]]
    b = pd.Series(pd.to_numeric(giris[BDDK_SUTUN], errors="coerce").values,
                  index=pd.to_datetime(giris["Tarih"]))

    # --- B (otomatik): BDDK'dan BDYPP stoku -> haftalık değişim. Elle girilenlerin üzerine yazar.
    stok_df = tum_sayfalar.get(BDDK_STOK_SAYFASI)
    stok = pd.Series(dtype=float)
    if stok_df is not None and not stok_df.empty and BDDK_STOK_SUTUN in stok_df.columns:
        stok = pd.Series(pd.to_numeric(stok_df[BDDK_STOK_SUTUN], errors="coerce").values,
                         index=pd.to_datetime(_tarih_sutunu(stok_df["Tarih"])))
    yeni = bddk_bdypp_cek(mevcut_tarihler=stok.dropna().index)
    if yeni:
        stok = pd.concat([stok, pd.Series(yeni)])
        stok = stok[~stok.index.duplicated(keep="last")]
    stok = stok.dropna().sort_index()
    if not stok.empty:
        tum_sayfalar[BDDK_STOK_SAYFASI] = pd.DataFrame(
            {"Tarih": stok.index.strftime("%Y-%m-%d"), BDDK_STOK_SUTUN: stok.values})
        # BDDK tatil haftalarında cuma yerine başka gün yayımlar (ör. 30.04 Perşembe, 26.05 Salı):
        # her tarihi kendi haftasının cumasına taşı, sonra ardışık haftaların farkını al
        cuma = stok.copy()
        cuma.index = [t + timedelta(days=(4 - t.weekday()) % 7) if t.weekday() <= 4 else t - timedelta(days=t.weekday() - 4)
                      for t in stok.index]
        cuma = cuma[~cuma.index.duplicated(keep="last")].sort_index()
        aralik = cuma.index.to_series().diff().dt.days
        b_oto = cuma.diff()[(aralik == 7).values].dropna()   # yalnızca ardışık haftalar
        ortak = b.dropna().index.intersection(b_oto.index)
        if len(ortak):
            fark = (b_oto[ortak] - b[ortak]).abs().median()
            print(f"[carry] BDDK otomatik B ile elle girilen B arasındaki medyan fark: {fark:,.0f}")
        b = pd.concat([b, b_oto])
        b = b[~b.index.duplicated(keep="last")].sort_index()

    # --- C: TCMB swap stoklarının haftalık değişimi ---
    # 'TCMB Taraflı Swap İşlemleri' grubundaki TÜM stok serileri çekilir; Excel'deki C
    # sütununa (TCMB_SWAP_REFERANS) en iyi uyan seri/kombinasyon ve işaret otomatik seçilir.
    bas = (b.index.min() - timedelta(days=14)) if not b.empty else datetime.today() - timedelta(days=400)
    bas = min(bas, datetime.today() - timedelta(days=120))
    meta = _grup_meta(SWAP_GRUBU)
    stok_kodlari = {kod: ad for kod, ad in meta.values() if ad and "stok" in _tr_kucuk(ad)}
    if not stok_kodlari:
        print(f"[carry] {SWAP_GRUBU} seri listesi alınamadı; eski iki ters swap serisi kullanılıyor.")
        stok_kodlari = {k: k for k in CARRY_SWAP_KODLARI}
    sw = evds_veri_cek(stok_kodlari, bas.strftime("%d-%m-%Y"), datetime.today().strftime("%d-%m-%Y"))
    if sw.empty:
        print("[carry] TCMB swap verisi alınamadı, CarryTrade hesaplanmadı.")
        return
    sw = sw.set_index(pd.to_datetime(sw["Tarih"])).drop(columns="Tarih").apply(pd.to_numeric, errors="coerce")
    haftalik = sw.apply(_haftalik_cuma)                       # her cumanın stoku
    tum_sayfalar["tcmb_swap_stok"] = haftalik.reset_index().rename(columns={"index": "Tarih"}) \
        .assign(Tarih=lambda d: pd.to_datetime(d["Tarih"]).dt.strftime("%Y-%m-%d"))

    alim = next((c for c in sw.columns if "toplam" in _tr_kucuk(c) and "alim" in _tr_kucuk(c)), None)
    satim = next((c for c in sw.columns if "toplam" in _tr_kucuk(c) and "satim" in _tr_kucuk(c)), None)
    bilesenler = [c for c in sw.columns if c not in (alim, satim)]

    def aday_seriler(gunluk):
        """Günlük stok tablosundan aday seriler (ad -> günlük seri)."""
        a = {ad: gunluk[ad] for ad in gunluk.columns}
        if alim and satim:
            net = gunluk[alim] - gunluk[satim]
            a["NET (TOPLAM alım − satım)"] = net
            a["TOPLAM alım + satım"] = gunluk[alim] + gunluk[satim]
            for bl in bilesenler:     # net'ten tek bir kalemi çıkar / ekle (kapsam farkı testi)
                a[f"NET − [{bl}]"] = net - gunluk[bl].fillna(0)
                a[f"NET + [{bl}]"] = net + gunluk[bl].fillna(0)
        eski = [stok_kodlari.get(k) for k in CARRY_SWAP_KODLARI if stok_kodlari.get(k) in gunluk.columns]
        if eski:
            a["eski: ters swap altın + döviz"] = gunluk[eski].sum(axis=1, min_count=1)
        return a

    ref = pd.Series(TCMB_SWAP_REFERANS, dtype=float)
    ref.index = pd.to_datetime(ref.index)
    sonuclar = []
    gunluk_adaylar = aday_seriler(sw)
    for ad, gunluk in gunluk_adaylar.items():
        for gun in ("FRI", "THU"):                            # cuma mı perşembe mi kapanış?
            deg = _haftalik_cuma(gunluk, gun).diff().dropna()
            ortak = ref.index.intersection(deg.index)
            if len(ortak) < 5:
                continue
            for isaret in (1.0, -1.0):
                hata = float((deg[ortak] * isaret - ref[ortak]).abs().median())
                tam = int(((deg[ortak] * isaret - ref[ortak]).abs() <= 5).sum())
                sonuclar.append((hata, -tam, ad, gun, isaret, len(ortak)))
    if sonuclar:
        sonuclar.sort()
        print("[carry] TCMB swap kapsam testi (Excel'deki C ile medyan fark | tam tutan hafta, en iyi 5):")
        for hata, eksi_tam, ad, gun, isaret, n in sonuclar[:5]:
            print(f"        {hata:>8,.0f} | {-eksi_tam:>2}/{n}  {'-' if isaret < 0 else '+'}Δ  "
                  f"{'Perşembe' if gun == 'THU' else 'Cuma'}  {ad}")
        _, _, secilen, sec_gun, carpan, _ = sonuclar[0]
    else:
        secilen, sec_gun, carpan = "NET (TOPLAM alım − satım)", "FRI", 1.0
        print(f"[carry] Kalibrasyon için ortak hafta yok; C = +Δ({secilen}) varsayıldı.")
    adaylar = {secilen: _haftalik_cuma(gunluk_adaylar[secilen], sec_gun)}
    c = adaylar[secilen].diff().dropna() * carpan
    ortak = ref.index.intersection(c.index)
    if len(ortak):
        tablo = pd.DataFrame({"Script C": c[ortak], "Excel C": ref[ortak]})
        tablo["Fark"] = tablo["Excel C"] - tablo["Script C"]
        uyusmayan = tablo[tablo["Fark"].abs() > 5]
        if len(uyusmayan):
            print(f"[carry] Uyuşmayan haftalar ({len(uyusmayan)}/{len(tablo)}), seçilen: "
                  f"{'+' if carpan > 0 else '-'}Δ {secilen} ({'Perşembe' if sec_gun == 'THU' else 'Cuma'}):")
            for t, r in uyusmayan.iterrows():
                print(f"        {t:%d.%m.%Y}  script {r['Script C']:>9,.0f}   excel {r['Excel C']:>9,.0f}   fark {r['Fark']:>9,.0f}")
            # Bir hafta kayma testi (Excel bir hafta önce/sonra mı yazmış?)
            for kay, ad in ((1, "bir hafta sonra"), (-1, "bir hafta önce")):
                kayik = c.shift(kay).reindex(ortak)
                tutan = int(((kayik - ref[ortak]).abs() <= 5).sum())
                if tutan > len(tablo) - len(uyusmayan):
                    print(f"        Not: Excel değerleri script'e göre {ad} yazılmış olabilir "
                          f"({tutan}/{len(tablo)} hafta tutuyor).")

    # --- D ve E ---
    df = pd.DataFrame({"B": b, "C": c}).sort_index()
    df = df[df.index >= (b.index.min() if not b.empty else df.index.min())]
    df["D"] = df["B"] - df["C"]
    capa_t, capa_e = pd.Timestamp(CARRY_CAPA[0]), float(CARRY_CAPA[1])
    e = pd.Series(index=df.index, dtype=float)
    if capa_t in df.index:
        e[capa_t] = capa_e
        sonraki = df.index[df.index > capa_t]
        onceki = df.index[df.index < capa_t][::-1]
        prev = capa_e
        for t in sonraki:
            prev = prev + df.at[t, "D"] if pd.notna(df.at[t, "D"]) and pd.notna(prev) else float("nan")
            e[t] = prev
        nxt_val, nxt_t = capa_e, capa_t
        for t in onceki:
            nxt_val = nxt_val - df.at[nxt_t, "D"] if pd.notna(df.at[nxt_t, "D"]) else float("nan")
            e[t] = nxt_val
            nxt_t = t
    df["E"] = e

    eksik_b = [t.strftime("%d.%m.%Y") for t in df.index if pd.isna(df.at[t, "B"]) and pd.notna(df.at[t, "C"])]
    if eksik_b:
        print(f"[carry] BDDK verisi henüz olmayan hafta(lar): {', '.join(eksik_b)} "
              f"(BDDK yayımlayınca bir sonraki çalıştırmada otomatik dolar).")

    df["C_ref"] = ref.reindex(df.index)
    out = df.reset_index().rename(columns={
        "C_ref": "TCMB Swap (Excel'deki değer, kontrol)", "index": "Tarih", "B": "Bilanço Dışı Yabancı Para Pozisyonu",
        "C": "TCMB (FX & Altın) Swap", "D": "Haftalık Değişim", "E": "Yabancı Yatırımcı Swap Stoku"})
    out["Tarih"] = out["Tarih"].dt.strftime("%Y-%m-%d")
    tum_sayfalar["CarryTrade"] = out
    print(f"[carry] CarryTrade güncellendi: {len(out)} hafta, son tarih {out['Tarih'].iloc[-1]}.")


# ==============================================================================
# 8d. BDDK KEŞİF  ->  python evds_apko.py --bddk-kesif
#     BDDK haftalık bülten sayfasının form/AJAX yapısını çıkarır. Çıktıyı (ekrandaki
#     özet + bddk_kesif.txt) paylaşın; BDYPP'yi otomatik çekecek istek buna göre yazılır.
#     Hedef seri: Yabancı Para Pozisyonu > 4 "Bilanço Dışı Yabancı Para Pozisyonu (5-6)",
#     Sektör, USD (ör. 27.11.2026: 56.832 milyon USD).
# ==============================================================================
BDDK_HAFTALIK_URL = "https://www.bddk.org.tr/BultenHaftalik/tr/Home/Index"


def bddk_kesif():
    import re
    from urllib.parse import urljoin
    oturum = requests.Session()
    oturum.headers["User-Agent"] = "Mozilla/5.0"
    oturum.proxies.update(dis_proxies())
    oturum.verify = dis_verify()
    try:
        r = oturum.get(BDDK_HAFTALIK_URL, timeout=(5, 30))
    except requests.RequestException as e:
        print(f"[HATA] bddk.org.tr'ye bağlanılamadı: {e}")
        if "407" in str(e):
            print("   Proxy kimlik doğrulaması istiyor (407). IT'den Python için izin isteyin.")
        return
    html = r.text
    rapor = [f"STATUS {r.status_code}  URL {r.url}  UZUNLUK {len(html)}", ""]
    rapor.append("== FORMLAR ==")
    rapor += re.findall(r"<form[^>]*>", html, re.I)
    rapor.append("\n== INPUT / SELECT / BUTTON ==")
    for tag in re.findall(r"<(?:input|select|button)[^>]*>", html, re.I):
        rapor.append(tag[:300])
    rapor.append("\n== SELECT SEÇENEKLERİ (ilk 5) ==")
    for ad, govde in re.findall(r'<select[^>]*(?:name|id)="([^"]+)"[^>]*>(.*?)</select>', html, re.I | re.S):
        secenekler = re.findall(r"<option[^>]*>.*?</option>", govde, re.I | re.S)[:5]
        rapor.append(f"{ad}: " + " | ".join(o.strip() for o in secenekler))
    rapor.append("\n== onclick / data-* (tablo ve taraf seçimi) ==")
    for m in re.findall(r'<[^>]*(?:onclick|data-[a-z-]+)="[^"]*"[^>]*>', html, re.I)[:80]:
        rapor.append(m[:300])
    rapor.append("\n== SCRIPT DOSYALARI ve AJAX ==")
    scriptler = re.findall(r'<script[^>]*src="([^"]+)"', html, re.I)
    satir_ici = re.findall(r"<script[^>]*>(.*?)</script>", html, re.I | re.S)
    desen = re.compile(r"""(?:url\s*[:=]\s*['"][^'"]+['"]|\$\.(?:ajax|post|get)\([^)]{0,200}|fetch\([^)]{0,200}|['"][^'"]*(?:Getir|Grafik|Seri|Excel|Json|Tablo)[^'"]*['"])""", re.I)
    for kod in satir_ici:
        for m in desen.findall(kod):
            rapor.append("inline: " + m[:300])
    for src in scriptler:
        tam = urljoin(r.url, src)
        rapor.append(f"script: {tam}")
        if "bddk" in tam and not any(x in tam for x in ("jquery", "bootstrap", "chart")):
            try:
                js = oturum.get(tam, timeout=(5, 30)).text
                for m in desen.findall(js):
                    rapor.append("   " + m[:300])
            except requests.RequestException:
                pass
    metin = "\n".join(rapor)
    with open("bddk_kesif.txt", "w", encoding="utf-8") as f:
        f.write(metin)
    with open("bddk_sayfa.html", "w", encoding="utf-8") as f:
        f.write(html)
    print(metin[:6000])
    print("\n[BİLGİ] Tam çıktı bddk_kesif.txt ve bddk_sayfa.html dosyalarına yazıldı.")


# ==============================================================================
# 9. EXCEL GÜNCELLEME
# ==============================================================================
def excel_guncelle():
    if os.path.exists(EXCEL_DOSYASI):
        tum_sayfalar = pd.read_excel(EXCEL_DOSYASI, sheet_name=None)
    else:
        print(f"[BİLGİ] {EXCEL_DOSYASI} bulunamadı, yeni dosya oluşturulacak.")
        tum_sayfalar = {}

    bugun = datetime.today()
    bitis = bugun.strftime("%d-%m-%Y")
    guncellenen = 0

    # Çalışma anında çözülen sayfalar: kod -> açıklama eşlemesi EVDS'ten alınır
    aciklama = []
    for sayfa, fonk, birim in [("menkul kiymet", menkul_kiymet_seriler, "milyon ABD doları"),
                               ("katilma payi akim", katilma_serileri, "% (ağırlıklı ortalama)"),
                               ("dth", dth_serileri, "milyon ABD doları"),
                               ("para_arzi", para_arzi_serileri, "bin TL")]:
        eslesme = fonk()
        SAYFA_KONFIG[sayfa] = (eslesme, SAYFA_KONFIG[sayfa][1])
        aciklama += [{"Sayfa": sayfa, "Seri Kodu": k, "Açıklama": v,
                      "Birim": birim, "Frekans": "Haftalık (Cuma)"} for k, v in eslesme.items()]
    SAYFA_KONFIG["kredi_mevduat"] = (kredi_mevduat_serileri(), SAYFA_KONFIG["kredi_mevduat"][1])
    tum_sayfalar.pop("menkul kiymet aciklama", None)
    tum_sayfalar["seri aciklamalari"] = pd.DataFrame(aciklama)

    for sayfa, (seriler, gun) in SAYFA_KONFIG.items():
        if not seriler:
            print(f"[{sayfa}] Seri tanımlı değil, atlandı (--kesif ile kod bulun).")
            continue

        print(f"[{sayfa}] çekiliyor...")
        baslangic = (bugun - timedelta(days=gun)).strftime("%d-%m-%Y")
        df_eski = tum_sayfalar.get(sayfa, pd.DataFrame()).copy()
        sayfa_bos = df_eski.empty or len(df_eski.columns) == 0

        if sayfa == "acik_pozisyon":
            df_yeni = acik_pozisyon_cek(baslangic, bitis)
        elif sayfa == "acik_pozisyon_haftalik":
            df_yeni = haftalik_acik_pozisyon_cek()
        else:
            df_yeni = evds_veri_cek(seriler, baslangic, bitis, tek_tek=sayfa in TEK_TEK_SAYFALAR)

        if df_yeni.empty:
            print(f"[{sayfa}] Son {gun} gün ({baslangic} -> {bitis}) için veri dönmedi.")
            continue

        if sayfa == "acik_pozisyon_haftalik":
            # ZIP'te yalnızca TOPLAM var (vade dilimleri yok); önceki sürümün yanlış
            # okuduğu vade sütunları SABIT_SUTUNLU olduğu için sayfadan kaldırılır.
            hedef_sutunlar = ["Tarih"] + HAFTALIK_POZ_SUTUNLARI + [
                "TCMB USD Alış Kur", "Toplam Açık Pozisyon (Milyon TL)",
                "0-1 Ay (Milyon TL)", "2-3 Ay (Milyon TL)", "4-12 Ay (Milyon TL)"]
            hedef_sutunlar[5:5] = ["Altın (Milyon USD)", "Toplam (Vadeler + Altın, Milyon USD)"]
            hedef_sutunlar.append("Altın (Milyon TL)")
        elif sayfa == "acik_pozisyon":
            hedef_sutunlar = [
                "Tarih", "Toplam Açık Pozisyonlar ( - )",
                "0-1 Ay (Milyon USD)", "2-3 Ay (Milyon USD)",
                "4-12 Ay (Milyon USD)", "Altın (Milyon USD)",
                "TCMB USD Alış Kur",
                "0-1 Ay (Milyon TL)", "2-3 Ay (Milyon TL)",
                "4-12 Ay (Milyon TL)", "Altın (Milyon TL)",
            ]
        else:
            hedef_sutunlar = _benzersiz(["Tarih"] + list(seriler.values()))

        if sayfa_bos:
            sutunlar = hedef_sutunlar
            df_son = df_yeni.drop_duplicates(subset=["Tarih"], keep="last").sort_values("Tarih").copy()
        else:
            df_eski.columns = [str(c).strip() for c in df_eski.columns]
            df_eski = df_eski.loc[:, ~df_eski.columns.str.startswith("Unnamed:")]
            df_eski = df_eski.loc[:, ~df_eski.columns.duplicated()]
            if "Tarih" not in df_eski.columns:
                df_eski = df_eski.rename(columns={df_eski.columns[0]: "Tarih"})

            if sayfa in SABIT_SUTUNLU_SAYFALAR:
                sutunlar = hedef_sutunlar
            else:
                sutunlar = _benzersiz(list(df_eski.columns) + hedef_sutunlar)

            df_eski["Tarih"] = _tarih_sutunu(df_eski["Tarih"])
            df_eski = df_eski.dropna(subset=["Tarih"])

            if sayfa == "acik_pozisyon_haftalik":
                # Yeni değer yalnızca boş olmayan hücrelerde eskisinin yerine geçer
                # (ZIP sadece toplamı verir; geçmiş haftaların PDF vade kırılımı silinmesin)
                df_son = (df_yeni.drop_duplicates("Tarih", keep="last").set_index("Tarih")
                          .combine_first(df_eski.drop_duplicates("Tarih", keep="last").set_index("Tarih"))
                          .reset_index().sort_values("Tarih").reset_index(drop=True))
            else:
                df_son = (
                    pd.concat([df_eski, df_yeni], ignore_index=True)
                    .drop_duplicates(subset=["Tarih"], keep="last")
                    .sort_values("Tarih")
                    .reset_index(drop=True)
                )

        # --- Türetilmiş sütunlar ---
        if sayfa in ("acik_pozisyon", "acik_pozisyon_haftalik") and "TCMB USD Alış Kur" in df_son.columns:
            kur = pd.to_numeric(df_son["TCMB USD Alış Kur"], errors="coerce")
            for usd_col, tl_col in [
                ("0-1 Ay (Milyon USD)", "0-1 Ay (Milyon TL)"),
                ("2-3 Ay (Milyon USD)", "2-3 Ay (Milyon TL)"),
                ("4-12 Ay (Milyon USD)", "4-12 Ay (Milyon TL)"),
            ]:
                if usd_col in df_son.columns:
                    df_son[tl_col] = pd.to_numeric(df_son[usd_col], errors="coerce").abs() * kur
            if sayfa == "acik_pozisyon_haftalik" and HAFTALIK_POZ_SUTUNLARI[0] in df_son.columns:
                df_son["Toplam Açık Pozisyon (Milyon TL)"] = pd.to_numeric(
                    df_son[HAFTALIK_POZ_SUTUNLARI[0]], errors="coerce").abs() * kur
            if sayfa == "acik_pozisyon_haftalik" and "Altın (Milyon USD)" in df_son.columns:
                vade = [pd.to_numeric(df_son[c], errors="coerce") for c in HAFTALIK_POZ_SUTUNLARI[1:]
                        if c in df_son.columns]
                if len(vade) == 3:
                    df_son["Toplam (Vadeler + Altın, Milyon USD)"] = (
                        vade[0] + vade[1] + vade[2] + pd.to_numeric(df_son["Altın (Milyon USD)"], errors="coerce"))
            if "Altın (Milyon USD)" in df_son.columns:
                df_son["Altın (Milyon TL)"] = -pd.to_numeric(df_son["Altın (Milyon USD)"], errors="coerce") * kur

        if sayfa == "enflasyon":
            for col in ("TÜFE (2003=100)", "Yİ-ÜFE (2003=100)"):
                if col in df_son.columns:
                    s = pd.to_numeric(df_son[col], errors="coerce")
                    df_son[f"{col} Aylık %"] = s.pct_change(fill_method=None) * 100
                    df_son[f"{col} Yıllık %"] = s.pct_change(12, fill_method=None) * 100
                    sutunlar = _benzersiz(sutunlar + [f"{col} Aylık %", f"{col} Yıllık %"])

        if sayfa == "kur_altin" and {"USD Alış", "Külçe Altın Satış (TL/gr)"} <= set(df_son.columns):
            # Ons/USD yaklaşık: (TL/gr * 31.1035) / USDTRY
            df_son["Altın Ons (USD, yaklaşık)"] = (
                pd.to_numeric(df_son["Külçe Altın Satış (TL/gr)"], errors="coerce") * 31.1035
                / pd.to_numeric(df_son["USD Alış"], errors="coerce")
            )
            sutunlar = _benzersiz(sutunlar + ["Altın Ons (USD, yaklaşık)"])

        mevcut = [c for c in sutunlar if c in df_son.columns]
        tum_sayfalar[sayfa] = df_son[mevcut]
        guncellenen += 1
        print(f"[BAŞARILI] '{sayfa}' güncellendi. Çekilen: {len(df_yeni)} | "
              f"Toplam: {len(tum_sayfalar[sayfa])} | Son tarih: {df_yeni['Tarih'].max()}")

    if guncellenen > 0:
        katilma_mevduat_farki(tum_sayfalar)
        try:
            carry_trade_hesapla(tum_sayfalar)
        except Exception as e:
            print(f"[carry] HATA: {e}")
        def yaz(yol):
            with pd.ExcelWriter(yol, engine="openpyxl") as writer:
                for s_adi, s_df in tum_sayfalar.items():
                    s_df.to_excel(writer, sheet_name=s_adi[:31], index=False)
        try:
            yaz(EXCEL_DOSYASI)
            print(f"\nExcel dosyası kaydedildi: {os.path.abspath(EXCEL_DOSYASI)}")
        except PermissionError:
            kok, uz = os.path.splitext(EXCEL_DOSYASI)
            yedek = f"{kok}_{datetime.now():%H%M}{uz}"
            yaz(yedek)
            print(f"\n[UYARI] {os.path.basename(EXCEL_DOSYASI)} Excel'de açık olduğu için üzerine yazılamadı.")
            print(f"        Veriler kaybolmasın diye şu dosyaya yazıldı: {yedek}")
            print("        Bir sonraki çalıştırmadan önce açık Excel dosyasını kapatın.")


if __name__ == "__main__":
    print(f"evds_apko sürüm {SURUM}  ({os.path.abspath(__file__)})")
    if API_KEY.startswith("BURAYA") and "--bddk-kesif" not in sys.argv:
        sys.exit("[HATA] API anahtarı yok. EVDS_API_KEY ortam değişkenine ya da koddaki API_KEY satırına yazın.")
    if "--bddk-kesif" in sys.argv:
        bddk_kesif()
    elif "--kesif" in sys.argv:
        seri_kesif()
    elif "--test" in sys.argv:
        test()
    else:
        excel_guncelle()
