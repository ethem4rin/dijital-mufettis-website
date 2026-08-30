import pandas as pd
import os
from datetime import datetime, timedelta
import re
import textwrap

import config  # statik/Pyodide sürümü: düz import (paket değil)


# WEB EKİ: rapor çıktı klasörü (backend/JS istek başına ayarlar; None=masaüstü davranışı)
CIKTI_KLASORU = None


# =====================================================================
# ÇOK-SAYFALI / ÇOK-FORMATLI OKUMA  (calamine: .xls .xlsx .xlsm .ods)
# =====================================================================
# Her şirket farklı Excel yollar: farklı format, birden çok sayfa (sheet),
# veri ilk sayfada olmayabilir. Aşağıdaki yardımcılar önce dosyadaki tüm
# sayfaları listeler, sonra hangisinin GERÇEK puantaj verisi olduğunu
# puanlayarak seçer (talimat/liste sayfalarını eler).

_ZAMAN_RE = re.compile(r"\b\d{1,2}:\d{2}(:\d{2})?\b")   # 08:30 / 16:30:00


def sayfa_listesi(dosya_yolu):
    """Dosyadaki tüm sayfa (sheet) adlarını döndürür. Boşsa []."""
    for eng in ("calamine", None):
        try:
            xf = pd.ExcelFile(dosya_yolu, engine=eng) if eng else pd.ExcelFile(dosya_yolu)
            return list(xf.sheet_names)
        except Exception:
            continue
    return []


def _sayfa_grid(dosya_yolu, sheet, nrows=None):
    """Bir sayfayı başlıksız ham ızgara (DataFrame, header=None) olarak okur.
    calamine tüm formatları (.xls dahil) okuduğu için önce onu dener."""
    try:
        return pd.read_excel(dosya_yolu, sheet_name=sheet, engine="calamine",
                             header=None, nrows=nrows)
    except Exception:
        return pd.read_excel(dosya_yolu, sheet_name=sheet, header=None, nrows=nrows)


def _sayfa_puani(grid):
    """Bir sayfanın 'puantaj verisi olma' puanı. Yüksek = daha olası veri sayfası."""
    if grid is None or grid.empty:
        return -1.0
    kisi_kw = ["ad soyad", "adı soyad", "adisoyad", "ad-soyad", "personel",
               "isim", "sicil", "soyad", "çalışan", "calisan", "t.c"]
    zaman_kw = ["tarih", "giriş", "giris", "çıkış", "cikis", "saat",
                "gün", "gun", "vardiya", "mesai", "puantaj"]
    talimat_kw = ["şablon", "sablon", "kullanım", "kullanim", "dikkat", "talimat",
                  "gerekmektedir", "yazılmalıdır", "yazilmalidir", "doldurman", "hakkında"]

    baslik_bonus = 0
    zaman_hucre = 0
    talimat_hit = 0
    for _, satir in grid.head(25).iterrows():
        hucreler = [str(v) for v in satir if str(v).strip() and str(v).strip().lower() != "nan"]
        if not hucreler:
            continue
        metin = " ".join(hucreler).lower()
        # Başlık satırı: kişi + zaman anahtarı birlikte
        if any(k in metin for k in kisi_kw) and any(k in metin for k in zaman_kw):
            baslik_bonus = max(baslik_bonus, 40)
        for h in hucreler:
            if _ZAMAN_RE.search(h):
                zaman_hucre += 1
        for k in talimat_kw:
            if k in metin:
                talimat_hit += 1

    puan = 0.0
    puan += baslik_bonus                    # gerçek başlık satırı = güçlü sinyal
    puan += min(zaman_hucre, 120)           # bol saat verisi = puantaj sayfası (asıl ayırt edici)
    puan += min(int(grid.shape[1]), 20)     # çok sütun = tablo (talimat sayfası dar olur)
    puan -= talimat_hit * 8                 # talimat cümleleri = veri değil
    return puan


def en_iyi_sayfa_sec(dosya_yolu):
    """Puantaj verisini içeren en olası sayfayı seçer. Tek sayfa varsa onu döner."""
    sheets = sayfa_listesi(dosya_yolu)
    if not sheets:
        return 0
    if len(sheets) == 1:
        return sheets[0]
    en_iyi, en_puan = sheets[0], -2.0
    for sh in sheets:
        try:
            puan = _sayfa_puani(_sayfa_grid(dosya_yolu, sh, nrows=25))
        except Exception:
            puan = -1.0
        if puan > en_puan:
            en_puan, en_iyi = puan, sh
    return en_iyi


def _sayfa_coz(dosya_yolu, sheet_name):
    """sheet_name None ise otomatik en iyi sayfayı, değilse verileni döndürür."""
    if sheet_name is not None:
        return sheet_name
    try:
        return en_iyi_sayfa_sec(dosya_yolu)
    except Exception:
        return 0


# =====================================================================
# BLOKLU TABLO PARSER (Her işçi için ayrı blok içeren Excel dosyaları)
# =====================================================================

AYLAR_TR = {
    "ocak": "01", "şubat": "02", "mart": "03", "nisan": "04",
    "mayıs": "05", "haziran": "06", "temmuz": "07", "ağustos": "08",
    "eylül": "09", "ekim": "10", "kasım": "11", "aralık": "12"
}

def tarih_string_parse_et(tarih_str):
    """'1 Ocak 2025 Çarşamba' → '2025-01-01', boş/invalid → None"""
    if not tarih_str or str(tarih_str).strip() in ("", "-", "nan"):
        return None
    ts = str(tarih_str).lower().strip()
    ts = ts.replace("ç", "c").replace("ğ", "g").replace("ı", "i").replace("ö", "o").replace("ş", "s").replace("ü", "u")
    match = re.match(r"(\d+)\s+(\w+)\s+(\d{4})", ts)
    if match:
        gun, ay_tr, yil = match.groups()
        ay_num = AYLAR_TR.get(ay_tr)
        if ay_num:
            return f"{yil}-{ay_num}-{gun.zfill(2)}"
    return None


def _norm(x):
    """Hücre/başlık metnini Türkçe-duyarsız, işaretsiz sadeleştirir (eşleştirme için)."""
    return sutun_ismini_normalize_et(str(x)) if x is not None else ""


def saat_dk_metni(ondalik_saat):
    """Ondalık saati okunur 'X saat Y dakika' metnine çevirir.
    Örn: 13.07 → '13 saat 4 dakika', 7.5 → '7 saat 30 dakika', 8.0 → '8 saat'.
    Rapor metinlerinde ondalık ('13.07 saat') yerine kullanılır (yalnız GÖSTERİM)."""
    try:
        toplam_dk = int(round(float(ondalik_saat) * 60))
    except (TypeError, ValueError):
        return f"{ondalik_saat} saat"
    saat, dk = divmod(toplam_dk, 60)
    if saat and dk:
        return f"{saat} saat {dk} dakika"
    if saat:
        return f"{saat} saat"
    return f"{dk} dakika"


def saat_metni(deger):
    """Ham hücre değerini rapora yazılabilir 'HH:MM' biçimine indirger.

    PDKS hücreleri saati bazen tam datetime olarak taşır
    ('2026-06-30 09:27:05.720'); bu ham hâliyle ihlal metnine basıldığında
    kopyala-yapıştır rapor okunmaz oluyordu.
    """
    s = str(deger).strip()
    if not s or s.lower() in ("nan", "nat", "none"):
        return "-"
    m = re.search(r"\b(\d{1,2}):(\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    return s


def kisa_sure_metni(ondalik_saat):
    """Tablo hücresi için KISA süre metni: 9.5 → '9s 30dk', 8.0 → '8s', 0 → '-'.

    saat_dk_metni() ('9 saat 30 dakika') cümle içinde okunaklıdır ama sabit
    genişlikli tablo hücresine sığmayıp sütunları birbirine geçiriyordu.
    """
    try:
        toplam_dk = int(round(float(ondalik_saat) * 60))
    except (TypeError, ValueError):
        return "-"
    if toplam_dk <= 0:
        return "-"
    saat, dk = divmod(toplam_dk, 60)
    if saat and dk:
        return f"{saat}s {dk:02d}dk"
    if saat:
        return f"{saat}s"
    return f"{dk}dk"


def _blok_tarih_coz(deger):
    """Bloklu satırdaki tarih hücresini 'YYYY-MM-DD'ye çevirir.
    Destekler: '1 Mart 2024 Cuma' (Türkçe ay), '01.05.2026 Cuma' / '01.05.2026'
    (sayısal + gün adı), '2026-05-01', datetime nesneleri."""
    if deger is None:
        return None
    s = str(deger).strip()
    if not s or s.lower() == "nan":
        return None
    # 1) Türkçe ay adlı format
    t = tarih_string_parse_et(s)
    if t:
        return t
    # 2) Sayısal format — gün adını (Cuma, Pazartesi…) at, ilk token'ı parse et
    ilk = s.split()[0]
    for dayfirst in (True, False):
        dt = pd.to_datetime(ilk, dayfirst=dayfirst, errors="coerce")
        if not pd.isna(dt):
            return dt.strftime("%Y-%m-%d")
    return None

def parse_blocked_tablo(excel_yolu, sheet_name=None):
    """
    GENEL bloklu parser — sabit sütun konumuna bağlı DEĞİL.
    Her kişi bloğu için: metadata etiketlerinden ismi çıkarır, veri başlık
    satırını ('Tarih' + 'Giriş/Çıkış') metinden bulup sütun indekslerini
    oradan alır, sonraki satırları veri olarak okur. Farklı PDKS düzenlerini
    (isim 'Adı Soyadı' birleşik ya da ayrı 'Adı:'/'Soyadı:'; sütunlar farklı
    konumda; başlıkta gün adı olan sayısal tarih) aynı mantıkla işler.
    Döndürür: (DataFrame[ad_soyad, tarih, giris, cikis], status_msg)
    """
    try:
        sheet = _sayfa_coz(excel_yolu, sheet_name)
        grid = _sayfa_grid(excel_yolu, sheet)
        nrows = len(grid)
        ncols = int(grid.shape[1]) if nrows else 0

        def hucre(r, c):
            try:
                v = grid.iat[r, c]
                return None if pd.isna(v) else v
            except Exception:
                return None

        def sag_deger(r, c):
            """r satırında c'den sonraki ilk boş olmayan hücre (etiket→değer)."""
            for cc in range(c + 1, ncols):
                v = hucre(r, cc)
                if v is not None and str(v).strip():
                    return str(v).strip()
            return ""

        LEAVE = ["devamsiz", "hafta tatili", "haftatatili", "izin",
                 "ucretsiz", "ücretsiz", "askerlik", "raporlu", "rapor"]

        kayitlar = []
        isim = None
        ad_part = soyad_part = None
        kolon = None          # {'tarih':i, 'giris':j, 'cikis':k, 'durum':d}
        isci_isimleri = set()

        for r in range(nrows):
            norms = [_norm(hucre(r, c)) for c in range(ncols)]
            ham = [("" if hucre(r, c) is None else str(hucre(r, c)).strip()) for c in range(ncols)]
            satir_bos = not any(ham)

            # (1) Yeni kişi bloğu göstergesi → isim/başlık tamponunu sıfırla
            if any(n in ("sicilno", "kartno") for n in norms):
                isim, ad_part, soyad_part, kolon = None, None, None, None

            # (2) İsim etiketlerini yakala (birleşik ya da ayrı)
            for c, n in enumerate(norms):
                if not n:
                    continue
                if n in ("ad", "adi"):
                    v = sag_deger(r, c)
                    if v:
                        ad_part = v
                elif n in ("soyad", "soyadi"):
                    v = sag_deger(r, c)
                    if v:
                        soyad_part = v
                elif ("ad" in n and "soyad" in n):          # 'adisoyadi' birleşik
                    v = sag_deger(r, c)
                    if v:
                        isim = v
            if not isim and ad_part and soyad_part:
                isim = f"{ad_part} {soyad_part}"

            # (3) Veri başlık satırı mı? bare 'tarih' + ('giris' veya 'cikis')
            idx_tarih = next((c for c, n in enumerate(norms) if n == "tarih"), None)
            idx_giris = next((c for c, n in enumerate(norms) if "giris" in n and "tarih" not in n), None)
            idx_cikis = next((c for c, n in enumerate(norms) if "cikis" in n and "tarih" not in n), None)
            if idx_tarih is not None and (idx_giris is not None or idx_cikis is not None):
                idx_durum = next((c for c, n in enumerate(norms) if "durum" in n), None)
                kolon = {"tarih": idx_tarih, "giris": idx_giris,
                         "cikis": idx_cikis, "durum": idx_durum}
                continue  # başlık satırı, veri değil

            # (4) Veri satırı — geçerli sütun haritası + tarih hücresi tarihe benziyorsa
            if kolon and not satir_bos:
                tarih_parsed = _blok_tarih_coz(hucre(r, kolon["tarih"]))
                if not tarih_parsed:
                    continue
                durumu = _norm(hucre(r, kolon["durum"])) if kolon["durum"] is not None else ""
                if any(x.replace(" ", "") in durumu for x in LEAVE):
                    continue
                giris_str = str(hucre(r, kolon["giris"]) or "").strip() if kolon["giris"] is not None else ""
                cikis_str = str(hucre(r, kolon["cikis"]) or "").strip() if kolon["cikis"] is not None else ""
                if not giris_str or giris_str in ("-", "nan") or not cikis_str or cikis_str in ("-", "nan"):
                    continue
                kayitlar.append({
                    "ad_soyad": (isim or "").strip(),
                    "tarih": tarih_parsed,
                    "giris": giris_str,
                    "cikis": cikis_str,
                })
                if isim:
                    isci_isimleri.add(isim.strip())

        if not kayitlar:
            return None, "Bloklu tabloda geçerli kayıt bulunamadı (sadece başlık/boş satırlar)"

        df = pd.DataFrame(kayitlar)
        df["tarih"] = pd.to_datetime(df["tarih"], errors="coerce")
        df = df.dropna(subset=["tarih"])
        df = df.sort_values(by=["ad_soyad", "tarih"]).reset_index(drop=True)

        return df[["ad_soyad", "tarih", "giris", "cikis"]], \
            f"[BLOCKED] {max(len(isci_isimleri), 1)} kişi, {len(df)} gün okundu"

    except Exception as e:
        return None, f"Blok parse hatası: {str(e)}"


def tatil_takvimi_getir(yillar):
    """Verilen yıl(lar) için UBGT ve Arife tarih kümelerini üretir.

    Sabit ulusal bayramlar her yıl için programatik olarak eklenir; dini
    bayramlar (Ramazan/Kurban) config.DINI_BAYRAMLAR'dan okunur. Dini bayram
    verisi tanımlı olmayan yıllar 'eksik_yillar' listesinde döndürülür; çağıran
    taraf bu yıllar için kullanıcıyı uyarır (sessiz eksik denetim yapmaz).

    Döndürür: (ubgt_set, arife_set, eksik_yillar)
    """
    ubgt = set()
    arife = set()
    eksik_yillar = []
    for yil in sorted({int(y) for y in yillar}):
        for ay, gun in config.SABIT_ULUSAL_TATILLER:
            ubgt.add(f"{yil}-{ay:02d}-{gun:02d}")
        # Sabit yarım-gün arifeler (ör. 28 Ekim) — tatil 13:00'te başlar
        for ay, gun in getattr(config, "SABIT_ULUSAL_ARIFELER", []):
            arife.add(f"{yil}-{ay:02d}-{gun:02d}")
        dini = config.DINI_BAYRAMLAR.get(yil)
        if dini:
            ubgt |= set(dini.get("ubgt", set()))
            arife |= set(dini.get("arife", set()))
        else:
            eksik_yillar.append(yil)
    return ubgt, arife, eksik_yillar

_GUN_ADLARI = {"pazartesi", "sali", "carsamba", "persembe", "cuma", "cumartesi", "pazar",
                "monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"}


def _tarih_gibi(deger):
    """Hücre GERÇEKTEN tarih mi? (Sadece sayı olan hücreler tarih sayılmaz.)

    pd.to_datetime tek başına '8' gibi düz sayıları da tarihe çevirdiği için
    sütun tespitinde yanlış pozitif üretir. Burada ayraçlı ya da Türkçe ay adlı
    gerçek tarih biçimleri aranır.
    """
    if isinstance(deger, (datetime, pd.Timestamp)):
        return True
    if hasattr(deger, "year") and hasattr(deger, "month"):   # datetime.date
        return True
    s = str(deger).strip()
    if not s or s.lower() in ("nan", "nat", "-", "none"):
        return False
    if re.match(r"^\d{1,2}[./\-]\d{1,2}[./\-]\d{2,4}\b", s):      # 01.01.2026
        return True
    if re.match(r"^\d{4}[./\-]\d{1,2}[./\-]\d{1,2}\b", s):        # 2026-01-01
        return True
    if tarih_string_parse_et(s):                                  # 1 Ocak 2026
        return True
    return False


def _saat_gibi(deger):
    """Hücre saat (HH:MM) ya da 'HH:MM - HH:MM' aralığı mı?"""
    if hasattr(deger, "hour") and hasattr(deger, "minute") and not hasattr(deger, "year"):
        return True   # datetime.time
    s = str(deger).strip()
    if not s or s.lower() in ("nan", "nat", "-", "none"):
        return False
    return bool(re.search(r"\b\d{1,2}:\d{2}\b", s))


def _isim_gibi(deger):
    """Hücre kişi adı gibi mi? (harf içerir, rakam/tarih/saat/gün adı değil)"""
    s = str(deger).strip()
    if len(s) < 3 or s.lower() in ("nan", "nat", "-", "none"):
        return False
    if _tarih_gibi(s) or _saat_gibi(s):
        return False
    if any(ch.isdigit() for ch in s):
        return False
    if sutun_ismini_normalize_et(s) in _GUN_ADLARI:
        return False
    return sum(ch.isalpha() for ch in s) >= 3


def sutun_profili(df, ornek=200):
    """Her sütunun İÇERİĞİNİ inceleyip 'ne olduğunu' oransal olarak çıkarır.

    Başlık isimleri güvenilmez olabildiği için (yazım farkı, boş başlık, yanlış
    başlık satırı) sütunun gerçekten ne taşıdığına bakılır. Döner:
      {sutun: {"tarih": 0..1, "saat": 0..1, "isim": 0..1, "dolu": adet, "tekil": adet}}
    """
    profil = {}
    for kol in df.columns:
        try:
            seri = df[kol].dropna()
        except Exception:
            continue
        seri = seri[seri.astype(str).str.strip().ne("")]
        if len(seri) > ornek:
            seri = seri.head(ornek)
        n = len(seri)
        if n == 0:
            profil[kol] = {"tarih": 0.0, "saat": 0.0, "isim": 0.0, "dolu": 0, "tekil": 0}
            continue
        t = sum(1 for v in seri if _tarih_gibi(v))
        s = sum(1 for v in seri if _saat_gibi(v))
        i = sum(1 for v in seri if _isim_gibi(v))
        profil[kol] = {
            "tarih": t / n, "saat": s / n, "isim": i / n,
            "dolu": n, "tekil": int(seri.astype(str).nunique()),
        }
    return profil


def sutun_ismini_normalize_et(sutun_adi):
    """Sütun isimlerindeki tüm boşlukları, Türkçe karakterleri ve özel işaretleri tamamen yok eder."""
    if not isinstance(sutun_adi, str):
        return ""
    temiz_metin = sutun_adi.lower().strip()
    donusum_harita = str.maketrans("çğıöşü", "cgiosu")
    temiz_metin = temiz_metin.translate(donusum_harita)
    karakterler = [" ", "-", "_", "/", "\\", ".", ",", ":", ";", "(", ")", "[", "]", "{", "}", "\n", "\t"]
    for k in karakterler:
        temiz_metin = temiz_metin.replace(k, "")
    return temiz_metin

def en_yakin_vardiyayi_bul(giris_str, vardiyalar):
    """İşçinin ham giriş saatine göre sistemde tanımlanmış en yakın vardiya adını bulur."""
    if not vardiyalar:
        return "Belirsiz Vardiya"
    try:
        g_temiz = str(giris_str).strip().split()[-1][:5]
        g_dt = datetime.strptime(g_temiz, "%H:%M")
        
        en_yakin_v_adi = "Belirsiz Vardiya"
        en_kucuk_fark = float("inf")
        
        for v_adi, v_saatleri in vardiyalar.items():
            v_basla_dt = datetime.strptime(v_saatleri["basla"], "%H:%M")
            fark = abs((g_dt - v_basla_dt).total_seconds()) / 60
            if fark > 720: 
                fark = 1440 - fark
                
            if fark < en_kucuk_fark:
                en_kucuk_fark = fark
                en_yakin_v_adi = v_adi
                
        return en_yakin_v_adi
    except:
        return "Belirsiz Vardiya"

def tek_vardiya_hesapla(giris_str, cikis_str, mola_kademeleri):
    """Giriş-çıkış saat farkından molayı düşer, toplam ve gece çalışma sürelerini bulur."""
    saat_formati = "%H:%M"
    try:
        giris_temiz = str(giris_str).strip().split()[-1][:5] if " " in str(giris_str).strip() else str(giris_str).strip()[:5]
        cikis_temiz = str(cikis_str).strip().split()[-1][:5] if " " in str(cikis_str).strip() else str(cikis_str).strip()[:5]
        
        giris = datetime.strptime(giris_temiz, saat_formati)
        cikis = datetime.strptime(cikis_temiz, saat_formati)
    except:
        return 0.0, 0.0, 0.0

    if cikis < giris:
        cikis += timedelta(days=1)

    ham_sure_dakika = (cikis - giris).total_seconds() / 60
    ham_sure_saat = ham_sure_dakika / 60.0

    # Saat eşikleri kullanıcı tarafından ayarlanabilir; verilmezse yasal
    # varsayılanlara (4 / 7.5 / 11 saat) düşülür.
    esik1 = mola_kademeleri.get("esik1", 4.0)
    esik2 = mola_kademeleri.get("esik2", 7.5)
    esik3 = mola_kademeleri.get("esik3", 11.0)
    if ham_sure_saat <= esik1:
        fiili_mola = mola_kademeleri.get("tier1", 15.0)
    elif ham_sure_saat <= esik2:
        fiili_mola = mola_kademeleri.get("tier2", 30.0)
    elif ham_sure_saat <= esik3:
        fiili_mola = mola_kademeleri.get("tier3", 60.0)
    else:
        fiili_mola = mola_kademeleri.get("tier4", 90.0)

    net_sure_dakika = max(0, ham_sure_dakika - fiili_mola)
    net_calisma_saat = round(net_sure_dakika / 60, 2)

    gece_baslangic = datetime.strptime("20:00", saat_formati)
    gece_bitis = datetime.strptime("06:00", saat_formati) + timedelta(days=1)

    kesisim_baslangic = max(giris, gece_baslangic)
    kesisim_bitis = min(cikis, gece_bitis)

    gece_sure_saat = 0.0
    if kesisim_baslangic < kesisim_bitis:
        gece_sure_dakika = (kesisim_bitis - kesisim_baslangic).total_seconds() / 60
        gece_sure_saat = round(gece_sure_dakika / 60, 2)

    return net_calisma_saat, gece_sure_saat, fiili_mola

def ubgt_ve_mesai_kirilimi_hesapla(g_dt, c_dt, fiili_mola_dakika, ubgt_set, arife_set):
    """Giriş ve çıkış zaman damgalarını inceleyerek UBGT ve Arife yevmiye ve fazla mesailerini hesaplar.
    Döndürür:
      yevmiyeler: dict {tarih_str: yevmiye_float} (örn: {"2026-03-19": 0.5, "2026-03-20": 1.0})
      ubgt_fazla_mesai_saat: float (toplam aşan mesai saati)
      ihlaller: list of dicts (saptanan tatil/arife sınır aşımı ihlalleri)
    """
    yevmiyeler = {}
    ubgt_fazla_mesai_saat = 0.0
    ihlaller = []
    
    toplam_brut_saat = (c_dt - g_dt).total_seconds() / 3600
    if toplam_brut_saat <= 0:
        return yevmiyeler, 0.0, ihlaller
        
    net_toplam_saat = max(0, toplam_brut_saat - (fiili_mola_dakika / 60))
    
    # Günleri tespit et
    gun1 = g_dt.date()
    gun2 = c_dt.date()
    
    # Dokunulan tüm günlerin listesi
    gunler = []
    curr = gun1
    while curr <= gun2:
        gunler.append(curr)
        curr += timedelta(days=1)
        
    for gun_date in gunler:
        gun_str = gun_date.strftime("%Y-%m-%d")
        
        # Gün üzerindeki vardiya kesişim penceresi
        start_on_gun = max(g_dt, datetime.combine(gun_date, datetime.min.time()))
        end_on_gun = min(c_dt, datetime.combine(gun_date, datetime.max.time()))
        
        gross_on_gun = (end_on_gun - start_on_gun).total_seconds() / 3600
        if gross_on_gun <= 0:
            continue
            
        holiday_gross_hours = 0.0
        is_holiday = False
        yevmiye_degeri = 0.0
        is_arife = False
        
        if gun_str in ubgt_set:
            is_holiday = True
            yevmiye_degeri = 1.0
            holiday_gross_hours = gross_on_gun
        elif gun_str in arife_set:
            is_arife = True
            yevmiye_degeri = 0.5
            # Arife günü tatil saat 13:00'te başlar
            arife_baslangic = datetime.combine(gun_date, datetime.min.time()) + timedelta(hours=13)
            holiday_start = max(start_on_gun, arife_baslangic)
            holiday_end = end_on_gun
            if holiday_start < holiday_end:
                holiday_gross_hours = (holiday_end - holiday_start).total_seconds() / 3600
                is_holiday = True
                
        if is_holiday and holiday_gross_hours > 0:
            # Oransal net çalışma süresi hesabı
            holiday_net_on_gun = round(net_toplam_saat * (holiday_gross_hours / toplam_brut_saat), 2)
            if holiday_net_on_gun > 0:
                # Resmi/ulusal tatilde (UBGT) çalışma "TATİL ÇALIŞMASI"dır ve
                # yalnızca EK YEVMİYE ödemesi doğurur (tam gün +1, arife +0.5).
                # NOT: Volkan Abi'nin talimatıyla UBGT çalışması İHLAL/UYARI olarak
                # RAPORLANMAZ. Program "resmi tatilde çalışılmıştır, ek yevmiyesini
                # öde" bilgisini yalnızca ücret tablosundaki UBGT ek yevmiye
                # sütununda gösterir; ihlal listesine hiçbir kayıt eklenmez.
                yevmiyeler[gun_str] = yevmiye_degeri

    # ubgt_fazla_mesai_saat artık kullanılmıyor (7.5s kuralı kaldırıldı) → daima 0.
    return yevmiyeler, round(ubgt_fazla_mesai_saat, 2), ihlaller

def onizleme_satirlari(dosya_yolu, sheet_name=None, n=10):
    """Seçili sayfanın ilk n ham satırını (liste-listesi) döndürür — kullanıcı
    'başlık hangi satırda' görsün diye önizleme için. Hata olursa []."""
    try:
        sheet = _sayfa_coz(dosya_yolu, sheet_name)
        grid = _sayfa_grid(dosya_yolu, sheet, nrows=n)
        rows = []
        for r in range(len(grid)):
            rows.append(["" if pd.isna(grid.iat[r, c]) else str(grid.iat[r, c])
                         for c in range(int(grid.shape[1]))])
        return rows
    except Exception:
        return []


def sutunlari_getir(dosya_yolu, baslik_index, sheet_name=None):
    """Belirli bir başlık satır indeksine göre sütun adlarını döndürür.
    Otomatik tespit yanılırsa kullanıcı başlık satırını elle seçtiğinde kullanılır."""
    try:
        sheet = _sayfa_coz(dosya_yolu, sheet_name)
        try:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, engine='calamine',
                               header=baslik_index, nrows=5)
        except Exception:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, header=baslik_index, nrows=5)
        return [str(c).strip() for c in df.columns
                if str(c).strip() and not str(c).startswith("Unnamed:")]
    except Exception:
        return []


def baslik_yapisini_coz(dosya_yolu, sheet_name=None):
    try:
        sheet = _sayfa_coz(dosya_yolu, sheet_name)
        try:
            df_kontrol = pd.read_excel(dosya_yolu, sheet_name=sheet, engine='calamine', header=None, nrows=15)
        except Exception:
            df_kontrol = pd.read_excel(dosya_yolu, sheet_name=sheet, header=None, nrows=15)
        baslik_satir_index = 0

        for idx, satir in df_kontrol.iterrows():
            satir_metni = " ".join([str(val) for val in satir]).lower()
            if any(k in satir_metni for k in ["ad", "personel", "isim", "çalışan", "calisan", "sicil"]) and any(k in satir_metni for k in ["tar", "gün", "date", "zaman", "giriş", "çıkış"]):
                baslik_satir_index = idx
                break

        try:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, engine='calamine', header=baslik_satir_index, nrows=5)
        except Exception:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, header=baslik_satir_index, nrows=5)
        sutunlar = [str(c).strip() for c in df.columns if str(c).strip() and not str(c).startswith("Unnamed:")]

        # Sütun İÇERİĞİNİ de görebilmek için daha çok satır oku (başlık isimleri
        # yanıltıcı olabilir; asıl karar veriye bakılarak verilir).
        try:
            df_veri = pd.read_excel(dosya_yolu, sheet_name=sheet, engine='calamine',
                                    header=baslik_satir_index, nrows=200)
        except Exception:
            try:
                df_veri = pd.read_excel(dosya_yolu, sheet_name=sheet,
                                        header=baslik_satir_index, nrows=200)
            except Exception:
                df_veri = df
        df_veri.columns = df_veri.columns.astype(str).str.strip()
        tahmin = sutunlari_tahmin_et(sutunlar, df_veri)
        return True, baslik_satir_index, sutunlar, tahmin
    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, 0, [], {}


# Başlık ismi ipuçları — puanlama tabanlı (ilk eşleşen değil, EN İYİ eşleşen kazanır)
_BASLIK_IPUCU = {
    "tarih":  [("tarih", 10), ("date", 10), ("gun", 6), ("activitydate", 12), ("zaman", 4)],
    "giris":  [("girissaati", 12), ("giris", 10), ("entry", 8), ("isebaslama", 10),
               ("baslangic", 6), ("in", 2)],
    "cikis":  [("cikissaati", 12), ("cikis", 10), ("exit", 8), ("isbitisi", 10),
               ("bitis", 6), ("out", 2)],
    "ad":     [("adsoyad", 14), ("adisoyadi", 14), ("personeladisoyadi", 16),
               ("personeladi", 13), ("personel", 9), ("calisanadi", 12), ("calisan", 8),
               ("isim", 9), ("name", 9), ("employee", 9), ("adi", 8), ("ad", 7)],
    "soyad":  [("soyadi", 14), ("soyad", 13), ("surname", 10), ("lastname", 10)],
}
# Kesinlikle personel adı OLMAYAN sütunlar (numara/kod alanları)
_AD_YASAK = ("sicil", "kart", "id", "kod", "no", "numara", "tc", "gorev", "departman",
             "birim", "sube", "durum", "aciklama", "mola", "fark", "mesai", "tatil")


def sutunlari_tahmin_et(sutunlar, df_veri=None):
    """Sütunları rol rol tahmin eder: başlık ismi + GERÇEK İÇERİK puanlaması.

    Eski sürüm, isim sütununu bulamayınca körlemesine ilk sütunu ("sutunlar[0]")
    personel adı kabul ediyordu. Tarihin ilk sütun olduğu dosyalarda (ör. bazı
    PDKS çıktıları) bu, personel adının "01.01.2026 Perşembe" olmasına ve
    "geçerli tarih veya çalışan verisi bulunamadı" hatasına yol açıyordu.

    Artık her sütun için hem başlık ismi hem de içerik puanı hesaplanır; roller
    en yüksek puanlı sütuna, çakışmasız biçimde dağıtılır. İçeriği uymayan
    sütuna asla rol atanmaz (boş bırakılır → kullanıcı eşleştirme ekranından
    seçer).
    """
    tahmin = {"ad": "", "soyad": config.SOYAD_BIRLESIK_FLAG, "tarih": "", "giris": "", "cikis": ""}
    if not sutunlar:
        return tahmin

    profil = sutun_profili(df_veri) if df_veri is not None else {}

    def ad_puani(s, rol):
        norm = sutun_ismini_normalize_et(s)
        en_iyi = 0
        for anahtar, p in _BASLIK_IPUCU[rol]:
            if norm == anahtar:
                en_iyi = max(en_iyi, p + 6)     # tam eşleşme
            elif anahtar in norm:
                en_iyi = max(en_iyi, p)
        return en_iyi

    def icerik_puani(s, rol):
        pr = profil.get(s)
        if not pr or pr["dolu"] == 0:
            return 0.0
        if rol == "tarih":
            return 14 * pr["tarih"] - 8 * pr["isim"]
        if rol in ("giris", "cikis"):
            return 14 * pr["saat"] - 10 * pr["tarih"] - 6 * pr["isim"]
        if rol in ("ad", "soyad"):
            return 14 * pr["isim"] - 12 * pr["tarih"] - 12 * pr["saat"]
        return 0.0

    def toplam(s, rol):
        p = ad_puani(s, rol) + icerik_puani(s, rol)
        if rol in ("ad", "soyad"):
            norm = sutun_ismini_normalize_et(s)
            # "Sicil No", "Kart No", "P_ID" gibi kimlik sütunları ad olarak seçilmez
            if any(y in norm for y in _AD_YASAK) and ad_puani(s, rol) < 12:
                p -= 14
        return p

    def _birlesik_mi(kolon):
        """Sütun tek hücrede 'HH:MM - HH:MM' aralığı mı taşıyor?"""
        if df_veri is None or kolon not in df_veri.columns:
            return False
        try:
            ornekler = df_veri[kolon].dropna().head(40)
        except Exception:
            return False
        if len(ornekler) == 0:
            return False
        eslesen = sum(1 for v in ornekler
                      if re.search(r"\d{1,2}:\d{2}\s*[-–/|]\s*\d{1,2}:\d{2}", str(v)))
        return eslesen >= max(1, len(ornekler) * 0.4)

    # Rolleri, en güvenli olandan başlayarak çakışmasız dağıt.
    kullanilan = set()
    for rol, esik in (("tarih", 6.0), ("giris", 6.0), ("cikis", 6.0), ("ad", 6.0), ("soyad", 9.0)):
        # Giriş sütunu tek başına giriş+çıkışı taşıyorsa ayrı çıkış sütunu ARAMA.
        # (Aksi halde 'meal_duration' gibi alakasız bir saat sütunu çıkış sanılıyordu.)
        if rol == "cikis" and tahmin["giris"] and _birlesik_mi(tahmin["giris"]):
            tahmin["cikis"] = config.CIKIS_BIRLESIK_FLAG
            continue
        adaylar = []
        for s in sutunlar:
            if s in kullanilan:
                continue
            # SOYAD asla yalnızca içeriğe bakılarak seçilmez: başlığı gerçekten
            # "Soyad" demiyorsa atanmaz. Aksi halde 'Firma', 'Görev', 'Şube' gibi
            # metin sütunları soyad sanılıp isme ekleniyordu
            # ("AHMET CANIAZ Müşteri Kabul Görevlisi").
            if rol == "soyad" and ad_puani(s, "soyad") <= 0:
                continue
            adaylar.append((toplam(s, rol), s))
        if not adaylar:
            continue
        adaylar.sort(key=lambda t: (-t[0], sutunlar.index(t[1])))
        puan, sec = adaylar[0]
        if puan >= esik:
            tahmin[rol] = sec
            kullanilan.add(sec)

    # Giriş/çıkış tek sütunda birleşik olabilir ("08:00 - 17:00")
    if tahmin["giris"] and not tahmin["cikis"] and _birlesik_mi(tahmin["giris"]):
        tahmin["cikis"] = config.CIKIS_BIRLESIK_FLAG
    if not tahmin["giris"]:
        # "Giriş-Çıkış Saatleri" gibi tek birleşik sütun
        for s in sutunlar:
            if s in kullanilan:
                continue
            norm = sutun_ismini_normalize_et(s)
            if any(h in norm for h in ["giriscikis", "saatleri", "hareket"]):
                tahmin["giris"] = s
                tahmin["cikis"] = config.CIKIS_BIRLESIK_FLAG
                break

    return tahmin

def layout_dedektoru(excel_yolu, sheet_name=None):
    """
    Excel dosyasının layout tipini tespit et: 'tabular' ya da 'blocked'
    BLOKLU: Her işçi için ayrı blok (Row N: Sicil No: | ... | Row N+1: Hesap Grubu: | ... | Row N+2: Header | Row N+3+: Veri)
    TABULAR: Standart tablo formatı (Row 1+: Header | Row 2+: Veri)

    sheet_name None ise otomatik seçilen sayfa kullanılır.
    Returns: 'tabular' | 'blocked'
    """
    try:
        sheet = _sayfa_coz(excel_yolu, sheet_name)
        grid = _sayfa_grid(excel_yolu, sheet, nrows=30)
        nrows = len(grid)
        ncols = int(grid.shape[1]) if nrows else 0

        etiket_bulundu = False   # üstte metadata etiketi (sicil/kart/adı) var mı
        for r in range(nrows):
            norms = [_norm(grid.iat[r, c]) if not pd.isna(grid.iat[r, c]) else ""
                     for c in range(ncols)]

            # Metadata etiketleri = bloklu göstergesi
            if any(n in ("sicilno", "kartno", "adi", "soyadi") for n in norms) or \
               any(("ad" in n and "soyad" in n) for n in norms):
                etiket_bulundu = True

            # Veri başlık satırı: bare 'tarih' + ('giris' | 'cikis')
            has_tarih = any(n == "tarih" for n in norms)
            has_gc = any((("giris" in n) or ("cikis" in n)) and "tarih" not in n for n in norms)
            if has_tarih and has_gc:
                # Başlık satırında isim kolonu var mı? Varsa TABLO (isim bir sütun).
                isim_kolonu = any(
                    n in ("adsoyad", "adisoyadi", "isim", "personel", "calisan", "name")
                    or ("ad" in n and "soyad" in n)
                    for n in norms)
                if isim_kolonu:
                    return 'tabular'
                # İsim kolonu yok + üstte metadata etiketi → BLOKLU
                return 'blocked' if etiket_bulundu else 'tabular'

        return 'tabular'
    except Exception:
        return 'tabular'  # Fallback

def _eslestirme_tanisi(df, profil, harita, sorunlu_rol):
    """Eşleştirme çözülemediğinde KULLANIŞLI bir hata metni üretir.

    Eski mesaj ("geçerli tarih veya çalışan verisi bulunamadı") kullanıcıya
    neyin yanlış olduğunu söylemiyordu. Burada hangi sütunun seçildiği, o
    sütunda ne bulunduğu ve hangi sütunun seçilmesi gerektiği yazılır.
    """
    etiket = {"tarih": "Tarih", "ad": "Personel Adı",
              "giris": "Giriş Saati", "cikis": "Çıkış Saati"}.get(sorunlu_rol, sorunlu_rol)
    secili = harita.get(sorunlu_rol)
    satirlar = [f"Sütun eşleştirmesi çözülemedi: '{etiket}' sütunu belirlenemedi.", ""]
    if secili:
        pr = profil.get(secili)
        if pr:
            satirlar.append(
                f"Seçilen sütun: '{secili}' → {pr['dolu']} dolu satırın "
                f"%{pr['tarih']*100:.0f}'i tarih, %{pr['saat']*100:.0f}'i saat, "
                f"%{pr['isim']*100:.0f}'i isim görünümünde.")
        else:
            satirlar.append(f"Seçilen sütun: '{secili}' → dosyada bulunamadı.")
    else:
        satirlar.append("Bu rol için hiçbir sütun seçilmemiş.")

    # Dosyada bu role uyan sütun var mı?
    oneriler = []
    for s, pr in profil.items():
        if pr["dolu"] == 0:
            continue
        if sorunlu_rol == "tarih" and pr["tarih"] >= 0.5:
            oneriler.append(f"'{s}' (%{pr['tarih']*100:.0f} tarih)")
        elif sorunlu_rol == "ad" and pr["isim"] >= 0.5:
            oneriler.append(f"'{s}' (%{pr['isim']*100:.0f} isim)")
        elif sorunlu_rol in ("giris", "cikis") and pr["saat"] >= 0.5:
            oneriler.append(f"'{s}' (%{pr['saat']*100:.0f} saat)")
    satirlar.append("")
    if oneriler:
        satirlar.append("Bu role uyan sütun(lar): " + ", ".join(oneriler[:5]))
        satirlar.append("Sütun eşleştirme ekranına dönüp bu sütunu seçin.")
    else:
        satirlar.append("Dosyada bu role uyan hiçbir sütun bulunamadı.")
        satirlar.append("Doğru sayfayı ve başlık satırını seçtiğinizden emin olun; "
                        "başlık satırı yanlışsa tüm sütunlar anlamsız görünür.")
    satirlar.append("")
    satirlar.append("Dosyadaki sütunlar: " + ", ".join(str(c) for c in list(df.columns)[:15]))
    return "\n".join(satirlar)


def pdks_excel_oku_gudumlu(dosya_yolu, baslik_index, harita, sheet_name=None):
    # Sayfayı bir kez çöz (None ise otomatik seç), tüm alt-okumalarda kullan
    sheet = _sayfa_coz(dosya_yolu, sheet_name)

    # Layout dedektörü: Blok mı tabular mı?
    layout = layout_dedektoru(dosya_yolu, sheet_name=sheet)

    if layout == 'blocked':
        df, msg = parse_blocked_tablo(dosya_yolu, sheet_name=sheet)
        if df is not None:
            return df, msg
        # Bloklu parse başarısız → fallback: tabular parse'i dene
        # Layout dedektörü yanlış pozitif yapabilir; tabular olabilir
        # Sütunları otomatik tespit etmeliyiz
        durum, baslik_index, cols, harita = baslik_yapisini_coz(dosya_yolu, sheet_name=sheet)
        if not durum:
            return None, f"Bloklu format başarısız ve tabular fallback da başarısız: sütun yapısı çözülemedi"

    # TABULAR LAYOUT (Mevcut mantık)
    try:
        try:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, engine='calamine', header=baslik_index)
        except Exception:
            df = pd.read_excel(dosya_yolu, sheet_name=sheet, header=baslik_index)
        df.columns = df.columns.astype(str).str.strip()

        # === EŞLEŞTİRME DOĞRULAMA VE OTOMATİK ONARIM ===
        # Kullanıcı (ya da otomatik tahmin) yanlış sütun seçtiyse analiz
        # "geçerli tarih veya çalışan verisi bulunamadı" diye patlıyordu.
        # Artık seçilen sütunun İÇERİĞİ kontrol edilir; uymuyorsa dosyadaki
        # doğru sütun bulunup sessizce düzeltilir ve kullanıcı bilgilendirilir.
        harita = dict(harita or {})
        onarim = []
        profil = sutun_profili(df)

        # Onarım kaynağı: başlık ismi + içerik puanlamasıyla yapılan tam tahmin.
        # (Giriş/Çıkış sırası burada sütun sırasına göre korunur, ters dönmez.)
        _oto = sutunlari_tahmin_et([str(c) for c in df.columns], df)

        def _en_iyi(rol, haric=()):
            aday = _oto.get(rol)
            if aday and aday in df.columns and aday not in haric:
                return aday
            return None

        def _uygun_mu(kolon, rol):
            """Seçilen sütunun içeriği rolüne uyuyor mu?"""
            if not kolon or kolon not in df.columns:
                return False
            pr = profil.get(kolon)
            if not pr or pr["dolu"] == 0:
                return False
            if rol == "tarih":
                return pr["tarih"] >= 0.3
            if rol in ("giris", "cikis"):
                return pr["saat"] >= 0.3 or pr["tarih"] >= 0.3
            if rol == "ad":
                return pr["isim"] >= 0.3 or (pr["tarih"] < 0.3 and pr["saat"] < 0.3)
            return True

        # Rol rol doğrula → gerekiyorsa onar
        for rol, etiket in (("tarih", "Tarih"), ("ad", "Personel"),
                            ("giris", "Giriş"), ("cikis", "Çıkış")):
            secili = harita.get(rol)
            if rol == "cikis" and secili == config.CIKIS_BIRLESIK_FLAG:
                continue
            if _uygun_mu(secili, rol):
                continue
            yedek = _en_iyi(rol, haric={v for k, v in harita.items()
                                        if k != rol and isinstance(v, str)})
            if yedek:
                onarim.append(
                    f"'{etiket}' için seçilen sütun "
                    + (f"('{secili}') bu role uymuyordu" if secili else "boştu")
                    + f"; dosyadaki '{yedek}' sütunu otomatik kullanıldı.")
                harita[rol] = yedek
                # Ad sütunu onarıldıysa SOYAD da bu dosyanın kendi yapısına
                # göre yeniden belirlenir. Aksi halde adı/soyadı ayrı tutan bir
                # dosyada isimler yarım kalıyordu ("AHMET" ← "AHMET CEYHAN").
                if rol == "ad":
                    _oto_soyad = _oto.get("soyad")
                    if _oto_soyad and _oto_soyad != config.SOYAD_BIRLESIK_FLAG \
                            and _oto_soyad in df.columns and _oto_soyad != yedek:
                        harita["soyad"] = _oto_soyad
                        onarim.append(f"'Soyad' için dosyadaki '{_oto_soyad}' "
                                      "sütunu otomatik kullanıldı.")
                    else:
                        harita["soyad"] = config.SOYAD_BIRLESIK_FLAG

        if onarim:
            print("[EŞLEŞTİRME ONARIMI] " + " | ".join(onarim))

        df_yeni = pd.DataFrame()

        secilen_ad = harita.get("ad")
        secilen_soyad = harita.get("soyad")
        if not secilen_ad or secilen_ad not in df.columns:
            return None, _eslestirme_tanisi(df, profil, harita, "ad")
        if secilen_soyad and secilen_soyad != config.SOYAD_BIRLESIK_FLAG and secilen_soyad in df.columns:
            df_yeni["ad_soyad"] = df[secilen_ad].astype(str).str.strip() + " " + df[secilen_soyad].astype(str).str.strip()
        else:
            df_yeni["ad_soyad"] = df[secilen_ad]

        if not harita.get("tarih") or harita.get("tarih") not in df.columns:
            return None, _eslestirme_tanisi(df, profil, harita, "tarih")
        df_yeni["tarih"] = df[harita.get("tarih")]

        secilen_giris = harita.get("giris")
        secilen_cikis = harita.get("cikis")
        if not secilen_giris or secilen_giris not in df.columns:
            return None, _eslestirme_tanisi(df, profil, harita, "giris")

        if secilen_cikis == config.CIKIS_BIRLESIK_FLAG:
            girisler, cikislar = [], []
            for val in df[secilen_giris]:
                val_str = str(val).strip()
                for ayrac in [" - ", "-", "/", "|"]:
                    if ayrac in val_str:
                        parcalar = val_str.split(ayrac)
                        if len(parcalar) >= 2:
                            girisler.append(parcalar[0].strip())
                            cikislar.append(parcalar[1].strip())
                            break
                else:
                    girisler.append("-")
                    cikislar.append("-")
            df_yeni["giris"] = girisler
            df_yeni["cikis"] = cikislar
        else:
            if not secilen_cikis or secilen_cikis not in df.columns:
                return None, _eslestirme_tanisi(df, profil, harita, "cikis")
            df_yeni["giris"] = df[secilen_giris].fillna("-")
            df_yeni["cikis"] = df[secilen_cikis].fillna("-")

        # Otomatik onarım notları motora taşınır (kullanıcı uyarı olarak görür)
        df_yeni.attrs["onarim"] = onarim
        df_yeni.attrs["tani"] = {"profil": profil, "harita": harita,
                                 "sutunlar": [str(c) for c in df.columns]}
        return df_yeni, "Başarılı"
    except Exception as e:
        return None, (f"Excel haritalanırken hata oluştu: {str(e)}\n\n"
                      "Sütun eşleştirme ekranına dönüp Personel / Tarih / Giriş / Çıkış "
                      "sütunlarını elle seçmeyi deneyin.")

def coklu_excel_oku(yollar, baslik_index, harita, sheet_name=None):
    """Birden çok PDKS dosyasını okuyup TEK bir tabloda birleştirir.

    Kullanım amacı: 12 ayın her biri ayrı dosyadaysa (2026-01.xlsx …
    2026-12.xlsx) hepsi birden yüklenip tek denetim olarak incelenebilsin.
    Haftalar dosya sınırlarında değil, dönem başından itibaren kesintisiz
    sayıldığı için ay sonlarında kısmi hafta kalmaz.

    Sütun eşleştirmesi (harita) ilk dosyaya göre yapılır; farklı sütun adları
    taşıyan dosyalarda okuma katmanındaki otomatik onarım devreye girer, yani
    her dosya kendi yapısına göre çözülür.

    Döner: (df, mesaj). df.attrs içinde 'onarim' (uyarılar) ve 'tani' bulunur.
    """
    parcalar, notlar, hatalar = [], [], []
    for yol in yollar:
        ad = os.path.basename(yol)
        try:
            d, msj = pdks_excel_oku_gudumlu(yol, baslik_index, harita, sheet_name=None)
        except Exception as e:
            d, msj = None, str(e)
        if d is None or d.empty:
            hatalar.append(f"• {ad}: {str(msj).splitlines()[0] if msj else 'okunamadı'}")
            continue
        for n in d.attrs.get("onarim", []):
            notlar.append(f"[{ad}] {n}")
        d = d.copy()
        d["_kaynak"] = ad
        parcalar.append(d)

    if not parcalar:
        return None, ("Seçilen dosyaların hiçbiri okunamadı:\n\n" + "\n".join(hatalar))

    df = pd.concat(parcalar, ignore_index=True)

    # NOT: Mükerrer satır ayıklaması ana_analiz_sureci içinde TEK dosya için de
    # yapılır; burada tekrar edilmez.
    df = df.reset_index(drop=True)

    if hatalar:
        notlar.append("Şu dosya(lar) okunamadı ve denetim dışı kaldı:\n" + "\n".join(hatalar))
    notlar.append(f"{len(parcalar)} dosya birleştirildi: "
                  + ", ".join(sorted({str(k) for k in df['_kaynak'].unique()})))

    df = df.drop(columns=["_kaynak"])
    df.attrs["onarim"] = notlar
    df.attrs["tani"] = parcalar[0].attrs.get("tani", {})
    return df, "Başarılı"


def hafta_fm_hesapla(toplam_saat, haftalik_limit):
    """Bir haftanın fazla mesaisini 30 dk kademeli yuvarlama ile hesaplar.

    Döndürür: (hafta_fm_saat, hafta_fm_dakika)
      hafta_fm_saat   -> ondalık saat (örn. 2.5), ücret tablosu hücresi için
      hafta_fm_dakika -> tam dakika (örn. 150), aylık toplama eklemek için

    Not: Daha önce bu mantık ücret tablosu ve aylık toplam için iki ayrı yerde
    birebir kopyalanmıştı; tek fonksiyona alınarak ikisinin daima tutarlı
    kalması garanti edildi.
    """
    if toplam_saat <= haftalik_limit:
        return 0.0, 0

    fazla_mesai_saat = float(toplam_saat) - haftalik_limit
    haftalik_fazla_dakika = round(fazla_mesai_saat * 60)

    saat_kismi = haftalik_fazla_dakika // 60
    dakika_kismi = haftalik_fazla_dakika % 60

    if dakika_kismi > 0:
        if dakika_kismi <= 30:
            dakika_kismi = 30
        else:
            dakika_kismi = 0
            saat_kismi += 1

    return saat_kismi + (dakika_kismi / 60), (saat_kismi * 60) + dakika_kismi


def ana_analiz_sureci(pdks_yolu, mola_kademeleri, sektor, baslik_index, harita, posta_var, vardiya_tanimlari, ozel_durumlar=None, sheet_name=None, donem_bas=None, donem_bit=None):
    """Çalışma ve dinlenme sürelerini analiz eder, yapılandırılmış zengin ihlal nesneleri döndürür."""
    if ozel_durumlar is None:
        ozel_durumlar = {}

    # pdks_yolu tek bir dosya yolu ya da DOSYA LİSTESİ olabilir. Liste
    # verildiğinde tüm dosyalar okunup tek tabloda birleştirilir (12 ay 12 ayrı
    # dosyaysa hepsi birden denetlenebilsin diye).
    if isinstance(pdks_yolu, (list, tuple, set)):
        _yollar = [y for y in pdks_yolu if y]
        if not _yollar:
            return False, "Hiç dosya seçilmedi.", [], []
        if len(_yollar) == 1:
            df_pdks, mesaj = pdks_excel_oku_gudumlu(_yollar[0], baslik_index, harita,
                                                    sheet_name=sheet_name)
        else:
            df_pdks, mesaj = coklu_excel_oku(_yollar, baslik_index, harita,
                                             sheet_name=sheet_name)
    else:
        df_pdks, mesaj = pdks_excel_oku_gudumlu(pdks_yolu, baslik_index, harita,
                                                sheet_name=sheet_name)
    if df_pdks is None:
        return False, mesaj, [], []
    
    # === TARİH SÜTUNUNU ESNEK ÇÖZ ===
    # PDKS tarihleri çok farklı biçimlerde gelir; en zorlusu tarihin yanına
    # Türkçe GÜN ADI eklenmiş olmasıdır ("01.01.2026 Perşembe"). Bu, standart
    # pd.to_datetime'ı bozup TÜM satırları NaT yapar ve "veri bulunamadı"
    # hatasına yol açar. _blok_tarih_coz gün adını ayıklar; Türkçe ay adlı
    # ("1 Mart 2026"), ISO ve sayısal biçimleri de aynı mantıkla çözer.
    _okuma_notlari = list(df_pdks.attrs.get("onarim", []))
    _tani = df_pdks.attrs.get("tani", {})

    _tser = df_pdks["tarih"]
    if pd.api.types.is_datetime64_any_dtype(_tser):
        pass  # Excel tarihi zaten datetime olarak saklamış
    elif _tser.dropna().empty:
        df_pdks["tarih"] = pd.to_datetime(_tser, errors="coerce")
    else:
        df_pdks["tarih"] = pd.to_datetime(_tser.map(_blok_tarih_coz), errors="coerce")

    _ham_satir = len(df_pdks)
    _tarih_bos = int(df_pdks["tarih"].isna().sum())
    df_pdks = df_pdks[df_pdks["tarih"].notna()]
    _isim_oncesi = len(df_pdks)
    df_pdks = df_pdks.dropna(subset=["ad_soyad"])
    df_pdks = df_pdks[df_pdks["ad_soyad"].astype(str).str.strip() != ""]
    _isim_bos = _isim_oncesi - len(df_pdks)

    # Kaynak dosyalarda personel adı alanına yanlışlıkla saat/tarih düşmüş
    # artık satırlar olabiliyor (ör. "19:07 17:07" adında sahte bir personel).
    # Bunlar denetimi kirletmesin diye ayıklanır.
    _bozuk_ad = df_pdks["ad_soyad"].astype(str).map(
        lambda s: _saat_gibi(s) or _tarih_gibi(s))
    _bozuk_adet = int(_bozuk_ad.sum())
    if _bozuk_adet:
        _bozuk_ornek = sorted(set(df_pdks.loc[_bozuk_ad, "ad_soyad"].astype(str)))[:3]
        df_pdks = df_pdks[~_bozuk_ad]

    # === MÜKERRER KAYIT AYIKLAMA (fazla mesai şişmesini önler) ===
    # Aynı personel + aynı tarih + aynı giriş + aynı çıkış = fiziken imkânsız
    # ikinci bir kayıttır (PDKS dışa aktarım artığı ya da aynı verinin iki
    # dosyada birden bulunması). İki kez sayılırsa o günün tamamı haftalık
    # toplama ikinci kez eklenir ve fazla mesai bir vardiya kadar şişer.
    _mukerrer_oncesi = len(df_pdks)
    df_pdks = df_pdks.drop_duplicates(subset=["ad_soyad", "tarih", "giris", "cikis"],
                                      keep="first")
    _mukerrer = _mukerrer_oncesi - len(df_pdks)

    df_pdks = df_pdks.sort_values(by=["ad_soyad", "tarih"]).reset_index(drop=True)

    if df_pdks.empty:
        # Kullanışlı teşhis: hangi aşamada kaç satır düştü, hangi sütun seçilmişti,
        # dosyada bunun yerine hangi sütun seçilmeliydi?
        h = _tani.get("harita", {})
        prof = _tani.get("profil", {})
        msj = ["Eşleştirilen sütunlara göre geçerli veri bulunamadı.", ""]
        msj.append(f"Okunan satır: {_ham_satir}")
        if _tarih_bos:
            msj.append(f"• {_tarih_bos} satır TARİH çözülemediği için düştü "
                       f"(seçilen tarih sütunu: '{h.get('tarih', '-')}').")
        if _isim_bos:
            msj.append(f"• {_isim_bos} satır PERSONEL adı boş olduğu için düştü "
                       f"(seçilen personel sütunu: '{h.get('ad', '-')}').")
        t_oneri = [s for s, p in prof.items() if p.get("dolu") and p.get("tarih", 0) >= 0.5]
        a_oneri = [s for s, p in prof.items() if p.get("dolu") and p.get("isim", 0) >= 0.5]
        msj.append("")
        if t_oneri:
            msj.append("Tarih için uygun sütun(lar): " + ", ".join(f"'{s}'" for s in t_oneri[:5]))
        if a_oneri:
            msj.append("Personel için uygun sütun(lar): " + ", ".join(f"'{s}'" for s in a_oneri[:5]))
        if not t_oneri and not a_oneri:
            msj.append("Dosyada tarih/personel içeren sütun bulunamadı. Yanlış SAYFA ya da "
                       "yanlış BAŞLIK SATIRI seçilmiş olabilir.")
        else:
            msj.append("Sütun eşleştirme ekranına dönüp bu sütunları seçin.")
        if _tani.get("sutunlar"):
            msj.append("")
            msj.append("Dosyadaki sütunlar: " + ", ".join(_tani["sutunlar"][:15]))
        return False, "\n".join(msj), [], []

    # === DENETİM DÖNEMİ FİLTRESİ ===
    # donem_bas / donem_bit "GG.AA.YYYY" biçiminde string (veya None) gelir.
    # Kullanıcı elle girdiyse analiz YALNIZCA bu tarih aralığındaki kayıtlarla
    # yapılır; girmediyse (None) tüm veri kullanılır ve dönem otomatik belirlenir.
    def _donem_tarih_coz(s):
        if not s or not str(s).strip():
            return None
        try:
            return pd.to_datetime(str(s).strip(), format="%d.%m.%Y")
        except Exception:
            try:
                return pd.to_datetime(str(s).strip(), dayfirst=True)
            except Exception:
                return None
    _donem_bas = _donem_tarih_coz(donem_bas)
    _donem_bit = _donem_tarih_coz(donem_bit)
    if _donem_bas is not None:
        df_pdks = df_pdks[df_pdks["tarih"].dt.normalize() >= _donem_bas.normalize()]
    if _donem_bit is not None:
        df_pdks = df_pdks[df_pdks["tarih"].dt.normalize() <= _donem_bit.normalize()]
    df_pdks = df_pdks.reset_index(drop=True)

    if df_pdks.empty:
        return False, ("Girilen denetim dönemi aralığında (başlangıç/bitiş tarihi) hiç kayıt "
                       "bulunamadı. Tarihleri kontrol edin veya boş bırakarak otomatik döneme "
                       "bırakın."), [], []

    # === TATİL TAKVİMİ (verideki yıllara göre) ===
    veri_yillari = sorted(df_pdks["tarih"].dt.year.unique())
    ubgt_set, arife_set, eksik_yillar = tatil_takvimi_getir(veri_yillari)
    uyarilar = []
    for _n in _okuma_notlari:
        # Sütun onarımı olan notlar uyarı; dosya birleştirme bilgisi düz not.
        if "otomatik kullanıldı" in _n:
            uyarilar.append("SÜTUN OTOMATİK DÜZELTİLDİ: " + _n +
                            " Sonuçlar yanlışsa eşleştirme ekranından sütunu elle seçin.")
        else:
            uyarilar.append(_n)
    if _mukerrer:
        uyarilar.append(
            f"{_mukerrer} satır, birebir aynı kaydın tekrarı olduğu için (aynı personel, "
            "aynı tarih, aynı giriş ve çıkış saati) tek kayda indirildi. Bu satırlar iki kez "
            "sayılsaydı fazla mesai gerçekte olduğundan fazla hesaplanırdı.")
    if _bozuk_adet:
        uyarilar.append(
            f"{_bozuk_adet} satırda personel adı yerine saat/tarih değeri bulunduğu için "
            f"bu satırlar denetim dışı bırakıldı (örn: {', '.join(_bozuk_ornek)}). "
            "Bu, kaynak PDKS dosyasındaki bozuk kayıtlardan kaynaklanır.")
    if eksik_yillar:
        uyarilar.append(
            "DİKKAT: Şu yıl(lar) için dini bayram (Ramazan/Kurban) takvimi tanımlı değil: "
            + ", ".join(str(y) for y in eksik_yillar)
            + ". Bu yıllarda yalnızca sabit ulusal bayramlar denetlenmiştir; "
              "Ramazan/Kurban ihlalleri YAKALANMAMIŞ olabilir. Takvimi config.py "
              "içindeki DINI_BAYRAMLAR sözlüğüne ekleyin."
        )

    atlanan_satir = 0  # UBGT/dinlenme/vardiya işlenemeyen satır sayısı

    toplam_sureler, gece_sureler, gunluk_ihlaller_excel = [], [], []
    ihlal_listesi = []
    
    # Kişi bazlı UBGT takip sayaçları
    calisan_ubgt_yevmiye = {}
    calisan_ubgt_mesai = {}

    # Kişi bazlı Hafta Tatili hak ediş sayaçları
    calisan_ht_ek_yevmiye = {}
    calisan_ht_asan_mesai = {}

    # === ÇOK AYLIK (yıllık) DOSYA DESTEĞİ ===
    # 12 aylık tek bir PDKS dosyası yüklenebilsin diye UBGT mesaisi ve hafta
    # tatili yevmiyeleri AY BAZINDA da biriktirilir. Böylece sonuç ekranında
    # dönem (ay) seçilerek o aya ait hak edişler ayrı ayrı görülebilir.
    calisan_ubgt_mesai_ay = {}   # {calisan: {"2026-01": saat, ...}}
    calisan_ht_ay = {}           # {calisan: {"2026-01": yevmiye, ...}}

    # Kişi bazlı HAFTA TATİLİ (7 gün aralıksız çalışma) sayaçları — Md. 46.
    # Hafta tatili artık "Pazar" gününe bağlı DEĞİLDİR; işçinin dinlenmeden
    # kaç gün arka arkaya çalıştığı sayılır.
    calisan_ardisik_gun = {}          # ardışık çalışılan gün sayısı
    calisan_son_calisma_tarihi = {}   # en son fiilen çalışılan tarih

    # Kişi bazlı ardışık gece vardiyası ve tarih takip sayaçları
    calisan_gece_sayac = {}
    son_tarih_takip = {}
    
    son_cikis_takip = {}
    son_vardiya_takip = {}

    for idx, satir in enumerate(df_pdks.itertuples(index=False)):
        calisan = satir.ad_soyad
        tarih_str = satir.tarih.strftime('%d.%m.%Y')
        g_saat = satir.giris
        c_saat = satir.cikis
        
        toplam_s, gece_s, fiili_mola = tek_vardiya_hesapla(g_saat, c_saat, mola_kademeleri)
        toplam_sureler.append(toplam_s)
        gece_sureler.append(gece_s)

        if calisan not in calisan_ubgt_yevmiye:
            calisan_ubgt_yevmiye[calisan] = {}
            calisan_ubgt_mesai[calisan] = 0.0
            
        if calisan not in calisan_ht_ek_yevmiye:
            calisan_ht_ek_yevmiye[calisan] = 0.0
            calisan_ht_asan_mesai[calisan] = 0.0
            calisan_ardisik_gun[calisan] = 0
            calisan_son_calisma_tarihi[calisan] = None

        calisan_ubgt_mesai_ay.setdefault(calisan, {})
        calisan_ht_ay.setdefault(calisan, {})
        _ay_anahtari = satir.tarih.strftime("%Y-%m")   # kaydın ait olduğu ay

        if calisan not in calisan_gece_sayac:
            calisan_gece_sayac[calisan] = 0
            son_tarih_takip[calisan] = None

        # === HAFTA TATİLİ DENETİMİ: 7 GÜN ARALIKSIZ ÇALIŞMA (Md. 46) ===
        # "Pazar = hafta tatili" varsayımı KALDIRILMIŞTIR. 4857 S.K. Md. 46 uyarınca
        # işçiye her yedi günlük dilimde kesintisiz en az 24 saat dinlenme (hafta
        # tatili) verilmelidir. Hafta tatilinin HANGİ GÜNE denk geldiği önemli
        # değildir; önemli olan işçinin dinlenmeden kaç gün ARKA ARKAYA çalıştığıdır.
        #   • İşçi çalıştıkça sayaç artar (ardışık günler).
        #   • Bir gün çalışmazsa (veride o güne kayıt yoksa / 0 saat = dinlenme)
        #     ardışıklık kırılır ve sayaç yeniden 1'den başlar.
        #   • Sayaç 7'ye ulaşırsa → hafta tatili kullandırılmamıştır: o gün, çalışılan
        #     saate BAKILMAKSIZIN (1 dk bile olsa) hafta tatili çalışması sayılır;
        #     İHLAL üretilir, hak edişe TAM hafta tatili yevmiyesi eklenir ve yeni
        #     yedi günlük dilim için sayaç sıfırlanır.
        if toplam_s > 0:
            onceki_calisma = calisan_son_calisma_tarihi.get(calisan)
            gun_farki = (satir.tarih - onceki_calisma).days if onceki_calisma is not None else None
            if gun_farki == 0:
                pass  # aynı güne ait mükerrer kayıt — sayaç değişmez
            else:
                calisan_ardisik_gun[calisan] = (
                    calisan_ardisik_gun[calisan] + 1 if gun_farki == 1 else 1)
                calisan_son_calisma_tarihi[calisan] = satir.tarih

                if calisan_ardisik_gun[calisan] >= 7:
                    # Tam hafta tatili yevmiyesi (1.5 gün → toplam 2.5 yevmiye)
                    calisan_ht_ek_yevmiye[calisan] += 1.5
                    calisan_ht_ay[calisan][_ay_anahtari] = calisan_ht_ay[calisan].get(_ay_anahtari, 0.0) + 1.5
                    ihlal_listesi.append({
                        "personel": calisan,
                        "tarih": tarih_str,
                        "tip": "Hafta Tatili Kullandırılmadı (7 Gün Aralıksız Çalışma)",
                        "kategori": config.KAT_HAFTA_TATILI,
                        "detay": f"{calisan} isimli personel, yasal hafta tatili kullandırılmaksızın "
                                 f"kesintisiz 7 gün çalışmıştır. 7. gün olan {tarih_str} tarihinde "
                                 f"hafta tatili (kesintisiz 24 saat dinlenme) kullandırılmamıştır. Bu "
                                 f"gün, çalışılan saate bakılmaksızın (1 dakika bile olsa) hafta tatili "
                                 f"çalışması sayılır ve işçi bu güne ait TAM hafta tatili yevmiyesini "
                                 f"hak eder; kısmi/oransal ödeme yapılamaz.",
                        "gerekce": "KANUNİ GEREKÇE:\n4857 Sayılı İş Kanunu Madde 46 uyarınca işçilere, "
                                 "tatil gününden önce kesintisiz çalışmış olmaları koşuluyla, yedi günlük "
                                 "bir zaman dilimi içinde kesintisiz en az yirmidört saat dinlenme (hafta "
                                 "tatili) verilmesi zorunludur. Yargıtay içtihatları uyarınca hafta "
                                 "tatilinde bir dakika dahi çalışılsa o gün çalışılmış sayılır ve işçi, o "
                                 "günün ücretine ek olarak çalışması karşılığı ilave ücrete (toplam 2.5 "
                                 "yevmiye) hak kazanır; saat esaslı kısmi ödeme yapılamaz."
                    })
                    calisan_ardisik_gun[calisan] = 0  # yeni 7 günlük dilim başlar

        excel_ihlal_metni = ""
        aktuel_vardiya_adi = en_yakin_vardiyayi_bul(g_saat, vardiya_tanimlari)

        # === ARDIŞIK GECE VARDİYASI TAKİBİ ===
        tarih_koku = satir.tarih
        prev_tarih = son_tarih_takip[calisan]
        if aktuel_vardiya_adi == "Gece Vardiyası":
            if prev_tarih is None:
                calisan_gece_sayac[calisan] = 1
            else:
                day_diff = (tarih_koku - prev_tarih).days
                if day_diff == 1:
                    calisan_gece_sayac[calisan] += 1
                elif day_diff > 1:
                    calisan_gece_sayac[calisan] = 1
        else:
            calisan_gece_sayac[calisan] = 0
            
        son_tarih_takip[calisan] = tarih_koku
        
        if calisan_gece_sayac[calisan] > 2:
            ihlal_listesi.append({
                "personel": calisan,
                "tarih": tarih_str,
                "tip": "Vardiya Rotasyon Düzeni İhlali",
                "kategori": config.KAT_VARDIYA_ROTASYON,
                "detay": f"{calisan} isimli personel, {tarih_str} tarihi itibarıyla üst üste {calisan_gece_sayac[calisan]} gün boyunca Gece Vardiyasında çalıştırılarak yasal üst sınır olan ardışık 2 gece sınırını aşmıştır.",
                "gerekce": "KANUNİ GEREKÇE:\nPostalar Halinde İşçi Çalıştırılarak Yürütülen İşlere İlişkin Yönetmelik Madde 7 uyarınca; işçiler gece postalarında üst üste en fazla iki gece çalıştırılabilir. Gece ve gündüz postalarının dönüşümlü olarak en geç iki haftada bir değiştirilmesi zorunludur."
            })

        try:
            g_temiz = str(g_saat).strip().split()[-1][:5] if " " in str(g_saat).strip() else str(g_saat).strip()[:5]
            c_temiz = str(c_saat).strip().split()[-1][:5] if " " in str(c_saat).strip() else str(c_saat).strip()[:5]
            
            tarih_koku = satir.tarih
            aktuel_giris_dt = datetime.combine(tarih_koku.date(), datetime.strptime(g_temiz, "%H:%M").time())
            gun_kayma = 1 if datetime.strptime(c_temiz, "%H:%M") < datetime.strptime(g_temiz, "%H:%M") else 0
            aktuel_cikis_dt = datetime.combine(tarih_koku.date(), datetime.strptime(c_temiz, "%H:%M").time()) + timedelta(days=gun_kayma)
            
            # === RESMİ TATİL VE BAYRAM (UBGT) ANALİZ MOTORU ===
            yevmiyeler, u_mesai, ihlaller = ubgt_ve_mesai_kirilimi_hesapla(aktuel_giris_dt, aktuel_cikis_dt, fiili_mola, ubgt_set, arife_set)
            if yevmiyeler:
                for y_gun, y_val in yevmiyeler.items():
                    calisan_ubgt_yevmiye[calisan][y_gun] = max(calisan_ubgt_yevmiye[calisan].get(y_gun, 0.0), y_val)
                    
            for ihl in ihlaller:
                ihlal_listesi.append({
                    "personel": calisan,
                    "tarih": ihl["tarih"],
                    "tip": ihl["tip"],
                    "kategori": ihl.get("kategori", config.KAT_UBGT),
                    "seviye": ihl.get("seviye", "ihlal"),   # UBGT artık 'uyari' (risk)
                    "detay": f"{calisan} isimli personel, " + ihl["detay_ek"],
                    "gerekce": ihl["gerekce"]
                })
                
            if u_mesai > 0:
                calisan_ubgt_mesai[calisan] += u_mesai
                calisan_ubgt_mesai_ay[calisan][_ay_anahtari] = (
                    calisan_ubgt_mesai_ay[calisan].get(_ay_anahtari, 0.0) + u_mesai)

            # Ardışık Dinlenme Kontrolleri
            if calisan in son_cikis_takip:
                onceki_cikis_dt = son_cikis_takip[calisan]
                onceki_vardiya_adi = son_vardiya_takip.get(calisan, "Belirsiz Vardiya")
                dinlenme_saat = (aktuel_giris_dt - onceki_cikis_dt).total_seconds() / 3600
                
                # Kesintisiz dinlenme kuralı ÇALIŞMA TÜRÜNE göre değişir:
                #  • Postalı (vardiyalı) çalışma → yalnız 11s kuralı (Md. 69).
                #    12s'nin altında kaldı diye AYRICA ceza YAZILMAZ.
                #  • Postasız (normal) çalışma → 12s kuralı (Md. 68).
                #
                # 11 saat dinlenme kuralı (Md. 69) SADECE 3 veya daha fazla
                # vardiyalı sistemde denetlenir. 2 vardiyalı (12'şer saat) düzende
                # işçi işten çıkınca doğal olarak ~12 saat dinlenir; dinlenmenin
                # 11 saatin altına düşmesi ancak ÇİFT VARDİYA (13-14 saat kesintisiz
                # çalışma) ile mümkündür ki bu durum zaten 'Günlük 11 saat aşımı
                # (Md. 63)' olarak cezalandırılır. Mükerrer (çifte) ceza üretip
                # raporu şişirmemek için 2 (veya daha az) vardiyada 11s kontrolü
                # YAPILMAZ.
                vardiya_sayisi = len(vardiya_tanimlari) if vardiya_tanimlari else 0
                if dinlenme_saat > 0:
                    if posta_var:
                        if vardiya_sayisi >= 3 and dinlenme_saat < 11:
                            excel_ihlal_metni += f"Vardiya değişim arası yasal 11 saatlik dinlenme ihlali. "
                            ihlal_listesi.append({
                                "personel": calisan, "tarih": tarih_str, "tip": "Vardiya Geçiş Süresi İhlali (11 Saat)", "kategori": config.KAT_DINLENME_11,
                                "detay": f"{calisan} isimli personel, {tarih_str} tarihinde bir önceki [{onceki_vardiya_adi}] vardiyasından çıkış yaptıktan sonra kesintisiz olarak sadece {saat_dk_metni(dinlenme_saat)} dinlenebilmiş ve doğrudan yeni [{aktuel_vardiya_adi}] vardiyasına başlatılmıştır.",
                                "gerekce": "KANUNİ GEREKÇE:\nPostalar Halinde İşçi Çalıştırılarak Yürütülen İşlere İlişkin Yönetmelik Madde 9 uyarınca; posta değişimlerinde işçiler kesintisiz en az 11 saat dinlendirilmeden başka bir postada (vardiyada) çalıştırılamaz."
                            })
                    else:
                        if dinlenme_saat < 12:
                            excel_ihlal_metni += f"Mesailer arası yasal 12 saatlik dinlenme ihlali. "
                            ihlal_listesi.append({
                                "personel": calisan, "tarih": tarih_str, "tip": "Mesailer Arasi Dinlenme Eksikligi (12 Saat)", "kategori": config.KAT_DINLENME_12,
                                "detay": f"{calisan} isimli personel, {tarih_str} tarihinde iki ardışık mesai günü arasında yasal 12 saatlik asgari dinlenme barajını dolduramamıştır. Personelin fiili dinlenme süresi {saat_dk_metni(dinlenme_saat)}.",
                                "gerekce": "KANUNİ GEREKÇE:\n4857 Sayılı İş Kanunu Madde 68 uyarınca, postalar halinde çalışma DIŞINDAKI normal düzende işçinin iki mesaisi arasında kesintisiz en az 12 saat dinlenme sağlanmalıdır."
                            })
            
            son_cikis_takip[calisan] = aktuel_cikis_dt
            son_vardiya_takip[calisan] = aktuel_vardiya_adi
        except Exception:
            # Saat formatı beklenmedik olan satır: UBGT/dinlenme/vardiya geçiş
            # denetimleri bu satır için yapılamadı. Sessizce yutmak yerine sayıp
            # rapor sonunda "N satır işlenemedi" olarak kullanıcıya bildiriyoruz.
            atlanan_satir += 1

        # === GÜNLÜK ÇALIŞMA SINIR KONTROLLERİ VE ÖZEL DURUM OVERRIDE ===
        od_durumu = ozel_durumlar.get(calisan)
        if od_durumu == "Gebe":
            gunluk_limit = 7.5
        elif od_durumu == "Emziren":
            gunluk_limit = 6.0
        else:
            gunluk_limit = 7.5 if sektor == "Madencilik" else 11.0
            
        if toplam_s > gunluk_limit:
            if od_durumu == "Gebe":
                excel_ihlal_metni += f"Gebe çalışan günlük 7.5 saat sınırı aşılmış ({saat_dk_metni(toplam_s)}). "
                ihlal_listesi.append({
                    "personel": calisan, "tarih": tarih_str, "tip": "Gebe Çalışan 7.5 Saat Sınırı Aşımı", "kategori": config.KAT_GEBE,
                    "detay": f"{calisan} (Gebe) isimli personel {tarih_str} tarihinde günlük net {saat_dk_metni(toplam_s)} çalışarak yasal sınırı aşmıştır.",
                    "gerekce": "KANUNİ GEREKÇE:\nGebe veya Emziren Kadınların Çalıştırılma Şartlarıyla Emzirme Odaları ve Çocuk Bakım Yurtlarına İlişkin Yönetmelik Madde 9 uyarınca; gebe çalışanların günde 7.5 saatten fazla çalıştırılması kesinlikle yasaktır."
                })
            elif od_durumu == "Emziren":
                excel_ihlal_metni += f"Emziren çalışan günlük 6 saat sınırı aşılmış ({saat_dk_metni(toplam_s)}). "
                ihlal_listesi.append({
                    "personel": calisan, "tarih": tarih_str, "tip": "Emziren Çalışan 6 Saat Sınırı Aşımı", "kategori": config.KAT_EMZIREN,
                    "detay": f"{calisan} (Emziren) isimli personel {tarih_str} tarihinde günlük net {saat_dk_metni(toplam_s)} çalışarak yasal sınırı aşmıştır.",
                    "gerekce": "KANUNİ GEREKÇE:\nGebe veya Emziren Kadınların Çalıştırılma Şartlarıyla Emzirme Odaları ve Çocuk Bakım Yurtlarına İlişkin Yönetmelik Madde 9 uyarınca; emziren çalışanların analık izni bitiminden itibaren ilk 6 ay günde 6 saatten fazla çalıştırılması yasaktır."
                })
            else:
                excel_ihlal_metni += f"Günlük {gunluk_limit:g} saat sınırı aşılmış ({saat_dk_metni(toplam_s)}). "
                ihlal_listesi.append({
                    "personel": calisan, "tarih": tarih_str, "tip": f"Gunluk {gunluk_limit:g} Saat Siniri Asimi", "kategori": config.KAT_GUNLUK_SINIR,
                    "detay": f"{calisan} isimli personel {tarih_str} tarihinde saat {saat_metni(g_saat)}'de mesaiye başlamış ve saat {saat_metni(c_saat)}'de işten çıkış yapmıştır. Günlük net çalışma süresi mola düşüldükten sonra {saat_dk_metni(toplam_s)} olarak saptanmıştır.",
                    "gerekce": f"KANUNI GEREKCE:\n4857 Sayılı İş Kanunu Madde 63 uyarınca, yer altı maden işlerinde günlük çalışma süresi ara dinlenmeler hariç 7.5 saati aşamaz. Bu sınırın aşılması durumunda idari para cezası ve işçi haklı fesih sebebi doğmaktadır." if sektor == "Madencilik" else f"KANUNI GEREKCE:\n4857 Sayılı İş Kanunu Madde 63 uyarınca, günlük çalışma süresi her ne şekilde olursa olsun 11 saati aşamaz. Bu sınırın aşılması durumunda idari para cezası ve işçi haklı fesih sebebi doğmaktadır."
                })
            
        gece_istisna_sektor = sektor in ["Sağlık", "Turizm", "Güvenlik"]
        if gece_s > 7.5:
            if gece_istisna_sektor:
                # CEZA DEĞİL — yazılı onay hatırlatması. Bu sektörlerde gece 7.5s aşımı
                # işçinin YAZILI ONAYI ile mümkündür; program onayın varlığını bilemez,
                # bu yüzden müfettişe "Onaylı mı?" uyarısı çıkarır (idari cezaya dahil değil).
                excel_ihlal_metni += f"Gece 7.5s aşımı — yazılı onay denetimi gerekli ({saat_dk_metni(gece_s)}). "
                ihlal_listesi.append({
                    "personel": calisan, "tarih": tarih_str, "tip": "Gece 7.5s Aşımı — Yazılı Onay Denetimi", "kategori": config.KAT_GECE_ONAY,
                    "seviye": "uyari",
                    "detay": f"{calisan} isimli personel {tarih_str} tarihindeki gece çalışmasında saat {saat_metni(g_saat)} - {saat_metni(c_saat)} arasında görev yapmıştır. Gece dönemine (20:00 - 06:00) isabet eden net çalışma süresi {saat_dk_metni(gece_s)}. {sektor} sektöründe gece çalışmasının 7.5 saati aşması, işçinin YAZILI ONAYI şartıyla mümkündür. Bu personel için yazılı onay belgesinin varlığını doğrulayın; onay yoksa bu bir ihlaldir.",
                    "gerekce": f"KANUNI GEREKÇE:\n4857 Sayılı İş Kanunu Madde 69 uyarınca gece çalışması kural olarak 7.5 saati geçemez; ancak sağlık, turizm ve özel güvenlik gibi işlerin niteliği gereği kesintisiz sürdürülmesi zorunlu hizmetlerde işçinin yazılı onayı alınmak kaydıyla bu süre aşılabilir. {sektor} sektörü bu istisna kapsamındadır. Yazılı onayın bulunmaması halinde durum ihlal teşkil eder. (Not: Gece çalışması olsa dahi günlük mutlak 11 saat sınırı yine aşılamaz.)"
                })
            else:
                excel_ihlal_metni += f"Gece 7.5 saat sınırı aşılmış ({saat_dk_metni(gece_s)}). "
                ihlal_listesi.append({
                    "personel": calisan, "tarih": tarih_str, "tip": "Gece 7.5 Saat Calisma Siniri Asimi", "kategori": config.KAT_GECE,
                    "detay": f"{calisan} isimli personel {tarih_str} tarihindeki gece çalışmasında saat {saat_metni(g_saat)} - {saat_metni(c_saat)} arasında görev yapmıştır. Gece dönemine (20:00 - 06:00) isabet eden net çalışma süresi {saat_dk_metni(gece_s)} olarak saptanmıştır.",
                    "gerekce": f"KANUNI GEREKÇE:\n4857 Sayılı İş Kanunu Madde 69 uyarınca, işçilerin gece çalışmaları günde yedi buçuk saati geçemez. Şirketinizin dahil olduğu {sektor} profesyonel faaliyet alanı muafiyet kapsamında yer almamaktadır."
                })
            
        gunluk_ihlaller_excel.append(excel_ihlal_metni if excel_ihlal_metni else "Normal")

    df_pdks["Net Çalışma Süresi (Saat)"] = toplam_sureler
    df_pdks["Gece Çalışma Süresi (Saat)"] = gece_sureler
    df_pdks["Günlük İhlal Durumu"] = gunluk_ihlaller_excel
    # === HAFTALIK GRUPLAMA: DÖNEM BAŞINDAN 7'ŞER GÜNLÜK BLOKLAR ===
    # ISO takvim haftası (Pzt–Paz), ay ortasında başlayan bir günde (örn. 1 Temmuz
    # = Çarşamba) kısmi haftaları böler ve haftalık çalışmayı EKSİK hesaplayarak
    # fazla mesaiyi kaçırırdı. Bunun yerine haftalar, denetim döneminin İLK
    # GÜNÜNDEN itibaren 7'şer günlük ardışık bloklar olarak sayılır
    # (puantaj/bordro yöntemi):  Hafta 1 = 1–7, Hafta 2 = 8–14 ...
    # Dönem başlangıcı OTOMATİK belirlenir: verideki en erken kaydın AYININ 1'i
    # (örn. Temmuz verisi → 1 Temmuz). Böylece hem tablo hem bloklu formatta,
    # kullanıcı hiçbir şey girmeden Volkan Abi'nin istediği hizalama sağlanır.
    # Haftalık gruplama başlangıcı:
    #  • Kullanıcı dönem başlangıcı girdiyse → tam olarak O tarih (ör. 28.07.2026).
    #  • Girmediyse → verideki en erken kaydın ayının 1'i (otomatik).
    #
    # === AY SONUNDA KALAN "KISMİ HAFTA" SORUNU VE ÇÖZÜMÜ ===
    # Tek bir ay yüklendiğinde (ör. yalnız Ocak) 7'şer günlük bloklar
    # 1–7 / 8–14 / 15–21 / 22–28 şeklinde ilerler ve ayın son 3 günü (29–31)
    # yalnızca 3 günlük EKSİK bir blok oluşturur. 3 gün 45 saati aşamayacağı
    # için o günlerin fazla mesaisi ölçülemez; gerçekte o hafta 29 Ocak –
    # 4 Şubat'tır ve fazla mesai ancak Şubat verisiyle birlikte görülebilir.
    #
    # ÇÖZÜM: Dosya ÇOK AYLIK (örn. 12 aylık tüm yıl) yüklendiğinde bloklar
    # ay sınırlarında KESİLMEZ; dönem başından itibaren kesintisiz 7'şer gün
    # olarak devam eder. Böylece 29 Oca – 4 Şub tek ve TAM bir hafta olur,
    # hiçbir gün dışarıda kalmaz. Her blok, BAŞLANGIÇ gününün ayına yazılır
    # (29 Oca – 4 Şub bloğu → Ocak dönemine); böylece bir hafta iki ayda
    # birden sayılmaz, hiçbir hafta da kaybolmaz.
    if _donem_bas is not None:
        donem_baslangici = _donem_bas.normalize()
    else:
        _ilk_tarih = df_pdks["tarih"].min()
        donem_baslangici = pd.Timestamp(year=_ilk_tarih.year, month=_ilk_tarih.month, day=1)
    # Denetim döneminin son günü: kullanıcı girdiyse o tarih, girmediyse
    # verideki en son kayıt. Bir 7 günlük blok bu günü aşıyorsa "KISMİ"dir
    # (yani haftanın tamamı denetlenememiştir) ve kullanıcıya işaretlenir.
    if _donem_bit is not None:
        donem_bitisi = _donem_bit.normalize()
    else:
        donem_bitisi = df_pdks["tarih"].max().normalize()
    df_pdks["Yılın Haftası"] = ((df_pdks["tarih"].dt.normalize() - donem_baslangici).dt.days // 7) + 1

    # Verinin kapsadığı ay listesi (çok aylık dosya tespiti için)
    _kapsanan_aylar = sorted(df_pdks["tarih"].dt.strftime("%Y-%m").unique())
    if len(_kapsanan_aylar) > 1:
        uyarilar.append(
            f"Bu dosya {len(_kapsanan_aylar)} ayı kapsıyor "
            f"({donem_baslangici.strftime('%d.%m.%Y')} – {donem_bitisi.strftime('%d.%m.%Y')}). "
            "Haftalar ay sonlarında kesilmeden 7'şer gün olarak kesintisiz sayılmıştır; "
            "ay sonunda dışarıda kalan kısmi hafta sorunu bu sayede ortadan kalkar. "
            "Sonuç ekranındaki 'Ücret & İdari Cezalar' sekmesinden dönem (ay) seçerek "
            "ay bazlı fazla mesaiyi görebilirsiniz."
        )

    fc_kalem = harita.get("fc_kalem", "Fazla Mesai Ücreti")
    ubgt_kalem = harita.get("ubgt_kalem", "Resmi Tatil Ödemesi")
    
    rapor_metni = ""
    # Veri kalitesi / kapsam uyarıları en üstte gösterilir.
    if uyarilar:
        # Uyarılar uzun paragraflar olabiliyor. Rapor kutusu tabloların bozulmaması
        # için satır kaydırmasız (wrap=none) olduğundan, uzun uyarılar tek satırda
        # 300+ karaktere uzayıp yatay kaydırma yaratıyordu; burada elle sarılır.
        for u in uyarilar:
            for i, parca in enumerate(textwrap.wrap(str(u).replace("\n", " "), width=96)
                                      or [""]):
                rapor_metni += ("⚠ " if i == 0 else "  ") + parca + "\n"
        rapor_metni += "\n"
    if atlanan_satir > 0:
        for i, parca in enumerate(textwrap.wrap(
                f"{atlanan_satir} satır, saat formatı çözümlenemediği için UBGT/dinlenme/"
                f"vardiya geçiş denetimlerinin DIŞINDA bırakıldı. Bu satırlar için ilgili "
                f"ihlaller yakalanmamış olabilir; kaynak PDKS'deki giriş/çıkış saatlerini "
                f"kontrol edin.", width=96)):
            rapor_metni += ("⚠ " if i == 0 else "  ") + parca + "\n"
        rapor_metni += "\n"

    for i, parca in enumerate(textwrap.wrap(
            f"Müfettiş Notu: Şirketinizde fazla mesailerin {fc_kalem} kalemiyle, UBGT "
            f"ödemelerinin {ubgt_kalem} kalemiyle bordrolaştırıldığı beyan edilmiştir. "
            f"PDKS tespitleri ile bordro kalemlerinin tutarlılığını denetleyin.", width=98)):
        rapor_metni += parca + "\n"
    rapor_metni += "\n"

    # Volkan Abi için Gelişmiş UBGT Destekli Özet Rapor Tablosu
    # NOT: Buradaki "FAZLA MESAİ", 4857 Md. 41 kapsamındaki HAFTALIK fazla
    # çalışmadır (7 günlük dilimde net çalışmanın 45 saati aşan kısmı).
    # Gece çalışması ayrı bir denetimdir (Md. 69 — 7.5 saat sınırı) ve fazla
    # mesai sütununa dahil edilmez; ihlal olarak listede raporlanır.
    if sektor == "Madencilik":
        rapor_metni += f"{'PERSONEL ADI SOYADI':<30} | {'HAFTALIK FM (>37.5s %100)':<22} | {'UBGT EK YEVMİYE':<16} | {'UBGT MESAI':<12}\n"
    else:
        rapor_metni += f"{'PERSONEL ADI SOYADI':<30} | {'HAFTALIK FM (>45 SAAT)':<22} | {'UBGT EK YEVMİYE':<16} | {'UBGT MESAI':<12}\n"
    rapor_metni += "=" * 90 + "\n"

    excel_ozet_data = []
    ucret_hesaplari = []

    benzersiz_calisanlar = df_pdks["ad_soyad"].dropna().unique()
    benzersiz_haftalar = sorted(df_pdks["Yılın Haftası"].unique())

    for calisan in benzersiz_calisanlar:
        calisana_ait_veriler = df_pdks[df_pdks["ad_soyad"] == calisan]
        haftalik_toplamlar = calisana_ait_veriler.groupby("Yılın Haftası")["Net Çalışma Süresi (Saat)"].sum()
        
        haftalik_limit = 37.5 if sektor == "Madencilik" else 45.0
        aylik_toplam_fazla_mesai_dakika = 0
        
        ucret_haftalar = []
        hafta_detay = []       # tüm 7 günlük blokların ayrıntısı (kesilmeden)
        ay_fm_dakika = {}      # {"2026-01": dakika} — ay bazlı fazla mesai
        for h in benzersiz_haftalar:
            toplam_saat = haftalik_toplamlar.get(h, 0.0)
            hafta_fm, hafta_fm_dakika = hafta_fm_hesapla(toplam_saat, haftalik_limit)
            ucret_haftalar.append(hafta_fm)
            aylik_toplam_fazla_mesai_dakika += hafta_fm_dakika

            # Bloğun takvim aralığı — dönem başından saf aritmetikle bulunur.
            h_bas = donem_baslangici + pd.Timedelta(days=int(h - 1) * 7)
            h_bit = h_bas + pd.Timedelta(days=6)
            h_ay = h_bas.strftime("%Y-%m")     # blok BAŞLANGICININ ayına yazılır
            ay_fm_dakika[h_ay] = ay_fm_dakika.get(h_ay, 0) + hafta_fm_dakika
            hafta_detay.append({
                "no": int(h),
                "bas": h_bas.strftime("%d.%m.%Y"),
                "bit": h_bit.strftime("%d.%m.%Y"),
                "etiket": f"{h_bas.strftime('%d.%m')}–{h_bit.strftime('%d.%m')}",
                "ay": h_ay,
                "toplam": round(float(toplam_saat), 2),
                "fm": hafta_fm,
                # Blok, denetim döneminin dışına taşıyorsa hafta TAM denetlenememiştir.
                # (Tek ay yüklendiğinde ayın son günlerinde oluşan kısmi hafta.)
                "tam": bool(h_bit <= donem_bitisi and h_bas >= donem_baslangici),
            })

            # === YER ALTI MADEN: HAFTALIK FM YASAĞI ===
            # Madencilikte fazla çalışma "ödenmesi gereken mesai" değil, kural olarak
            # YASAKTIR. 37.5s'i aşan her hafta doğrudan ağır bir ihlal olarak kaydedilir.
            if sektor == "Madencilik" and toplam_saat > 37.5:
                hafta_gunleri = calisana_ait_veriler[calisana_ait_veriler["Yılın Haftası"] == h]["tarih"].dropna()
                if not hafta_gunleri.empty:
                    hafta_etiket = f"{hafta_gunleri.min().strftime('%d.%m.%Y')} - {hafta_gunleri.max().strftime('%d.%m.%Y')}"
                else:
                    hafta_etiket = f"{h}. Hafta"
                ihlal_listesi.append({
                    "personel": calisan,
                    "tarih": hafta_etiket,
                    "tip": "Yer Altında Yasak Fazla Çalışma",
                    "kategori": config.KAT_MADEN_FM,
                    "seviye": "ihlal",
                    "detay": f"{calisan} isimli personel, {hafta_etiket} haftasında yer altı maden işinde haftalık net {saat_dk_metni(toplam_saat)} çalışarak 37.5 saatlik mutlak sınırı aşmıştır. Yer altında olağanüstü haller (göçük, yangın, kurtarma vb.) dışında fazla çalışma yaptırılması kesinlikle yasaktır.",
                    "gerekce": "KANUNI GEREKÇE:\n4857 Sayılı İş Kanunu Madde 63 ve Maden ve Diğer Yer Altı İşlerinde Çalışma Sürelerine ilişkin düzenlemeler uyarınca; yer altı maden işlerinde çalışma süresi haftalık 37.5 saati aşamaz. Olağanüstü haller dışında yer altında fazla çalışma yaptırılması yasak olup, bu sınırı aşan çalışma doğrudan idari yaptırım ve işçi lehine haklı fesih sebebi doğurur."
                })

        while len(ucret_haftalar) < 5:
            ucret_haftalar.append(0.0)
        
        nihai_saat = aylik_toplam_fazla_mesai_dakika // 60
        nihai_dakika = aylik_toplam_fazla_mesai_dakika % 60
        
        if nihai_saat == 0 and nihai_dakika == 0:
            fm_metni = "Sınır Aşılmadı"
        elif nihai_saat == 0:
            fm_metni = f"{nihai_dakika} Dk"          # '0 Saat 30 Dk' yerine '30 Dk'
        elif nihai_dakika > 0:
            fm_metni = f"{nihai_saat} Saat {nihai_dakika} Dk"
        else:
            fm_metni = f"{nihai_saat} Saat"
            
        yevmiye_adedi = sum(calisan_ubgt_yevmiye.get(calisan, {}).values())
        u_mesai_saati = round(calisan_ubgt_mesai.get(calisan, 0.0), 2)
        
        yevmiye_metni = f"+{yevmiye_adedi:g} Gün Yevmiye" if yevmiye_adedi > 0 else "Yok"
        u_mesai_metni = saat_dk_metni(u_mesai_saati) if u_mesai_saati > 0 else "Yok"
        
        rapor_metni += f"{calisan:<30} | {fm_metni:<22} | {yevmiye_metni:<16} | {u_mesai_metni:<12}\n"
        
        ht_yevmiye = calisan_ht_ek_yevmiye.get(calisan, 0.0)
        ht_asan_mesai = round(calisan_ht_asan_mesai.get(calisan, 0.0), 2)

        excel_ozet_data.append({
            "Personel Adı Soyadı": calisan,
            ("Dönem Toplam Fazla Mesai" if len(_kapsanan_aylar) > 1
             else "Aylık Toplam Fazla Mesai"): fm_metni,
            "Fazla Mesai Limit Eşiği": "37.5 Saat (Maden Özel Rejimi)" if sektor == "Madencilik" else "45.0 Saat",
            "Fazla Mesai Zam Oranı": "%100 Zamlı (2 Katı)" if sektor == "Madencilik" else "%50 Zamlı (1.5 Katı)",
            "UBGT Ek Yevmiye Adedi": yevmiye_adedi,
            "UBGT 7.5 Saati Aşan Mesai (Saat)": u_mesai_saati,
            "Hafta Tatili Ek Yevmiye": f"+{ht_yevmiye} Gün Yevmiye" if ht_yevmiye > 0 else "Yok",
            "Hafta Tatili Aşan Mesai (Saat)": ht_asan_mesai if ht_asan_mesai > 0 else 0.0
        })
        
        try:
            tarih_ornek = calisana_ait_veriler["tarih"].dropna().iloc[0]
            yil_ay = pd.to_datetime(tarih_ornek).strftime("%Y-%m")
        except:
            yil_ay = datetime.now().strftime("%Y-%m")
            
        # === AY BAZLI KIRILIM (çok aylık / yıllık dosyalar için) ===
        ay_fm = {a: round(dk / 60, 2) for a, dk in ay_fm_dakika.items()}
        ay_ubgt_gun = {}
        for _g, _v in calisan_ubgt_yevmiye.get(calisan, {}).items():
            ay_ubgt_gun[_g[:7]] = ay_ubgt_gun.get(_g[:7], 0.0) + _v
        ay_ubgt_saat = {a: round(v, 2) for a, v in calisan_ubgt_mesai_ay.get(calisan, {}).items()}
        ay_ht = dict(calisan_ht_ay.get(calisan, {}))

        ucret_hesaplari.append({
            "personel": calisan,
            "yil_ay": yil_ay,
            "haftalar": ucret_haftalar[:5],
            "aylik_fm": round(aylik_toplam_fazla_mesai_dakika / 60, 2),
            "ubgt_gun": yevmiye_adedi,
            "ubgt_saat": u_mesai_saati,
            "ht_yevmiye": ht_yevmiye,  # hafta tatili ek yevmiyesi (gün) — Md. 46
            # --- çok aylık destek ---
            "toplam_fm": round(aylik_toplam_fazla_mesai_dakika / 60, 2),
            "hafta_detay": hafta_detay,
            "ay_fm": ay_fm,
            "ay_ubgt_gun": ay_ubgt_gun,
            "ay_ubgt_saat": ay_ubgt_saat,
            "ay_ht": ay_ht,
            "donem_etiket": f"{donem_baslangici.strftime('%d.%m.%Y')} – {donem_bitisi.strftime('%d.%m.%Y')}",
        })

    # === İHLAL METİNLERİNDE TARİH GARANTİSİ ===
    # İhlal açıklamaları rapora doğrudan kopyala-yapıştır yapıldığı için, metnin
    # KENDİSİNDE ihlal tarihi geçmek zorundadır (panelde ayrı satırda yazması
    # yetmiyor; kopyalanan paragraf tek başına anlamlı olmalı).
    # Metinlerin çoğu tarihi zaten içerir; içermeyen (veya ileride eklenecek
    # yeni) ihlallerde tarih otomatik olarak cümlenin başına eklenir.
    for _ih in ihlal_listesi:
        _t = str(_ih.get("tarih", "")).strip()
        _d = str(_ih.get("detay", "")).strip()
        if not _t or not _d:
            continue
        # Tarih zaten metinde geçiyorsa (tek gün ya da hafta aralığı) dokunma
        if _t in _d or all(p in _d for p in _t.split(" - ")):
            continue
        _ih["detay"] = f"{_t} tarihinde: {_d}"

    # === ÇOK AYLIK DOSYA: AY BAZINDA FAZLA MESAİ KIRILIMI ===
    # 12 aylık tek dosya yüklendiğinde tek bir "toplam" rakam yeterli olmaz;
    # hem metin raporuna hem Excel'e ay ay kırılım eklenir.
    excel_ay_data = []
    if len(_kapsanan_aylar) > 1:
        _ay_adlari = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
                      "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

        def _ay_etiket(a):
            _y, _m = a.split("-")
            return f"{_ay_adlari[int(_m) - 1]} {_y}"

        def _ay_kisa(a):
            _y, _m = a.split("-")
            return f"{_ay_adlari[int(_m) - 1][:3]}.{_y[2:]}"     # 'Haz.26'

        # Rapordaki ay sırası: haftaların (blokların) ait olduğu aylar
        _tum_aylar = []
        for _it in ucret_hesaplari:
            for _hd in _it.get("hafta_detay", []):
                if _hd["ay"] not in _tum_aylar:
                    _tum_aylar.append(_hd["ay"])
        _tum_aylar.sort()

        # Hiç kimsenin fazla mesai yapmadığı aylar tabloya alınmaz; aksi halde
        # 12 aylık dosyada sırf '-' dolu 10 sütun tabloyu okunmaz hâle getiriyordu.
        _rapor_aylari = [a for a in _tum_aylar
                         if any(_it["ay_fm"].get(a, 0.0) > 0 for _it in ucret_hesaplari)]
        _bos_aylar = [a for a in _tum_aylar if a not in _rapor_aylari]

        # Fazla mesaisi olan personel üstte, çok yapandan aza doğru sıralanır.
        _sirali = sorted(ucret_hesaplari, key=lambda x: (-x["toplam_fm"], str(x["personel"])))

        AD_W, SUT_W = 26, 11
        _genislik = AD_W + SUT_W * (len(_rapor_aylari) + 1)

        rapor_metni += "\n" + "=" * _genislik + "\n"
        rapor_metni += "AY BAZINDA HAFTALIK FAZLA MESAİ (Md. 41 — 7 günlük dilimde 45 saat aşımı)\n"
        rapor_metni += "=" * _genislik + "\n"
        rapor_metni += (f"{'PERSONEL':<{AD_W}}"
                        + "".join(f"{_ay_kisa(a):>{SUT_W}}" for a in _rapor_aylari)
                        + f"{'TOPLAM':>{SUT_W}}\n")
        rapor_metni += "-" * _genislik + "\n"
        for _it in _sirali:
            _satir = f"{str(_it['personel'])[:AD_W - 1]:<{AD_W}}"
            for a in _rapor_aylari:
                _satir += f"{kisa_sure_metni(_it['ay_fm'].get(a, 0.0)):>{SUT_W}}"
            _satir += f"{kisa_sure_metni(_it['toplam_fm']):>{SUT_W}}\n"
            rapor_metni += _satir
        rapor_metni += "-" * _genislik + "\n"
        _fm_yapan = sum(1 for _it in ucret_hesaplari if _it["toplam_fm"] > 0)
        _fm_toplam = sum(_it["toplam_fm"] for _it in ucret_hesaplari)
        rapor_metni += (f"{'GENEL TOPLAM':<{AD_W}}"
                        + "".join(f"{kisa_sure_metni(sum(_it['ay_fm'].get(a, 0.0) for _it in ucret_hesaplari)):>{SUT_W}}"
                                  for a in _rapor_aylari)
                        + f"{kisa_sure_metni(_fm_toplam):>{SUT_W}}\n")
        rapor_metni += (f"\n{len(ucret_hesaplari)} personelin {_fm_yapan} tanesi fazla mesai yapmıştır. "
                        f"Kısaltma: '9s 30dk' = 9 saat 30 dakika, '-' = fazla mesai yok.\n")
        if _bos_aylar:
            for parca in textwrap.wrap(
                    "Fazla mesai çıkmayan ay(lar) tabloya alınmadı: "
                    + ", ".join(_ay_etiket(a) for a in _bos_aylar),
                    width=96, subsequent_indent="  "):
                rapor_metni += parca + "\n"
        rapor_metni += ("NOT: Haftalar ay sonlarında kesilmez; dönem başından itibaren kesintisiz\n"
                        "7'şer gün sayılır. İki aya taşan hafta (ör. 29 Oca – 4 Şub) BAŞLADIĞI aya yazılır.\n")

        # Excel'e TÜM aylar yazılır (ekranda boş aylar gizlenir, dosyada kalsın)
        for _it in ucret_hesaplari:
            _kayit = {"Personel Adı Soyadı": _it["personel"]}
            for a in _tum_aylar:
                _kayit[_ay_etiket(a) + " FM (Saat)"] = _it["ay_fm"].get(a, 0.0)
            _kayit["DÖNEM TOPLAM FM (Saat)"] = _it["toplam_fm"]
            _kayit["UBGT Ek Yevmiye (Gün)"] = _it["ubgt_gun"]
            _kayit["Hafta Tatili Ek Yevmiye (Gün)"] = _it["ht_yevmiye"]
            excel_ay_data.append(_kayit)

    df_pdks["tarih"] = df_pdks["tarih"].dt.strftime('%Y-%m-%d')

    if CIKTI_KLASORU:
        # Web sürümü: bu isteğe/oturuma ait geçici klasöre yaz.
        hedef_klasor = CIKTI_KLASORU
    else:
        home_dizini = os.path.expanduser("~")
        olasi_yollar = [os.path.join(home_dizini, "OneDrive", "Masaüstü"), os.path.join(home_dizini, "Masaüstü"), os.getcwd()]
        hedef_klasor = next((y for y in olasi_yollar if os.path.exists(y)), home_dizini)
    
    try:
        with pd.ExcelWriter(os.path.join(hedef_klasor, "denetim_sonuc_raporu.xlsx"), engine='openpyxl') as writer:
            df_pdks.to_excel(writer, sheet_name="Ham Denetim Listesi", index=False)
            df_ozet = pd.DataFrame(excel_ozet_data)
            df_ozet.to_excel(writer, sheet_name="UBGT ve Mesai Ozet", index=False, startrow=2)
            
            # Müfettiş Notu Ekleme
            worksheet = writer.sheets["UBGT ve Mesai Ozet"]
            mufettis_notu = f"Müfettiş İnceleme Notu: Şirket tarafından fazla mesailerin [{fc_kalem}], UBGT ödemerinin [{ubgt_kalem}] kalemiyle bordrolaştırıldığı beyan edilmiştir. Verileri bu kalemlerle çapraz denetleyin."
            worksheet.cell(row=1, column=1, value=mufettis_notu)

            # Çok aylık dosyalarda ek sayfa: personel × ay fazla mesai kırılımı
            if excel_ay_data:
                pd.DataFrame(excel_ay_data).to_excel(
                    writer, sheet_name="Ay Bazinda Fazla Mesai", index=False, startrow=2)
                ws_ay = writer.sheets["Ay Bazinda Fazla Mesai"]
                ws_ay.cell(row=1, column=1, value=(
                    "Haftalar denetim döneminin ilk gününden itibaren kesintisiz 7'şer gün olarak "
                    "sayılmıştır; ay sonlarında kesilmez. İki aya taşan hafta, BAŞLADIĞI aya yazılır."))
    except PermissionError:
        return False, "Masaüstündeki 'denetim_sonuc_raporu.xlsx' dosyası şu an Excel'de açık! Lütfen dosyayı kapatıp analizi tekrar başlatın.", [], []
        
    return True, rapor_metni, ihlal_listesi, ucret_hesaplari