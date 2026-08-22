# -*- coding: utf-8 -*-
"""
Dijital Müfettiş — Web Backend (FastAPI)
========================================

Masaüstü (CustomTkinter) sürümünün analiz motorunu HİÇ DEĞİŞTİRMEDEN web'e
taşır. Tüm iş kanunu mantığı `engine/analiz_motoru.py` içindedir; bu dosya
yalnızca o motoru HTTP üzerinden kullanılabilir hale getirir:

  1) POST /api/upload   → Excel yükle; sayfa/başlık/sütun otomatik tespiti
  2) POST /api/columns  → sayfa veya başlık satırı değişince sütunları yenile
  3) POST /api/analyze  → denetimi çalıştır; ihlaller + ücret + ceza JSON döner
  4) GET  /api/report/{token} → üretilen çok-sayfalı Excel raporunu indir

Analizler bir kilit altında sırayla çalışır (motorun modül-global Excel çıktı
yolu istek başına ayarlandığı için). Az kullanıcılı bir denetim aracında bu
tamamen yeterlidir ve yarış koşullarını tümüyle ortadan kaldırır.
"""

import os
import sys
import uuid
import shutil
import threading
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, HTTPException, Body
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

# --- Motoru içe aktar (engine paketi) ---
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from engine import analiz_motoru, config  # noqa: E402

# --- Yol sabitleri ---
BASE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BASE_DIR.parent
UPLOAD_DIR = PROJECT_DIR / "uploads"
FRONTEND_DIR = PROJECT_DIR / "frontend"
UPLOAD_DIR.mkdir(exist_ok=True)

ALLOWED_EXT = {".xlsx", ".xls", ".xlsm", ".ods"}
MAX_BYTES = 25 * 1024 * 1024  # 25 MB — PDKS dosyaları küçüktür
RAPOR_ADI = "denetim_sonuc_raporu.xlsx"

# Motorun modül-global Excel çıktı yolunu istek başına güvenle ayarlamak için
# tüm analizleri seri hale getiren kilit.
_analiz_kilidi = threading.Lock()

app = FastAPI(title="Dijital Müfettiş — Web", version="1.0.0")


# =====================================================================
# Yardımcılar
# =====================================================================
def _job_dir(token: str) -> Path:
    """Token'ı doğrula ve iş klasörünü döndür (path traversal koruması)."""
    if not token or not all(c in "0123456789abcdef-" for c in token):
        raise HTTPException(400, "Geçersiz oturum kimliği.")
    d = UPLOAD_DIR / token
    if not d.exists():
        raise HTTPException(404, "Oturum bulunamadı veya süresi doldu. Dosyayı tekrar yükleyin.")
    return d


def _excel_yolu(token: str) -> str:
    d = _job_dir(token)
    for f in d.iterdir():
        if f.suffix.lower() in ALLOWED_EXT:
            return str(f)
    raise HTTPException(404, "Yüklenen Excel dosyası bulunamadı.")


def _onizleme_getir(dosya: str, baslik_index, sheet_name):
    """Ham önizleme satırlarını + o başlığa göre sütun listesini döndürür."""
    try:
        rows = analiz_motoru.onizleme_satirlari(dosya, sheet_name=sheet_name, n=12)
    except Exception:
        rows = []
    try:
        cols = analiz_motoru.sutunlari_getir(dosya, baslik_index, sheet_name=sheet_name)
    except Exception:
        cols = []
    # JSON güvenli hale getir (None / NaN → "")
    temiz = []
    for r in rows:
        temiz.append(["" if v is None else str(v) for v in r])
    return temiz, [str(c) for c in cols]


# =====================================================================
# 1) YÜKLEME + OTOMATİK TESPİT
# =====================================================================
@app.post("/api/upload")
async def upload(file: UploadFile = File(...)):
    ext = os.path.splitext(file.filename or "")[1].lower()
    if ext not in ALLOWED_EXT:
        raise HTTPException(400, f"Desteklenmeyen dosya türü ({ext}). İzin verilen: .xlsx .xls .xlsm .ods")

    token = str(uuid.uuid4())
    d = UPLOAD_DIR / token
    d.mkdir(parents=True, exist_ok=True)
    guvenli_ad = "pdks" + ext
    hedef = d / guvenli_ad

    boyut = 0
    with open(hedef, "wb") as out:
        while chunk := await file.read(1024 * 1024):
            boyut += len(chunk)
            if boyut > MAX_BYTES:
                out.close()
                shutil.rmtree(d, ignore_errors=True)
                raise HTTPException(413, "Dosya çok büyük (en fazla 25 MB).")
            out.write(chunk)

    dosya = str(hedef)

    # Sayfa tespiti
    try:
        sayfalar = analiz_motoru.sayfa_listesi(dosya)
    except Exception:
        sayfalar = []
    try:
        secili_sayfa = analiz_motoru.en_iyi_sayfa_sec(dosya)
    except Exception:
        secili_sayfa = sayfalar[0] if sayfalar else None

    # Layout tespiti
    try:
        layout = analiz_motoru.layout_dedektoru(dosya, sheet_name=secili_sayfa)
    except Exception:
        layout = "tablo"

    sonuc = {
        "token": token,
        "dosya_adi": file.filename,
        "sayfalar": sayfalar,
        "secili_sayfa": secili_sayfa,
        "layout": layout,
        "soyad_birlesik_flag": config.SOYAD_BIRLESIK_FLAG,
        "cikis_birlesik_flag": config.CIKIS_BIRLESIK_FLAG,
    }

    if layout == "blocked":
        # Bloklu format: sütun eşleştirme yok, motor otomatik ayıklar.
        rows, _ = _onizleme_getir(dosya, 0, secili_sayfa)
        sonuc["onizleme"] = rows
        sonuc["baslik_index"] = None
        sonuc["sutunlar"] = []
        sonuc["tahmin"] = {}
    else:
        try:
            durum, idx, cols, tahmin = analiz_motoru.baslik_yapisini_coz(dosya, sheet_name=secili_sayfa)
        except Exception as e:
            raise HTTPException(422, f"Dosya yapısı çözülemedi: {e}")
        if not durum:
            raise HTTPException(422, "Dosya yapısı çözülemedi. Sayfa/başlık satırını elle seçmeyi deneyin.")
        rows, _ = _onizleme_getir(dosya, idx, secili_sayfa)
        sonuc["baslik_index"] = idx
        sonuc["sutunlar"] = [str(c) for c in cols]
        sonuc["tahmin"] = tahmin
        sonuc["onizleme"] = rows

    return JSONResponse(sonuc)


# =====================================================================
# 2) SAYFA / BAŞLIK DEĞİŞTİĞİNDE SÜTUNLARI YENİLE
# =====================================================================
@app.post("/api/columns")
async def columns(payload: dict = Body(...)):
    token = payload.get("token", "")
    sheet = payload.get("sheet")
    baslik_index = payload.get("baslik_index")
    dosya = _excel_yolu(token)

    # Başlık verilmediyse otomatik çöz
    tahmin = {}
    if baslik_index is None:
        try:
            durum, idx, cols, tahmin = analiz_motoru.baslik_yapisini_coz(dosya, sheet_name=sheet)
            baslik_index = idx
        except Exception as e:
            raise HTTPException(422, f"Başlık çözülemedi: {e}")
    rows, cols = _onizleme_getir(dosya, baslik_index, sheet)
    return {"baslik_index": baslik_index, "sutunlar": cols, "onizleme": rows, "tahmin": tahmin}


# =====================================================================
# 3) DENETİMİ ÇALIŞTIR
# =====================================================================
def _ceza_ozeti(ihlal_listesi, ucret_hesaplari):
    """Masaüstü sonuç ekranındaki idari para cezası tablosunu birebir üretir."""
    cnt = {"12s": 0, "hafta": 0, "vardiya": 0, "gunluk": 0, "gece": 0}
    for ihlal in ihlal_listesi:
        kat = ihlal.get("kategori", "")
        if kat == config.KAT_DINLENME_11:
            cnt["vardiya"] += 1
        elif kat == config.KAT_DINLENME_12:
            cnt["12s"] += 1
        elif kat == config.KAT_HAFTA_TATILI:
            cnt["hafta"] += 1
        elif kat == config.KAT_GUNLUK_SINIR:
            cnt["gunluk"] += 1
        elif kat == config.KAT_GECE:
            cnt["gece"] += 1

    c104 = config.CEZA_TUTARLARI["madde_104"]
    c102c = config.CEZA_TUTARLARI["madde_102c"]

    def maktu(vardi):
        return (1, c104) if vardi else (0, 0)

    a_gun, t_gun = maktu(cnt["gunluk"] > 0)
    a_12, t_12 = maktu(cnt["12s"] > 0)
    a_var, t_var = maktu(cnt["vardiya"] > 0)
    a_gec, t_gec = maktu(cnt["gece"] > 0)
    a_haf, t_haf = maktu(cnt["hafta"] > 0)
    benzersiz_45 = len({it["personel"] for it in ucret_hesaplari if it["aylik_fm"] > 0})

    satirlar = [
        ("Günlük 11 saati aşan çalışma", "Md. 63 / 104", c104, a_gun, t_gun, "isyeri"),
        ("Günlük 12 saat dinlendirmeksizin çalışma", "Md. 68 / 104", c104, a_12, t_12, "isyeri"),
        ("Vardiya değişiminde 11 saat dinlendirmeme", "Md. 69 / 104", c104, a_var, t_var, "isyeri"),
        ("Gece 7.5 saati aşan çalışma", "Md. 69 / 104", c104, a_gec, t_gec, "isyeri"),
        ("Hafta tatili kullandırmaksızın çalışma", "Md. 46 / 104", c104, a_haf, t_haf, "isyeri"),
        ("Haftalık 45 saati aşan fazla çalışma", "Md. 41 / 102-c", c102c, benzersiz_45, benzersiz_45 * c102c, "isci"),
    ]
    ceza = []
    for konu, madde, birim, adet, tutar, usul in satirlar:
        ceza.append({
            "konu": konu, "madde": madde, "birim_ceza": birim,
            "adet": adet, "tutar": tutar, "usul": usul,
        })
    toplam = sum(x["tutar"] for x in ceza)
    return {"satirlar": ceza, "toplam": toplam, "yil": config.CEZA_YILI}


@app.post("/api/analyze")
async def analyze(payload: dict = Body(...)):
    token = payload.get("token", "")
    dosya = _excel_yolu(token)
    d = _job_dir(token)

    sheet = payload.get("sheet")
    baslik_index = payload.get("baslik_index")
    layout = payload.get("layout", "tablo")
    harita = payload.get("harita") or {}
    sektor = payload.get("sektor", "Genel Sektör")
    mola = payload.get("mola_kademeleri") or {}
    posta_var = bool(payload.get("posta_var", False))
    vardiyalar = payload.get("vardiyalar") or {}
    ozel_durumlar = payload.get("ozel_durumlar") or {}
    donem_bas = payload.get("donem_bas") or None
    donem_bit = payload.get("donem_bit") or None

    # Bloklu formatta motor sütunları kendisi ayıklar → boş harita + kalem adları
    if layout == "blocked":
        harita = {"ad": "", "soyad": "", "tarih": "", "giris": "", "cikis": ""}
        baslik_index = 0
    harita.setdefault("fc_kalem", "Fazla Mesai Ücreti")
    harita.setdefault("ubgt_kalem", "Resmi Tatil Ödemesi")

    # Mola kademelerini sayıya çevir (Türkçe virgül destekli)
    def _say(v, ad):
        try:
            return float(str(v).strip().replace(",", "."))
        except Exception:
            raise HTTPException(400, f"'{ad}' geçerli bir sayı olmalı.")

    mola_kademeleri = {
        "tier1": _say(mola.get("tier1", 15), "1. kademe mola"),
        "tier2": _say(mola.get("tier2", 30), "2. kademe mola"),
        "tier3": _say(mola.get("tier3", 60), "3. kademe mola"),
        "tier4": _say(mola.get("tier4", 90), "4. kademe mola"),
        "esik1": _say(mola.get("esik1", 4), "1. saat eşiği"),
        "esik2": _say(mola.get("esik2", 7.5), "2. saat eşiği"),
        "esik3": _say(mola.get("esik3", 11), "3. saat eşiği"),
    }
    if not (0 < mola_kademeleri["esik1"] < mola_kademeleri["esik2"] < mola_kademeleri["esik3"]):
        raise HTTPException(400, "Saat eşikleri küçükten büyüğe sıralı olmalı (0 < eşik1 < eşik2 < eşik3).")

    # === Motoru kilit altında çalıştır (Excel çıktı yolu istek başına) ===
    with _analiz_kilidi:
        analiz_motoru.CIKTI_KLASORU = str(d)
        try:
            basari, mesaj, ihlal_listesi, ucret_hesaplari = analiz_motoru.ana_analiz_sureci(
                dosya, mola_kademeleri, sektor, baslik_index, harita,
                posta_var, vardiyalar if posta_var else {},
                ozel_durumlar, sheet_name=sheet,
                donem_bas=donem_bas, donem_bit=donem_bit,
            )
        finally:
            analiz_motoru.CIKTI_KLASORU = None

    if not basari:
        raise HTTPException(422, mesaj)

    # === KPI'lar (masaüstü ile birebir) ===
    toplam_calisan = len(ucret_hesaplari)
    fazla_mesai_yapan = sum(1 for it in ucret_hesaplari if it["aylik_fm"] > 0)
    toplam_ihlal = sum(1 for it in ihlal_listesi if it.get("seviye", "ihlal") == "ihlal")

    ceza = _ceza_ozeti(ihlal_listesi, ucret_hesaplari)
    rapor_var = (d / RAPOR_ADI).exists()

    return {
        "basari": True,
        "rapor_metni": mesaj,
        "kpi": {
            "personel": toplam_calisan,
            "ihlal": toplam_ihlal,
            "fazla_mesai": fazla_mesai_yapan,
        },
        "ihlaller": ihlal_listesi,
        "ucret_hesaplari": ucret_hesaplari,
        "ceza": ceza,
        "rapor_hazir": rapor_var,
    }


# =====================================================================
# 4) EXCEL RAPORU İNDİR
# =====================================================================
@app.get("/api/report/{token}")
async def report(token: str):
    d = _job_dir(token)
    yol = d / RAPOR_ADI
    if not yol.exists():
        raise HTTPException(404, "Rapor henüz üretilmedi.")
    return FileResponse(
        str(yol),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="denetim_sonuc_raporu.xlsx",
    )


# =====================================================================
# Sağlık kontrolü + statik frontend
# =====================================================================
@app.get("/api/health")
async def health():
    return {"status": "ok", "ceza_yili": config.CEZA_YILI}


if FRONTEND_DIR.exists():
    app.mount("/", StaticFiles(directory=str(FRONTEND_DIR), html=True), name="frontend")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)
