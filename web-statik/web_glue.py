# -*- coding: utf-8 -*-
"""
Dijital Müfettiş — Tarayıcı (Pyodide) köprüsü
=============================================

Sunucu YOK. Bu modül tarayıcının içinde (Pyodide/WebAssembly) çalışır ve
JavaScript'in çağırdığı fonksiyonları sunar. Analiz motoru (`analiz_motoru.py`)
masaüstü sürümüyle BİREBİR aynıdır; calamine tarayıcıda olmadığı için motor
kendiliğinden pandas'ın openpyxl motoruna düşer (test edildi, sonuç aynı).

Akış:
  1) JS yüklenen .xlsx baytlarını Pyodide sanal diskine yazar (örn. /tmp/pdks.xlsx)
  2) oku(path)          → sayfa/başlık/sütun otomatik tespiti (JSON)
  3) sutunlar(...)      → sayfa/başlık değişince sütunları yeniler (JSON)
  4) denetle(payload)   → denetimi çalıştırır; ihlal+ücret+ceza (JSON)
  5) JS, /tmp/denetim_sonuc_raporu.xlsx baytlarını okuyup indirtir
"""

import json
import os

import analiz_motoru
import config

# Yüklenen dosyanın Pyodide sanal diskindeki yolu (JS ayarlar).
_DOSYA = None


def _onizleme(baslik_index, sheet):
    """Ham önizleme satırları + o başlığa göre sütun listesi (JSON güvenli)."""
    try:
        rows = analiz_motoru.onizleme_satirlari(_DOSYA, sheet_name=sheet, n=12)
    except Exception:
        rows = []
    try:
        cols = analiz_motoru.sutunlari_getir(_DOSYA, baslik_index, sheet_name=sheet)
    except Exception:
        cols = []
    temiz = [["" if v is None else str(v) for v in r] for r in rows]
    return temiz, [str(c) for c in cols]


def oku(path):
    """Dosyayı çözümle: sayfa, layout, sütun ve otomatik eşleştirme tahmini."""
    global _DOSYA
    _DOSYA = path
    try:
        try:
            sayfalar = analiz_motoru.sayfa_listesi(path)
        except Exception:
            sayfalar = []
        try:
            secili = analiz_motoru.en_iyi_sayfa_sec(path)
        except Exception:
            secili = sayfalar[0] if sayfalar else None
        try:
            layout = analiz_motoru.layout_dedektoru(path, sheet_name=secili)
        except Exception:
            layout = "tabular"

        sonuc = {
            "sayfalar": sayfalar,
            "secili_sayfa": secili,
            "layout": layout,
            "soyad_birlesik_flag": config.SOYAD_BIRLESIK_FLAG,
            "cikis_birlesik_flag": config.CIKIS_BIRLESIK_FLAG,
        }

        if layout == "blocked":
            rows, _ = _onizleme(0, secili)
            sonuc.update({"baslik_index": None, "sutunlar": [], "tahmin": {}, "onizleme": rows})
        else:
            durum, idx, cols, tahmin = analiz_motoru.baslik_yapisini_coz(path, sheet_name=secili)
            if not durum:
                return json.dumps({"error": "Dosya yapısı çözülemedi. Sayfa/başlık satırını elle seçmeyi deneyin."})
            rows, _ = _onizleme(idx, secili)
            sonuc.update({"baslik_index": idx, "sutunlar": [str(c) for c in cols],
                          "tahmin": tahmin, "onizleme": rows})
        return json.dumps(sonuc, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": f"Dosya okunamadı: {e}. Lütfen geçerli bir .xlsx dosyası yükleyin."})


def sutunlar(sheet, baslik_index):
    """Sayfa/başlık değişince sütunları + önizlemeyi yeniler."""
    try:
        tahmin = {}
        if baslik_index is None:
            durum, idx, cols, tahmin = analiz_motoru.baslik_yapisini_coz(_DOSYA, sheet_name=sheet)
            baslik_index = idx
        rows, cols = _onizleme(baslik_index, sheet)
        return json.dumps({"baslik_index": baslik_index, "sutunlar": cols,
                           "onizleme": rows, "tahmin": tahmin}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": f"Sütunlar yenilenemedi: {e}"})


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
    ceza = [{"konu": k, "madde": m, "birim_ceza": b, "adet": a, "tutar": t, "usul": u}
            for k, m, b, a, t, u in satirlar]
    return {"satirlar": ceza, "toplam": sum(x["tutar"] for x in ceza), "yil": config.CEZA_YILI}


def denetle(payload_json):
    """Denetimi çalıştırır; KPI + ihlal + ücret + ceza döndürür (JSON)."""
    try:
        p = json.loads(payload_json)
        sheet = p.get("sheet")
        baslik_index = p.get("baslik_index")
        layout = p.get("layout", "tabular")
        harita = p.get("harita") or {}
        sektor = p.get("sektor", "Genel Sektör")
        mola = p.get("mola_kademeleri") or {}
        posta_var = bool(p.get("posta_var", False))
        vardiyalar = p.get("vardiyalar") or {}
        ozel = p.get("ozel_durumlar") or {}
        donem_bas = p.get("donem_bas") or None
        donem_bit = p.get("donem_bit") or None

        if layout == "blocked":
            harita = {"ad": "", "soyad": "", "tarih": "", "giris": "", "cikis": ""}
            baslik_index = 0
        harita.setdefault("fc_kalem", "Fazla Mesai Ücreti")
        harita.setdefault("ubgt_kalem", "Resmi Tatil Ödemesi")

        def _say(v):
            return float(str(v).strip().replace(",", "."))

        mola_kademeleri = {
            "tier1": _say(mola.get("tier1", 15)), "tier2": _say(mola.get("tier2", 30)),
            "tier3": _say(mola.get("tier3", 60)), "tier4": _say(mola.get("tier4", 90)),
            "esik1": _say(mola.get("esik1", 4)), "esik2": _say(mola.get("esik2", 7.5)),
            "esik3": _say(mola.get("esik3", 11)),
        }
        if not (0 < mola_kademeleri["esik1"] < mola_kademeleri["esik2"] < mola_kademeleri["esik3"]):
            return json.dumps({"error": "Saat eşikleri küçükten büyüğe sıralı olmalı (0 < eşik1 < eşik2 < eşik3)."})

        # Kaynak: tek dosya YA DA birden çok dosya (çoklu ay). JS, tüm
        # dosyaları Pyodide diskine yazıp yollarını 'dosyalar' ile gönderir.
        # Motor liste verildiğinde hepsini tek denetimde birleştirir.
        dosyalar = p.get("dosyalar") or ([_DOSYA] if _DOSYA else [])
        dosyalar = [d for d in dosyalar if d]
        if not dosyalar:
            return json.dumps({"error": "Hiç dosya bulunamadı. Lütfen en az bir .xlsx yükleyin."})
        kaynak = dosyalar[0] if len(dosyalar) == 1 else dosyalar
        rapor_dir = os.path.dirname(dosyalar[0]) or "/tmp"

        analiz_motoru.CIKTI_KLASORU = rapor_dir
        try:
            basari, mesaj, ihlaller, ucret = analiz_motoru.ana_analiz_sureci(
                kaynak, mola_kademeleri, sektor, baslik_index, harita,
                posta_var, vardiyalar if posta_var else {},
                ozel, sheet_name=sheet, donem_bas=donem_bas, donem_bit=donem_bit,
            )
        finally:
            analiz_motoru.CIKTI_KLASORU = None

        if not basari:
            return json.dumps({"error": mesaj})

        toplam_calisan = len(ucret)
        fazla_mesai_yapan = sum(1 for it in ucret if it["aylik_fm"] > 0)
        toplam_ihlal = sum(1 for it in ihlaller if it.get("seviye", "ihlal") == "ihlal")
        rapor_yolu = os.path.join(rapor_dir, "denetim_sonuc_raporu.xlsx")

        return json.dumps({
            "basari": True,
            "rapor_metni": mesaj,
            "kpi": {"personel": toplam_calisan, "ihlal": toplam_ihlal, "fazla_mesai": fazla_mesai_yapan},
            "ihlaller": ihlaller,
            "ucret_hesaplari": ucret,
            "ceza": _ceza_ozeti(ihlaller, ucret),
            "rapor_hazir": os.path.exists(rapor_yolu),
            "rapor_yolu": rapor_yolu,
        }, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": f"Denetim sırasında hata: {e}"})
