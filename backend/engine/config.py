# -*- coding: utf-8 -*-
"""
Merkezi yapılandırma dosyası.

Daha önce analiz_motoru.py ve ana_program.py içine dağılmış olan
sabit değerler (tatil takvimi, ceza tutarları, hak ediş oranları,
"birleşik sütun" bayrakları ve ihlal kategorileri) burada tek yerde
toplanmıştır. Bir değeri güncellemek gerektiğinde artık kodun içinde
avlanmaya gerek yok; hepsi buradadır.
"""

# =====================================================================
# 1) RESMİ / DİNİ TATİL TAKVİMİ (yıla göre)
# =====================================================================
# Sabit tarihli ulusal bayramlar her yıl aynı gündedir; bunlar herhangi
# bir yıl için programatik olarak üretilir. Dini bayramlar (Ramazan /
# Kurban) her yıl kayar; bunlar aşağıda yıl-yıl elle tanımlanmalıdır.
# Yeni bir yılın verisi denetlenecekse DINI_BAYRAMLAR sözlüğüne o yılın
# Ramazan/Kurban tarihleri eklenmelidir. Eklenmezse motor sessizce eksik
# denetim yapmaz; kullanıcıyı uyarır (bkz. analiz_motoru.tatil_takvimi_getir).

# (ay, gün)
SABIT_ULUSAL_TATILLER = [
    (1, 1),    # Yılbaşı
    (4, 23),   # Ulusal Egemenlik ve Çocuk Bayramı
    (5, 1),    # Emek ve Dayanışma Günü
    (5, 19),   # Atatürk'ü Anma, Gençlik ve Spor Bayramı
    (7, 15),   # Demokrasi ve Milli Birlik Günü
    (8, 30),   # Zafer Bayramı
    (10, 29),  # Cumhuriyet Bayramı (tam gün)
]

# Sabit tarihli YARIM GÜN arifeler — tatil saat 13:00'te başlar (her yıl aynı gün).
SABIT_ULUSAL_ARIFELER = [
    (10, 28),  # Cumhuriyet Bayramı Arifesi (yarım gün)
]

# Yıla göre değişen dini bayram günleri. "ubgt" = tam tatil günleri,
# "arife" = arife günleri (tatil saat 13:00'te başlar).
DINI_BAYRAMLAR = {
    2024: {
        "ubgt": {
            "2024-03-10", "2024-03-11", "2024-03-12",  # Ramazan Bayramı 1-2-3
            "2024-06-16", "2024-06-17", "2024-06-18", "2024-06-19",  # Kurban Bayramı 1-2-3-4
        },
        "arife": {
            "2024-03-09",  # Ramazan Bayramı Arifesi
            "2024-06-15",  # Kurban Bayramı Arifesi
        },
    },
    2025: {
        "ubgt": {
            "2025-02-27", "2025-02-28", "2025-03-01",  # Ramazan Bayramı 1-2-3
            "2025-06-16", "2025-06-17", "2025-06-18", "2025-06-19",  # Kurban Bayramı 1-2-3-4
        },
        "arife": {
            "2025-02-26",  # Ramazan Bayramı Arifesi
            "2025-06-15",  # Kurban Bayramı Arifesi
        },
    },
    2026: {
        "ubgt": {
            "2026-03-20", "2026-03-21", "2026-03-22",          # Ramazan Bayramı 1-2-3
            "2026-05-27", "2026-05-28", "2026-05-29", "2026-05-30",  # Kurban Bayramı 1-2-3-4
        },
        "arife": {
            "2026-03-19",  # Ramazan Bayramı Arifesi
            "2026-05-26",  # Kurban Bayramı Arifesi
        },
    },
    2027: {
        "ubgt": {
            "2027-03-09", "2027-03-10", "2027-03-11",          # Ramazan Bayramı 1-2-3
            "2027-05-16", "2027-05-17", "2027-05-18", "2027-05-19",  # Kurban Bayramı 1-2-3-4
        },
        "arife": {
            "2027-03-08",  # Ramazan Bayramı Arifesi
            "2027-05-15",  # Kurban Bayramı Arifesi
        },
    },
    2028: {
        "ubgt": {
            "2028-02-26", "2028-02-27", "2028-02-28",          # Ramazan Bayramı 1-2-3
            "2028-05-05", "2028-05-06", "2028-05-07", "2028-05-08",  # Kurban Bayramı 1-2-3-4
        },
        "arife": {
            "2028-02-25",  # Ramazan Bayramı Arifesi
            "2028-05-04",  # Kurban Bayramı Arifesi
        },
    },
    # 2029+ için dini bayram tarihlerini buraya ekleyin.
}


# =====================================================================
# 2) HAFTA TATİLİ GÜNÜ
# =====================================================================
# Python weekday(): Pazartesi=0 ... Pazar=6. Varsayılan hafta tatili
# Pazar'dır. Vardiyalı/perakende iş yerlerinde hafta tatili başka gün
# olabilir; o durumda bu değer değiştirilmeli (ileride arayüzden
# seçilebilir hale getirilebilir).
HAFTA_TATILI_GUNU = 6  # Pazar


# =====================================================================
# 3) İDARİ PARA CEZASI TUTARLARI (2026)
# =====================================================================
CEZA_YILI = 2026
CEZA_TUTARLARI = {
    "madde_104": 26620,   # Md. 68/46/69/63 ihlalleri (işyeri başına — maktu)
    "madde_102c": 4815,   # Md. 41 haftalık fazla mesai (işçi başına)
}

# Md. 44 — UBGT (resmi/ulusal tatil) onaysız/usulsüz çalıştırma (işçi başına).
# Kanundaki idari para cezaları her yıl Yeniden Değerleme Oranına göre değişir;
# bu tutar 2026 güncel rakamıyla BURADAN statik olarak güncellenmelidir.
# (Kodun içine sabit yazılmaz; her zaman bu değişkenden çağrılır.)
UBGT_CEZA_TUTARI = 4815   # TODO: 2026 resmi tutarıyla teyit edip güncelleyin.


# =====================================================================
# 4) TAHMİNİ HAK EDİŞ ORANLARI (TL)
# =====================================================================
# Not: ubgt_saat_tl, UBGT gününde 7.5 saati aşan saatlik ek fazla mesai
# için kullanılır. Arayüzdeki açıklama metni bu üç kalemle de tutarlı
# olmalıdır (bkz. ana_program hak ediş notu).
HAKEDIS_ORANLARI = {
    "fm_saat_tl": 200,    # Fazla mesai, saat başına
    "ubgt_gun_tl": 600,   # UBGT ek yevmiye, gün başına
    "ubgt_saat_tl": 300,  # UBGT 7.5 saati aşan mesai, saat başına
    "ht_gun_tl": 600,     # Hafta tatili ek yevmiyesi, gün başına (Md. 46)
}


# =====================================================================
# 5) "BİRLEŞİK SÜTUN" BAYRAKLARI
# =====================================================================
# Arayüzdeki combobox seçenek metinleriyle motor mantığı arasındaki bağ.
# Bu metinler tek yerde tanımlıdır; UI ile motor daima aynı sabiti
# kullanır, böylece metin değişince mantık sessizce bozulmaz.
SOYAD_BIRLESIK_FLAG = "Seçmeyiniz (Ad-Soyad Birleşik)"
CIKIS_BIRLESIK_FLAG = "Seçmeyiniz (Giriş Sütunuyla Birleşik)"


# =====================================================================
# 6) İHLAL KATEGORİLERİ
# =====================================================================
# Her ihlal nesnesine "kategori" alanı eklenir. Filtreleme, sayım ve
# renklendirme bu sabit kategoriye göre yapılır; ihlalin serbest metin
# "tip" adı değişse bile bağ kopmaz.
KAT_GUNLUK_SINIR = "gunluk_sinir"
KAT_GECE = "gece"
KAT_GECE_ONAY = "gece_onay"   # Sağlık/Turizm/Güvenlik: gece 7.5s aşımı — yazılı onay uyarısı (ceza değil)
KAT_DINLENME_11 = "dinlenme_11"
KAT_DINLENME_12 = "dinlenme_12"
KAT_UBGT = "ubgt"
KAT_HAFTA_TATILI = "hafta_tatili"
KAT_VARDIYA_ROTASYON = "vardiya_rotasyon"
KAT_MADEN_FM = "maden_fm"     # Yer altı maden: haftalık 37.5s aşımı — yasak fazla çalışma
KAT_GEBE = "gebe"
KAT_EMZIREN = "emziren"
