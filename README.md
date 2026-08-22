# Dijital Müfettiş — Web Sürümü

Masaüstü (.exe) uygulamasının **tarayıcıda çalışan** hâli. Antivirüs/indirme
derdi yok: kullanıcı hiçbir şey kurmaz, siteye girer, PDKS Excel'ini yükler,
sonucu görür ve Excel raporunu indirir.

Tüm iş kanunu denetim mantığı, masaüstü sürümünün **motorundan hiç
değiştirilmeden** alınmıştır (`backend/engine/`). Bu klasör, masaüstü projesine
**dokunmadan** ayrı olarak oluşturulmuştur.

---

## 📂 Yapı

```
DijitalMufettisWeb/
├── backend/
│   ├── engine/
│   │   ├── analiz_motoru.py   # Masaüstünden kopya (Excel çıktısı web'e uyarlandı)
│   │   ├── config.py          # Masaüstünden birebir kopya
│   │   └── __init__.py
│   ├── main.py                # FastAPI: upload / columns / analyze / report
│   └── requirements.txt
├── frontend/
│   ├── index.html             # Tek sayfa sihirbaz (Yükle → Yapılandır → Sonuç)
│   ├── style.css              # Açık tema tasarım sistemi (turuncu vurgu)
│   └── app.js                 # İstemci mantığı
├── baslat.bat                 # Windows'ta çift tıkla → yerelde çalıştır
└── README.md
```

---

## 🚀 Yerelde Çalıştırma (Windows)

Bağımlılıklar `.venv` içine zaten kuruludur. Çalıştırmak için:

**Kolay yol:** `baslat.bat` dosyasına çift tıklayın; tarayıcıda otomatik açılır.

**Elle:**
```powershell
.\.venv\Scripts\python.exe -m uvicorn main:app --host 127.0.0.1 --port 8000 --app-dir backend
```
Sonra tarayıcıdan **http://127.0.0.1:8000** adresine gidin.

> Bağımlılıkları yeniden kurmak gerekirse:
> ```powershell
> python -m venv .venv
> .\.venv\Scripts\python.exe -m pip install -r backend\requirements.txt
> ```

---

## 🌐 Domaine (Web Sitesine) Yükleme

Bu bir **Python sunucu** uygulamasıdır; statik HTML barındırma (basit cPanel /
Netlify) **tek başına yetmez** — Python çalıştıran bir sunucu gerekir. İki yol:

### Yol A — VPS (tam kontrol, en yaygın)
Bir VPS'te (DigitalOcean, Hetzner, Contabo, Turhost VPS vb.):

1. Sunucuya Python 3.11+ kurun, projeyi kopyalayın, `pip install -r backend/requirements.txt`.
2. Uygulamayı **gunicorn + uvicorn worker** ile çalıştırın:
   ```bash
   pip install gunicorn
   cd backend
   gunicorn -k uvicorn.workers.UvicornWorker main:app --bind 127.0.0.1:8000 --workers 2
   ```
3. Önüne **Nginx** koyun (alan adınızı 8000'e yönlendirir) ve **Let's Encrypt**
   ile ücretsiz HTTPS alın (`certbot`).
4. Servisi kalıcı yapmak için **systemd** birimi yazın (sunucu yeniden başlasa
   da otomatik ayağa kalksın).

Örnek Nginx yönlendirmesi:
```nginx
server {
    server_name denetim.alanadiniz.com;
    client_max_body_size 25M;
    location / { proxy_pass http://127.0.0.1:8000; proxy_set_header Host $host; }
}
```

### Yol B — PaaS (en hızlı, sunucu yönetmeden)
**Render.com**, **Railway** veya **Fly.io** gibi bir platforma Git deposunu
bağlayın. Start komutu:
```
gunicorn -k uvicorn.workers.UvicornWorker main:app --chdir backend --bind 0.0.0.0:$PORT
```
Alan adınızı platformun "custom domain" ayarından bağlarsınız; HTTPS otomatik gelir.

---

## 🔒 Gizlilik / KVKK

- Yüklenen dosyalar `uploads/<oturum-kimliği>/` altında geçici tutulur ve
  `.gitignore` ile depoya **asla** girmez.
- Üretimde, eski oturum klasörlerini periyodik silmek için bir temizlik görevi
  (cron) eklemeniz önerilir.
- İşlenen giriş-çıkış kayıtları kişisel veridir (6698 sayılı KVKK). HTTPS
  kullanın ve gerekiyorsa aydınlatma metni ekleyin.

---

## ⚙️ API Uçları

| Uç | Yöntem | İş |
|---|---|---|
| `/api/upload` | POST (multipart) | Excel yükle, sayfa/başlık/sütun otomatik tespiti |
| `/api/columns` | POST (json) | Sayfa/başlık değişince sütunları yenile |
| `/api/analyze` | POST (json) | Denetimi çalıştır; ihlal + ücret + ceza JSON |
| `/api/report/{token}` | GET | Üretilen çok-sayfalı Excel raporunu indir |
| `/api/health` | GET | Sağlık kontrolü |

---

**Not:** Denetim sonuçları TAHMİNÎDİR; nihai değerlendirme yetkili uzmana aittir.
© 2026 — Tüm hakları saklıdır.
