# E-posta Outreach Otomasyonu — Kullanım

n8n + Python (openpyxl) tabanlı B2B e-posta otomasyonu. n8n her 20 dakikada bir
Python script'i çalıştırır; script Excel'i okur, uygun **1** alıcı seçer, e-posta
gönderir ve `Gönderildi` sütununa `1` (başarılı) yazar. Başarısızsa `0` yazar (tekrar denenir).
Asıl Excel **yerinde** düzenlenir, ayrı çıktı dosyası üretilmez. Excel okuma/yazma Python ile
yapılır (n8n xlsx node'u kullanılmaz) → format ve Türkçe karakter korunur.

## Bileşenler

| Şey | Yer |
|-----|-----|
| Excel veri | `2026-06-15_web-recon.xlsx` |
| Script | `automation/scripts/email_outreach.py` |
| Ayarlar | `automation/.env` |
| Gönderen hesaplar | `e-mail.txt` (her satır `email:şifre`) |
| Engelleme listesi | `automation/blocklist.txt` |
| Loglar | `automation/logs/email_outreach.jsonl` |
| Günlük yedek | `automation/logs/backups/` |
| n8n workflow | "Excel B2B E-mail Outreach - 20 Dakika" (ID `<WORKFLOW_ID>`) |
| Docker imaj | `n8n-ffmpeg-py:latest` (n8n + ffmpeg + python3 + openpyxl) |

## Container içi yol eşlemesi
`%USERPROFILE%\Desktop\Veri Analizi\E-mail Otomasyon` → `/data/email-otomasyon`

## CANLI GÖNDERİME ALMA (3 adım)

1. **Gönderen hesapları gir** — `e-mail.txt` içine her satıra bir hesap:
   ```
   hesap1@gmail.com:uygulama-sifresi
   hesap2@gmail.com:uygulama-sifresi
   ...
   ```
   - Gmail → SMTP otomatik (smtp.gmail.com:587, app password gerekir).
   - Gmail değilse `automation/.env` içinde `SMTP_DEFAULT_HOST/PORT/SECURITY` aç.

2. **DRY_RUN kapat** — `automation/.env` içinde `DRY_RUN=false` yap, sonra:
   ```powershell
   docker restart n8n
   ```

3. **Workflow'u aktif et** — http://localhost:5678 → workflow'u aç → sağ üst **Active**.
   Artık bilgisayar + Docker açık olduğu sürece her 20 dk'da 1 e-posta gider.

## Test komutları (PowerShell)

```powershell
# Durum
docker exec n8n python3 /data/email-otomasyon/automation/scripts/email_outreach.py stats
# Tek sefer (DRY_RUN=true iken e-posta GİTMEZ, Excel YAZILMAZ)
docker exec n8n python3 /data/email-otomasyon/automation/scripts/email_outreach.py run-once
```

## Uygulanan kurallar
- Gönderildi=1 (veya TRUE/evet vb.) / Manuel Kontrol dolu satır atlanır. `Gönderildi=0` veya boş = tekrar denenir.
- Kişi / şirket / geçerli e-posta yoksa → `Manuel Kontrol=TRUE` + sebep `Hata` sütununda.
- `blocklist.txt`'teki adres/domain'lere ASLA gönderilmez (opt-out).
- Aynı e-postaya 2. kez gönderilmez; aynı şirkete `COMPANY_COOLDOWN_HOURS` (vars. 168s=7g) içinde tekrar gönderilmez.
- 1 alıcıya hangi hesaptan gidildiyse sonraki iletişim aynı hesaptan (sender pin).
- Hesap başına günlük limit `DAILY_LIMIT_PER_SENDER` (vars. 20); hepsi dolarsa bekler.
- Her çalışmada max 1 e-posta. Başarısızsa `Gönderildi=0` + `Hata` yazılır; sonraki cycle tekrar denenir.
- Yanıt veren kişiye otomatik takip yok → manuel.

## Bir kişi "tekrar yazmayın" derse
`automation/blocklist.txt` dosyasına o adresi (veya `@domain`) ekle. Anında devreye girer.
