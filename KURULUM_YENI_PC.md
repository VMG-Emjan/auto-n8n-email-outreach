# B2B E-mail Otomasyonu — Yeni PC Kurulum Talimatı

Bu klasörü (`E-mail Otomasyon`) başka bir Windows PC'ye kopyalayıp aşağıdaki adımları izle.
Otomasyon **Docker gerektirmez** — saf Python ile çalışır. Eski Docker/n8n kurulumu artık zorunlu değil.

**Test durumu (2026-06-19):** Otomasyon uçtan uca doğrulandı. `Test.xlsx` üzerinden Gmail SMTP ile
gerçek e-posta gönderildi, alıcının gelen kutusuna düştü, Excel `Gönderildi=TRUE` işaretlendi,
Türkçe karakterler ve format korundu. Detay: `2026-06-19_b2b-email-test-report.md`.

---

## Ne yapar?

- `2026-06-15_web-recon.xlsx` listesini okur **(asıl dosya yerinde düzenlenir; ayrı çıktı dosyası üretilmez)**.
- Her çalışmada **1 uygun kişiye** e-posta gönderir (spam değil; yavaş ve kontrollü).
- Başarılıysa o satıra `Gönderildi=1` + gönderim zamanı + gönderen hesap yazar.
- Başarısızsa `Gönderildi=0` + hata `Hata` sütununa yazılır; o satır sonraki cycle'da **tekrar denenir**.
- Aynı kişiye/şirkete tekrar göndermez, opt-out listesine asla göndermez.
- PC açık olduğu sürece Görev Zamanlayıcı ile **20 dakikada bir** çalışır.

---

## 1. Gereksinimler

1. **Python 3** kur → https://python.org
   - Kurulumda **"Add Python to PATH"** kutusunu işaretle.
2. **openpyxl** kütüphanesi:
   ```powershell
   py -m pip install openpyxl
   ```
   Doğrula:
   ```powershell
   py -c "import openpyxl; print(openpyxl.__version__)"
   ```

---

## 2. Klasörü yerleştir

Bu klasörü istediğin yere koy (örn. `C:\Users\<kullanici>\Desktop\E-mail Otomasyon`).
Script yolları **kendi konumuna göre** çözer; sabit yol yok.

İçindeki önemli dosyalar:

| Dosya | Görev |
|---|---|
| `run-cycle.ps1` | Tek döngü çalıştırıcı (asıl çalışan) |
| `gorev-zamanlayici-kur.ps1` | 20 dk'lık otomatik görevi kurar |
| `2026-06-15_web-recon.xlsx` | Ana alıcı listesi |
| `Test.xlsx` | Test dosyası |
| `e-mail.txt` | Gönderen hesaplar (`email:şifre`) — **HASSAS** |
| `automation\.env` | Ayarlar (DRY_RUN, limitler) |
| `automation\blocklist.txt` | Opt-out listesi (bu adreslere asla gönderme) |
| `automation\scripts\email_outreach.py` | Asıl mantık |
| `automation\logs\` | Gönderim kayıtları (jsonl) |

---

## 3. Gönderen hesapları gir

`e-mail.txt` dosyasını aç. Her satıra **bir hesap**:

```
hesap1@gmail.com:uygulamasifresi
hesap2@gmail.com:uygulamasifresi
```

**Gmail için ZORUNLU:** Normal şifre çalışmaz (`535 5.7.8 Username and Password not accepted`).
Google Hesabı → Güvenlik → 2 Adımlı Doğrulama açık → **Uygulama Şifresi** oluştur.
- Google 16 haneli şifreyi `xxxx xxxx xxxx xxxx` boşluklu verir → **boşlukları SİL**, bitişik yaz.
- Dosyayı **BOM'suz UTF-8** kaydet (Not Defteri "UTF-8", "UTF-8 with BOM" DEĞİL).
  BOM olursa `'ascii' codec can't encode character '﻿'` hatası verir.

> Birden çok hesap koyarsan yük dağıtılır (spam filtresi kandırmak için değil), bir alıcıya
> hangi hesaptan gidildiyse devamı aynı hesaptan gider.

---

## 4. Ayarlar (`automation\.env`)

```
DRY_RUN=true                 # GÜVENLİ MOD: gerçek gönderim yapmaz. Canlı için false yap.
CREATE_BACKUP_ON_WRITE=true  # Excel'e yazmadan önce yedek alır
ADD_OPTOUT_LINE=true         # E-postaya "yazmayın" çıkış satırı ekler
DAILY_LIMIT_PER_SENDER=20    # Hesap başına günlük tavan
COMPANY_COOLDOWN_HOURS=168   # Aynı şirkete tekrar göndermeden bekleme (168=7 gün)
SENDER_FROM_NAME=Your Name
```

Gmail dışı sağlayıcı kullanırsan `.env` sonundaki `SMTP_DEFAULT_HOST/PORT/SECURITY` satırlarını aç.

---

## 5. Test et (gönderim YAPMADAN)

```powershell
# Liste durumu
.\run-cycle.ps1 -Stats

# Test.xlsx üzerinde, GERÇEK GÖNDERİM OLMADAN dene
.\run-cycle.ps1 -Test -DryRun
```

`action: dry_run` ve doğru satır/e-posta görünüyorsa kurulum sağlam.

### Tek bir gerçek test gönderimi (kendine)
`Test.xlsx` içine kendi e-posta adresini bir satıra yaz (Marka Ismi + Kisi Ismi + E-Mail dolu),
sonra:

```powershell
.\run-cycle.ps1 -Test
```

Gelen kutunu kontrol et. `Test.xlsx`'te o satır `Gönderildi=1` olmalı.

> **Gönderildi konvansiyonu:** `1` = başarılı (bir daha gönderilmez), `0` = başarısız
> (sonraki cycle tekrar denenir), boş = henüz denenmedi. Eski `TRUE` değerleri de "gönderildi"
> sayılır (geri uyumlu).
>
> Not: Aynı adrese ikinci kez göndermek istersen, script o adresi "daha önce gönderildi" diye
> atlar (kayıt: `automation\logs\email_outreach.jsonl` + Excel'deki 1). Yeniden test için
> o satırın `Gönderildi/Manuel Kontrol/Hata` hücrelerini boşalt **ve** log'taki ilgili `sent`
> kaydını arşivle (yoksa dedup yüzünden `idle` der).

---

## 6. CANLIYA AL

1. `automation\.env` içinde **`DRY_RUN=false`** yap.
2. Tek seferlik elle dene:
   ```powershell
   .\run-cycle.ps1
   ```
   Ana listeden 1 kişiye gerçek e-posta gider.
3. Otomatik 20 dk'lık görevi kur (**yönetici PowerShell**):
   ```powershell
   .\gorev-zamanlayici-kur.ps1
   ```
   Artık PC açık oldukça her 20 dakikada bir 1 e-posta gönderilir.

Görevi kaldırmak için:
```powershell
.\gorev-zamanlayici-kur.ps1 -Kaldir
```

---

## 7. İşletim / izleme

- **Loglar:** `automation\logs\email_outreach.jsonl` — her `sent`/`send_error`/`idle` olayı.
- **Yedekler:** `automation\logs\backups\` — yazımdan önceki Excel kopyaları.
- **Liste bitince:** `run-cycle.ps1 -Stats` `pending: 0` der → yeni alıcı listesi gerekir.
- **Opt-out:** "yazmayın / olumsuz" diyen kişinin adresini (veya `@domain`) `automation\blocklist.txt`
  içine ekle. Bu adrese bir daha asla gönderilmez.
- **Yanıt gelenler:** Otomatik takip YOK — el ile yanıtla.

---

## 8. Sık karşılaşılan hatalar

| Hata | Çözüm |
|---|---|
| `Python bulunamadi` | Python kur, PATH'e ekle (Adım 1). |
| `535 ... Username and Password not accepted` | Normal şifre değil, **Uygulama Şifresi** kullan (Adım 3). |
| `'ascii' codec can't encode ... ﻿` | `e-mail.txt` BOM'lu kaydedilmiş → BOM'suz UTF-8 yap. |
| `action: idle, "Uygun satır kalmadı"` | Listede gönderilecek uygun satır yok (hepsi gönderilmiş/eksik/blocklist). |
| Script çalışmıyor (ExecutionPolicy) | `powershell -ExecutionPolicy Bypass -File run-cycle.ps1` ile çağır. |

---

## 9. Güvenlik notları

- `e-mail.txt` **hassastır** — şifre içerir. Başka dosyaya/log'a/journal'a kopyalama, paylaşma.
- Otomasyon, alıcıyı yanıltmaz; gönderen kimliği ve iletişim bilgisi e-postada açıktır.
- Toplu/hızlı gönderim yapmaz: tek seferde 1 e-posta, 20 dk arayla.
- Blocklist'teki adreslere asla gönderilmez.

---

## (Opsiyonel) Eski Docker/n8n yöntemi

Önceki kurulum n8n container içinde `python3 email_outreach.py run-once` çalıştırıyordu
(workflow ID `<WORKFLOW_ID>`, 20 dk schedule). Yeni PC'de Docker kurmak istemiyorsan
**buna gerek yok** — yukarıdaki Python + Görev Zamanlayıcı yöntemi aynı işi yapar ve taşınabilir.
Docker ile devam edeceksen image'ı `docker save n8n-ffmpeg-py:latest -o n8n.tar` ile dışa aktarıp
yeni PC'de `docker load -i n8n.tar` ile yükle, bu klasörü `/data/email-otomasyon` olarak mount et.
