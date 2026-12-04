# B2B E-mail Automation — New PC Setup Guide

Copy this folder (`E-mail Otomasyon`) to another Windows PC and follow the steps below.
The automation **does not require Docker** — it runs on plain Python. The old Docker/n8n setup is no longer required.

**Test status (2026-06-19):** The automation was verified end to end. A real e-mail was sent via Gmail SMTP
from `Test.xlsx`, it landed in the recipient's inbox, the Excel row was marked `Gönderildi=TRUE`,
and Turkish characters and formatting were preserved. Details: `2026-06-19_b2b-email-test-report.md`.

---

## What does it do?

- Reads the `2026-06-15_web-recon.xlsx` list **(the original file is edited in place; no separate output file is created)**.
- Sends an e-mail to **1 eligible person** per run (not spam; slow and controlled).
- If successful, writes `Gönderildi=1` (sent) + send time + sender account to that row.
- If it fails, writes `Gönderildi=0` + the error to the `Hata` (error) column; that row is **retried** in the next cycle.
- Never sends to the same person/company again, and never sends to the opt-out list.
- Runs **every 20 minutes** via Task Scheduler (Görev Zamanlayıcı) as long as the PC is on.

---

## 1. Requirements

1. Install **Python 3** → https://python.org
   - During installation, tick the **"Add Python to PATH"** box.
2. The **openpyxl** library:
   ```powershell
   py -m pip install openpyxl
   ```
   Verify:
   ```powershell
   py -c "import openpyxl; print(openpyxl.__version__)"
   ```

---

## 2. Place the folder

Put this folder wherever you like (e.g. `C:\Users\<kullanici>\Desktop\E-mail Otomasyon`).
The scripts resolve paths **relative to their own location**; there are no hard-coded paths.

Important files inside:

| File | Role |
|---|---|
| `run-cycle.ps1` | Single-cycle runner (the one that actually runs) |
| `gorev-zamanlayici-kur.ps1` | Sets up the 20-minute automatic task |
| `2026-06-15_web-recon.xlsx` | Main recipient list |
| `Test.xlsx` | Test file |
| `e-mail.txt` | Sender accounts (`email:password`) — **SENSITIVE** |
| `automation\.env` | Settings (DRY_RUN, limits) |
| `automation\blocklist.txt` | Opt-out list (never send to these addresses) |
| `automation\scripts\email_outreach.py` | Core logic |
| `automation\logs\` | Send logs (jsonl) |

---

## 3. Enter the sender accounts

Open the `e-mail.txt` file. **One account** per line:

```
hesap1@gmail.com:uygulamasifresi
hesap2@gmail.com:uygulamasifresi
```

**REQUIRED for Gmail:** A normal password does not work (`535 5.7.8 Username and Password not accepted`).
Google Account → Security → 2-Step Verification on → create an **App Password**.
- Google gives the 16-character password with spaces, as `xxxx xxxx xxxx xxxx` → **DELETE the spaces** and write it as one string.
- Save the file as **UTF-8 without BOM** (Notepad "UTF-8", NOT "UTF-8 with BOM").
  With a BOM you get the error `'ascii' codec can't encode character '﻿'`.

> If you add several accounts, the load is spread across them (not to trick spam filters); whichever
> account was used for a recipient, follow-ups to that recipient go from the same account.

---

## 4. Settings (`automation\.env`)

```
DRY_RUN=true                 # SAFE MODE: does not actually send. Set to false to go live.
CREATE_BACKUP_ON_WRITE=true  # Takes a backup before writing to Excel
ADD_OPTOUT_LINE=true         # Adds a "don't write to me" opt-out line to the e-mail
DAILY_LIMIT_PER_SENDER=20    # Daily cap per account
COMPANY_COOLDOWN_HOURS=168   # Wait before sending to the same company again (168=7 days)
SENDER_FROM_NAME=Your Name
```

If you use a provider other than Gmail, uncomment the `SMTP_DEFAULT_HOST/PORT/SECURITY` lines at the end of `.env`.

---

## 5. Test it (WITHOUT sending)

```powershell
# List status
.\run-cycle.ps1 -Stats

# Try on Test.xlsx, WITHOUT ANY REAL SENDING
.\run-cycle.ps1 -Test -DryRun
```

If you see `action: dry_run` and the right row/e-mail, the setup is sound.

### A single real test send (to yourself)
Put your own e-mail address in a row of `Test.xlsx` (Marka Ismi + Kisi Ismi + E-Mail filled in),
then:

```powershell
.\run-cycle.ps1 -Test
```

Check your inbox. In `Test.xlsx` that row should be `Gönderildi=1`.

> **Gönderildi convention:** `1` = successful (never sent again), `0` = failed
> (retried in the next cycle), empty = not tried yet. Old `TRUE` values also count as "sent"
> (backward compatible).
>
> Note: If you want to send to the same address a second time, the script skips that address as
> "already sent" (record: `automation\logs\email_outreach.jsonl` + the 1 in Excel). To test again,
> clear that row's `Gönderildi/Manuel Kontrol/Hata` cells **and** archive the matching `sent`
> entry in the log (otherwise it says `idle` because of deduplication).

---

## 6. GO LIVE

1. In `automation\.env`, set **`DRY_RUN=false`**.
2. Try it once by hand:
   ```powershell
   .\run-cycle.ps1
   ```
   A real e-mail goes to 1 person from the main list.
3. Set up the automatic 20-minute task (**administrator PowerShell**):
   ```powershell
   .\gorev-zamanlayici-kur.ps1
   ```
   From now on, 1 e-mail is sent every 20 minutes while the PC is on.

To remove the task:
```powershell
.\gorev-zamanlayici-kur.ps1 -Kaldir
```

---

## 7. Operation / monitoring

- **Logs:** `automation\logs\email_outreach.jsonl` — every `sent`/`send_error`/`idle` event.
- **Backups:** `automation\logs\backups\` — Excel copies taken before writing.
- **When the list runs out:** `run-cycle.ps1 -Stats` says `pending: 0` → a new recipient list is needed.
- **Opt-out:** add the address (or `@domain`) of anyone who says "don't write to me / not interested" to
  `automation\blocklist.txt`. That address will never be e-mailed again.
- **Replies:** there is NO automatic follow-up — reply by hand.

---

## 8. Common errors

| Error | Solution |
|---|---|
| `Python bulunamadi` (Python not found) | Install Python and add it to PATH (Step 1). |
| `535 ... Username and Password not accepted` | Use an **App Password**, not your normal password (Step 3). |
| `'ascii' codec can't encode ... ﻿` | `e-mail.txt` was saved with a BOM → save it as UTF-8 without BOM. |
| `action: idle, "Uygun satır kalmadı"` (no eligible rows left) | There are no eligible rows left to send in the list (all sent/incomplete/blocklisted). |
| Script does not run (ExecutionPolicy) | Call it with `powershell -ExecutionPolicy Bypass -File run-cycle.ps1`. |

---

## 9. Security notes

- `e-mail.txt` is **sensitive** — it contains passwords. Do not copy it into another file/log/journal or share it.
- The automation does not mislead recipients; the sender identity and contact details are clear in the e-mail.
- It does not do bulk/fast sending: 1 e-mail at a time, 20 minutes apart.
- Addresses on the blocklist are never e-mailed.

---

## (Optional) Old Docker/n8n method

The previous setup ran `python3 email_outreach.py run-once` inside an n8n container
(workflow ID `<WORKFLOW_ID>`, 20-minute schedule). If you don't want to install Docker on the new PC,
**there is no need** — the Python + Task Scheduler method above does the same job and is portable.
If you want to stay with Docker, export the image with `docker save n8n-ffmpeg-py:latest -o n8n.tar`,
load it on the new PC with `docker load -i n8n.tar`, and mount this folder as `/data/email-otomasyon`.
