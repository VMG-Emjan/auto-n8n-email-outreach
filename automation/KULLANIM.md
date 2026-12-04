# E-mail Outreach Automation — Usage

A B2B e-mail automation based on n8n + Python (openpyxl). Every 20 minutes n8n runs the
Python script; the script reads the Excel workbook, picks **1** eligible recipient, sends the e-mail
and writes `1` (successful) to the `Gönderildi` (sent) column. If it fails, it writes `0` (retried).
The original Excel file is edited **in place**; no separate output file is created. Excel reading/writing
is done with Python (the n8n xlsx node is not used) → formatting and Turkish characters are preserved.

## Components

| Item | Location |
|-----|-----|
| Excel data | `2026-06-15_web-recon.xlsx` |
| Script | `automation/scripts/email_outreach.py` |
| Settings | `automation/.env` |
| Sender accounts | `e-mail.txt` (each line `email:password`) |
| Blocklist | `automation/blocklist.txt` |
| Logs | `automation/logs/email_outreach.jsonl` |
| Daily backup | `automation/logs/backups/` |
| n8n workflow | "Excel B2B E-mail Outreach - 20 Dakika" (ID `<WORKFLOW_ID>`) |
| Docker image | `n8n-ffmpeg-py:latest` (n8n + ffmpeg + python3 + openpyxl) |

## Path mapping inside the container
`%USERPROFILE%\Desktop\Veri Analizi\E-mail Otomasyon` → `/data/email-otomasyon`

## GOING LIVE (3 steps)

1. **Enter the sender accounts** — in `e-mail.txt`, one account per line:
   ```
   hesap1@gmail.com:uygulama-sifresi
   hesap2@gmail.com:uygulama-sifresi
   ...
   ```
   - Gmail → SMTP is automatic (smtp.gmail.com:587, an app password is required).
   - For anything other than Gmail, uncomment `SMTP_DEFAULT_HOST/PORT/SECURITY` in `automation/.env`.

2. **Turn off DRY_RUN** — set `DRY_RUN=false` in `automation/.env`, then:
   ```powershell
   docker restart n8n
   ```

3. **Activate the workflow** — http://localhost:5678 → open the workflow → **Active** at the top right.
   From now on, as long as the computer + Docker are running, 1 e-mail goes out every 20 minutes.

## Test commands (PowerShell)

```powershell
# Status
docker exec n8n python3 /data/email-otomasyon/automation/scripts/email_outreach.py stats
# Single run (while DRY_RUN=true NO e-mail is SENT and Excel is NOT WRITTEN)
docker exec n8n python3 /data/email-otomasyon/automation/scripts/email_outreach.py run-once
```

## Rules applied
- Rows with Gönderildi=1 (or TRUE/evet etc.) / a filled Manuel Kontrol (manual check) are skipped. `Gönderildi=0` or empty = retried.
- No person / company / valid e-mail → `Manuel Kontrol=TRUE` + the reason in the `Hata` (error) column.
- Addresses/domains in `blocklist.txt` are NEVER e-mailed (opt-out).
- The same e-mail address is never sent to twice; the same company is not e-mailed again within `COMPANY_COOLDOWN_HOURS` (default 168 h = 7 days).
- Whichever account was used for a recipient, later contact goes from the same account (sender pin).
- Daily limit per account `DAILY_LIMIT_PER_SENDER` (default 20); if all are full, it waits.
- At most 1 e-mail per run. If it fails, `Gönderildi=0` + `Hata` are written; the next cycle retries.
- No automatic follow-up for people who reply → manual.

## If someone says "don't write to me again"
Add that address (or `@domain`) to the `automation/blocklist.txt` file. It takes effect immediately.
