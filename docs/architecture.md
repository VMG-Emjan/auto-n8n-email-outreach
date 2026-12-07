[← Back to README](../README.md)

# How it works

## How a cycle works

```
Task Scheduler (run-cycle.ps1) or n8n schedule, every 20 min
 └─ email_outreach.py run-once
     1. Load sender accounts, the opt-out blocklist and the JSONL send log
     2. Take a file lock so two runs cannot overlap
     3. Open the workbook and add any missing tracking columns
     4. Find the first eligible row
     5. If DRY_RUN is on: log the chosen row and stop (nothing sent, row not marked)
     6. Choose a sender: the account already used for this recipient, or else the
        least-used account that is still under its daily limit
     7. Send over SMTP (STARTTLS or SSL)
     8. Write the result to the row, back up the workbook (once a day) and log the event
```

**Which rows are eligible:**
- **Skipped:** rows where `Gönderildi` (sent) already holds a "sent" value (`1`, `TRUE`, `evet`, `yes`, …) or where `Manuel Kontrol` (manual check) is set.
- **Flagged for manual review** (`Manuel Kontrol=TRUE`, with the reason in `Hata`): no company name, no contact name, no valid e-mail in `E-Mail` or `E-Mail 2`, an address or domain on the blocklist, or an address already e-mailed according to the log or the sheet.
- **Postponed, not flagged:** the same company received an e-mail within `COMPANY_COOLDOWN_HOURS` (default 168 hours, or 7 days).

**What gets written back:**

| Outcome | Result |
|---|---|
| Sent | `Gönderildi=1`, plus `Gönderim Zamanı` (time sent) and `Gönderen Hesap` (sender account); `Hata` (error) is cleared |
| SMTP error | `Gönderildi=0` and `Hata` set to the error. The row is tried again next cycle, and the script exits with code 1. |
| Nothing eligible, or every sender at its daily limit | An `idle` event in the log |

Every event (`sent`, `send_error`, `dry_run`, `idle`, `fatal_error`) is added to `email_outreach.jsonl` in `LOG_DIR`, which is `automation/logs/` when you use `run-cycle.ps1`.

## Input workbook

The active sheet must have the columns `Marka Ismi` (company), `Kisi Ismi` (contact name) and `Gönderildi` (sent status). The script reads the e-mail from `E-Mail` and falls back to `E-Mail 2`. It adds `Manuel Kontrol`, `Hata`, `Gönderim Zamanı` and `Gönderen Hesap` if they are missing. This is the column layout produced by the `ai-apollo-recon-agent` project, plus a `Gönderildi` column.
