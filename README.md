# n8n B2B Email Outreach

> 🇹🇷 **Türkçe sürüm:** Bu projenin Türkçe belgeli hâli [Releases → Türkçe sürüm](https://github.com/VMG-Emjan/auto-n8n-email-outreach/releases/tag/turkce) altında. *(A Turkish-language edition is available under Releases.)*

A deliberately slow B2B e-mail outreach automation. Each run picks one eligible lead from an Excel sheet, sends that person an e-mail addressed to them over SMTP and writes the result back into the same workbook. It runs every 20 minutes, either from Windows Task Scheduler or from an n8n workflow in Docker.

<!-- TODO: add demo GIF here -->

## Overview

All the logic lives in one Python script, [`automation/scripts/email_outreach.py`](automation/scripts/email_outreach.py), which uses openpyxl and smtplib. The script edits the lead workbook in place instead of creating a separate output file, so formatting and Turkish characters are kept. The project started as an n8n workflow that ran the script inside a container. The current setup runs the same script with plain Python and Windows Task Scheduler, and does not need Docker.

More docs: [KURULUM_YENI_PC.md](KURULUM_YENI_PC.md) (setting it up on a new PC) and [automation/KULLANIM.md](automation/KULLANIM.md) (how to use it, including the n8n/Docker version).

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

## Safety

- `DRY_RUN` defaults to `true`. No e-mail is sent until you set it to `false`.
- Each run sends at most one e-mail, and each sender account is capped per day (`DAILY_LIMIT_PER_SENDER`, default 20).
- Opt-out: addresses and `@domain` entries in `automation/blocklist.txt` never receive e-mail. Every e-mail ends with a line explaining how to opt out (`ADD_OPTOUT_LINE`).
- The same address is never e-mailed twice. There are no automatic follow-ups; replies are answered by hand.
- The workbook is backed up once a day before the first write (`CREATE_BACKUP_ON_WRITE`).

## Input workbook

The active sheet must have the columns `Marka Ismi` (company), `Kisi Ismi` (contact name) and `Gönderildi` (sent status). The script reads the e-mail from `E-Mail` and falls back to `E-Mail 2`. It adds `Manuel Kontrol`, `Hata`, `Gönderim Zamanı` and `Gönderen Hesap` if they are missing. This is the column layout produced by the `ai-apollo-recon-agent` project, plus a `Gönderildi` column.

## Configuration

All settings are environment variables. `run-cycle.ps1` reads them from `automation/.env`, which is not committed, and sets the file paths relative to the repo folder.

| Variable | Default | Purpose |
|---|---|---|
| `DRY_RUN` | `true` | Test without sending e-mail or marking rows |
| `DAILY_LIMIT_PER_SENDER` | `20` | Daily cap for each sender account |
| `COMPANY_COOLDOWN_HOURS` | `168` | Minimum wait before e-mailing the same company again |
| `ADD_OPTOUT_LINE` | `true` | Add the opt-out line to each e-mail |
| `CREATE_BACKUP_ON_WRITE` | `true` | Daily workbook backup in `logs/backups/` |
| `SENDER_FROM_NAME` | `Your Name` | Name shown in the From field |
| `SMTP_DEFAULT_HOST` / `_PORT` / `_SECURITY` | none | Mail server settings for providers that are not detected automatically |
| `XLSX_PATH`, `EMAIL_FILE`, `BLOCKLIST_FILE`, `LOG_DIR` | paths under `/data/` inside the container | Where files are stored |
| `ATTACHMENT_PATH` | none | Optional file to attach |

Sender accounts go in `e-mail.txt`, one `you@example.com:app-password` per line. The SMTP server is chosen from the e-mail domain for Gmail, Outlook/Hotmail, Office 365 and Yandex. Gmail needs an app password. If `e-mail.txt` does not exist, you can define up to five accounts with the `SMTP_1_*` … `SMTP_5_*` variables. The subject and body are written in Turkish in `build_email()`, with a placeholder company name, calendar link and phone numbers. Edit them before use.

## Getting started (Windows, no Docker)

```powershell
py -m pip install openpyxl
.\run-cycle.ps1 -Stats          # show sheet statistics without sending
.\run-cycle.ps1 -Test -DryRun   # test run against Test.xlsx
# Set DRY_RUN=false in automation\.env, then:
.\run-cycle.ps1 -Test           # one real send to Test.xlsx (put your own address in it)
# From an administrator PowerShell:
.\gorev-zamanlayici-kur.ps1          # registers the task "B2B-Email-Outreach-20dk"
.\gorev-zamanlayici-kur.ps1 -Kaldir  # removes it
```

Without `-Test`, the runner works on `2026-06-15_web-recon.xlsx` in the repo folder. The scheduled task runs every 20 minutes while the PC is on, stops any single run after 10 minutes and skips a run if the previous one is still going.

## Docker / n8n version

[`automation/Dockerfile`](automation/Dockerfile) adds Python 3 and openpyxl to an n8n image. n8n's hardened Alpine image has no `apk` package manager, so a multi-stage build copies the Python interpreter and its packages from `alpine:3.22`. The build starts from a local custom image, `n8n-ffmpeg:latest`, which is not in this repo; build that image first or change the `FROM` line. Mount the project at `/data/email-otomasyon`. An n8n workflow on a 20-minute schedule then runs `run-once` (the workflow export is not included). To run it by hand:

```powershell
docker exec n8n python3 /data/email-otomasyon/automation/scripts/email_outreach.py stats
```

## Project structure

```
automation/
├── scripts/email_outreach.py   core logic (run-once | stats)
├── Dockerfile                  n8n image plus Python 3 and openpyxl
└── KULLANIM.md                 usage guide
run-cycle.ps1                   runs one cycle and loads automation/.env
gorev-zamanlayici-kur.ps1       adds or removes the 20-minute scheduled task
KURULUM_YENI_PC.md              setup guide
```

## Status and limitations

- The setup guide records an end-to-end test: a real e-mail sent with Gmail SMTP to a row in `Test.xlsx`, with the row marked and the formatting kept.
- There is no limit on retries. A row that keeps failing is picked again every cycle, and because rows are handled in order it holds up every row after it until it is fixed or flagged.
- When no eligible row is left, the workbook is saved with any new `Manuel Kontrol` flags, even in dry-run mode.
- Replies and bounces are not detected. Opt-outs have to be added to the blocklist by hand.
- The helper scripts are for Windows (PowerShell); the Python script itself runs on any platform.
