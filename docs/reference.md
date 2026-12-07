[← Back to README](../README.md)

# Setup and reference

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

[`automation/Dockerfile`](../automation/Dockerfile) adds Python 3 and openpyxl to an n8n image. n8n's hardened Alpine image has no `apk` package manager, so a multi-stage build copies the Python interpreter and its packages from `alpine:3.22`. The build starts from a local custom image, `n8n-ffmpeg:latest`, which is not in this repo; build that image first or change the `FROM` line. Mount the project at `/data/email-otomasyon`. An n8n workflow on a 20-minute schedule then runs `run-once` (the workflow export is not included). To run it by hand:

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
