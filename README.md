<div align="center">

<img src="docs/assets/logo.svg" alt="n8n B2B Email Outreach logo" width="120">

# n8n B2B Email Outreach

**Deliberately slow B2B outreach: one e-mail per cycle, written back to your own Excel sheet.**

Every 20 minutes it picks one eligible lead from a workbook, sends one addressed e-mail over SMTP<br />
and records the result in the same row. Runs from Windows Task Scheduler or an n8n workflow in Docker.

[![Python](https://img.shields.io/badge/Python-3%20%2B%20openpyxl-3776ab?style=flat-square&logo=python&logoColor=white)](automation/scripts/email_outreach.py)
[![n8n](https://img.shields.io/badge/n8n-Docker%20optional-ea4b71?style=flat-square)](automation/Dockerfile)
[![Dry run](https://img.shields.io/badge/DRY__RUN-true%20by%20default-f4c430?style=flat-square)](docs/safety.md)
[![Rate](https://img.shields.io/badge/rate-1%20per%20run%2C%2020%2Fday%2Fsender-4493f8?style=flat-square)](docs/reference.md#configuration)

<sub>**English** · [Türkçe sürüm (Releases)](https://github.com/VMG-Emjan/auto-n8n-email-outreach/releases/tag/turkce)</sub>

<a href="#get-started"><img alt="Get started" src="https://img.shields.io/badge/Get%20started-4493F8?style=for-the-badge" height="40"></a> <a href="docs/safety.md"><img alt="Safety" src="https://img.shields.io/badge/Safety-24292f?style=for-the-badge" height="40"></a> <a href="docs/architecture.md"><img alt="How a cycle works" src="https://img.shields.io/badge/How%20a%20cycle%20works-24292f?style=for-the-badge" height="40"></a>

<br />

<img src="docs/assets/hero.svg" alt="Every 20 minutes, run-once, first eligible row, DRY_RUN check, write back to the workbook." width="1000" />

<sub>One row, one e-mail, one result written back. Then wait 20 minutes.</sub>

<img src="docs/assets/readme/screen-dry-run.jpg" alt="Real output of email_outreach.py stats and run-once in dry-run mode on a fictitious workbook." width="1000" />

<sub>Real output of `email_outreach.py stats` and `run-once` with `DRY_RUN=true` on a fictitious workbook. No e-mail was sent and no SMTP account was configured.</sub>

</div>

## What n8n B2B Email Outreach does

Bulk mailers get flagged as spam and lose track of who was contacted. This automation goes the other way: all
logic lives in one script, [`automation/scripts/email_outreach.py`](automation/scripts/email_outreach.py),
which edits the lead workbook in place (formatting and Turkish characters kept) and logs every event to JSONL.

| Feature | Details |
|---|---|
| One per run | At most one e-mail per cycle; per-sender daily cap (default 20) |
| Eligibility | Skips sent and flagged rows; flags missing data and blocklisted addresses |
| Cooldown | Same company not e-mailed again within 168 hours |
| Senders | Several SMTP accounts; sticks to the account already used for a recipient |
| Write-back | `Gönderildi`, `Gönderim Zamanı`, `Gönderen Hesap`, `Hata` |
| Input | The `ai-apollo-recon-agent` column layout plus `Gönderildi` |

## Get started

```powershell
py -m pip install openpyxl
.\run-cycle.ps1 -Stats          # show sheet statistics without sending
.\run-cycle.ps1 -Test -DryRun   # test run against Test.xlsx
```

Real sends, the scheduled task and the n8n/Docker version are covered in
[setup and reference](docs/reference.md#getting-started-windows-no-docker) and [KURULUM_YENI_PC.md](KURULUM_YENI_PC.md).

## Showcases

### Which row gets the next e-mail

<img src="docs/assets/readme/eligibility.svg" alt="Row 2 already sent is skipped, rows 3 and 4 need review, row 5 is chosen." width="800" />

<img src="docs/assets/readme/screen-input.jpg" alt="The fictitious Test.xlsx used for the run and its blocklist." width="800" />

<sub>The fictitious input used for the run above. `run-once` skipped rows 2-4 and chose row 5, as shown in the hero screenshot.</sub>

### Sheet statistics and the JSONL log

<img src="docs/assets/readme/stats.svg" alt="stats reports rows, sent, manual control, pending and dry_run." width="800" />

<img src="docs/assets/readme/screen-dry-run.jpg" alt="stats output, run-once dry-run output and the JSONL event." width="800" />

<sub>Real output of `stats`, `run-once` and the resulting `email_outreach.jsonl` line (local path shown as `<repo>`).</sub>

## How it works

Task Scheduler (`run-cycle.ps1`) or an n8n schedule calls `email_outreach.py run-once`: load senders, blocklist
and log, take a file lock, find the first eligible row, stop if `DRY_RUN`, otherwise send and write back.
[The full cycle and write-back rules →](docs/architecture.md)

## Quality

- `stats` and a dry-run `run-once` were run for this README on a fictitious workbook (screenshots above).
- The setup guide records one real end-to-end send with Gmail SMTP to a `Test.xlsx` row.
- No automated test suite in the repository.

## Known limitations

- No retry limit: a failing row is picked every cycle and holds up later rows.
- Replies and bounces are not detected; opt-outs are added to the blocklist by hand.
- The n8n workflow export is not included.

More in [status and limitations](docs/limitations.md).

## Documentation

| Page | Contents |
|---|---|
| [Overview](docs/overview.md) | Script, history, more docs |
| [How it works](docs/architecture.md) | Cycle, eligibility, write-back, input workbook |
| [Safety](docs/safety.md) | Dry run, caps, opt-out, backups |
| [Setup and reference](docs/reference.md) | Configuration, getting started, Docker / n8n, project structure |
| [Status and limitations](docs/limitations.md) | Known gaps |
| [automation/KULLANIM.md](automation/KULLANIM.md) | Usage guide (Turkish) |
