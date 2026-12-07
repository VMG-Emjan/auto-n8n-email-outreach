[← Back to README](../README.md)

# Overview and features

A deliberately slow B2B e-mail outreach automation. Each run picks one eligible lead from an Excel sheet, sends that person an e-mail addressed to them over SMTP and writes the result back into the same workbook. It runs every 20 minutes, either from Windows Task Scheduler or from an n8n workflow in Docker.

## Overview

All the logic lives in one Python script, [`automation/scripts/email_outreach.py`](../automation/scripts/email_outreach.py), which uses openpyxl and smtplib. The script edits the lead workbook in place instead of creating a separate output file, so formatting and Turkish characters are kept. The project started as an n8n workflow that ran the script inside a container. The current setup runs the same script with plain Python and Windows Task Scheduler, and does not need Docker.

More docs: [KURULUM_YENI_PC.md](../KURULUM_YENI_PC.md) (setting it up on a new PC) and [automation/KULLANIM.md](../automation/KULLANIM.md) (how to use it, including the n8n/Docker version).
