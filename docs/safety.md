[← Back to README](../README.md)

# Safety and rules

## Safety

- `DRY_RUN` defaults to `true`. No e-mail is sent until you set it to `false`.
- Each run sends at most one e-mail, and each sender account is capped per day (`DAILY_LIMIT_PER_SENDER`, default 20).
- Opt-out: addresses and `@domain` entries in `automation/blocklist.txt` never receive e-mail. Every e-mail ends with a line explaining how to opt out (`ADD_OPTOUT_LINE`).
- The same address is never e-mailed twice. There are no automatic follow-ups; replies are answered by hand.
- The workbook is backed up once a day before the first write (`CREATE_BACKUP_ON_WRITE`).
