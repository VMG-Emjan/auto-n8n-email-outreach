[← Back to README](../README.md)

# Status and limitations

## Status and limitations

- The setup guide records an end-to-end test: a real e-mail sent with Gmail SMTP to a row in `Test.xlsx`, with the row marked and the formatting kept.
- There is no limit on retries. A row that keeps failing is picked again every cycle, and because rows are handled in order it holds up every row after it until it is fixed or flagged.
- When no eligible row is left, the workbook is saved with any new `Manuel Kontrol` flags, even in dry-run mode.
- Replies and bounces are not detected. Opt-outs have to be added to the blocklist by hand.
- The helper scripts are for Windows (PowerShell); the Python script itself runs on any platform.
