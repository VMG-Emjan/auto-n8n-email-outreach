# run-cycle.ps1
# B2B e-mail otomasyonu - tek dongu calistirici (Docker GEREKTIRMEZ).
# Gorev Zamanlayici bunu 20 dakikada bir cagirir.
#
# Kullanim:
#   .\run-cycle.ps1                 -> ana liste (2026-06-15_web-recon.xlsx) uzerinde 1 gonderim
#   .\run-cycle.ps1 -Test           -> Test.xlsx uzerinde calisir
#   .\run-cycle.ps1 -DryRun         -> hicbir e-posta gondermeden dener
#   .\run-cycle.ps1 -Stats          -> liste istatistigi yazar (gonderim yapmaz)
#
# Gereksinim: Python 3 + openpyxl  (kurulum: py -m pip install openpyxl)

param(
  [switch]$Test,
  [switch]$DryRun,
  [switch]$Stats
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot

# --- Python bul ---
$py = (Get-Command py -ErrorAction SilentlyContinue)
if ($py) { $python = "py" } else {
  $py = (Get-Command python -ErrorAction SilentlyContinue)
  if ($py) { $python = "python" } else { throw "Python bulunamadi. https://python.org adresinden Python 3 kur." }
}

# --- .env oku (KEY=VALUE) ---
$envFile = Join-Path $root "automation\.env"
if (Test-Path $envFile) {
  foreach ($line in Get-Content $envFile -Encoding UTF8) {
    $t = $line.Trim()
    if ($t -eq "" -or $t.StartsWith("#")) { continue }
    $kv = $t -split "=", 2
    if ($kv.Count -eq 2) { Set-Item -Path ("Env:" + $kv[0].Trim()) -Value $kv[1].Trim() }
  }
}

# --- Yollar (her zaman bu klasore gore) ---
if ($Test) { $env:XLSX_PATH = Join-Path $root "Test.xlsx" }
else       { $env:XLSX_PATH = Join-Path $root "2026-06-15_web-recon.xlsx" }
$env:EMAIL_FILE     = Join-Path $root "e-mail.txt"
$env:BLOCKLIST_FILE = Join-Path $root "automation\blocklist.txt"
$env:LOG_DIR        = Join-Path $root "automation\logs"

# --- DryRun override (komut satiri .env'i ezer) ---
if ($DryRun) { $env:DRY_RUN = "true" }

$script = Join-Path $root "automation\scripts\email_outreach.py"
$cmd = if ($Stats) { "stats" } else { "run-once" }

& $python $script $cmd
exit $LASTEXITCODE
