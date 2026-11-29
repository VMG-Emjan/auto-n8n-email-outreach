# gorev-zamanlayici-kur.ps1
# run-cycle.ps1'i Windows Gorev Zamanlayici'ya 20 dakikada bir calisacak sekilde kaydeder.
# PC acik oldugu surece her 20 dakikada 1 e-posta gonderilir.
#
# Kurmak icin (yonetici PowerShell):
#   .\gorev-zamanlayici-kur.ps1
# Kaldirmak icin:
#   .\gorev-zamanlayici-kur.ps1 -Kaldir

param([switch]$Kaldir)

$ErrorActionPreference = "Stop"
$taskName = "B2B-Email-Outreach-20dk"
$root = $PSScriptRoot
$runner = Join-Path $root "run-cycle.ps1"

if ($Kaldir) {
  if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
    "Gorev kaldirildi: $taskName"
  } else { "Gorev zaten yok: $taskName" }
  return
}

if (-not (Test-Path $runner)) { throw "run-cycle.ps1 bulunamadi: $runner" }

$action = New-ScheduledTaskAction -Execute "powershell.exe" `
  -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$runner`""

# Her 20 dakikada bir, suresiz (PC acik oldugu surece)
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date) `
  -RepetitionInterval (New-TimeSpan -Minutes 20)

$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable `
  -DontStopOnIdleEnd -ExecutionTimeLimit (New-TimeSpan -Minutes 10) `
  -MultipleInstances IgnoreNew

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger `
  -Settings $settings -Description "B2B e-mail outreach - 20 dakikada bir 1 gonderim" `
  -Force | Out-Null

"Gorev kuruldu: $taskName (her 20 dakikada bir)"
"NOT: Gercek gonderim icin automation\.env icinde DRY_RUN=false olmali."
"Durumu gor: Get-ScheduledTask -TaskName $taskName"
