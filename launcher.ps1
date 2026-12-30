$ErrorActionPreference = "Stop"
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $dir

$baseUrl = "http://127.0.0.1:8000"
$healthUrl = "$baseUrl/api/health"
$wantVersion = 7
$stdoutLog = Join-Path $dir "server.log"
$stderrLog = Join-Path $dir "server_err.log"

function Get-Health {
  try {
    return Invoke-RestMethod -Uri $healthUrl -TimeoutSec 2
  } catch {
    return $null
  }
}

function Show-Msg($msg) {
  Add-Type -AssemblyName System.Windows.Forms
  [System.Windows.Forms.MessageBox]::Show($msg, "Surbhi Collection", "OK", "Information") | Out-Null
}

function Find-Python {
  $cmd = Get-Command python -ErrorAction SilentlyContinue
  if ($cmd) { return $cmd.Source }
  foreach ($c in @(
    "$env:USERPROFILE\anaconda3\python.exe",
    "$env:USERPROFILE\miniconda3\python.exe",
    "$env:USERPROFILE\miniconda3\envs\BAHterminal\python.exe"
  )) {
    if (Test-Path $c) { return $c }
  }
  return $null
}

$health = Get-Health

# If an older version of the server is still running in the background, replace it cleanly
if ($health -and ($health.version -ne $wantVersion)) {
  try {
    Invoke-RestMethod -Uri "$baseUrl/api/shutdown" -Method POST -TimeoutSec 3 | Out-Null
  } catch {}
  Start-Sleep -Milliseconds 1200
  $health = Get-Health
}

if (-not $health) {
  $py = Find-Python
  if (-not $py) {
    Show-Msg "Python was not found on this computer."
    exit 1
  }

  Start-Process -FilePath $py `
    -ArgumentList "-m", "uvicorn", "server:app", "--host", "127.0.0.1", "--port", "8000" `
    -WorkingDirectory $dir `
    -WindowStyle Hidden `
    -RedirectStandardOutput $stdoutLog `
    -RedirectStandardError $stderrLog

  $ok = $false
  for ($i = 0; $i -lt 50; $i++) {
    Start-Sleep -Milliseconds 300
    $h = Get-Health
    if ($h -and $h.ok) { $ok = $true; break }
  }
  if (-not $ok) {
    Show-Msg "Could not start Surbhi Collection helper.`nPlease check server_err.log inside:`n$dir"
    exit 1
  }
}

# Open ONE single Chrome/Edge window (Tab 1 = App, Tab 2 = WhatsApp Web when opened)
try {
  $res = Invoke-RestMethod -Uri "$baseUrl/api/launch?open_wa=false" -Method POST -TimeoutSec 40
  if (-not $res.playwright) { Start-Process $baseUrl }
} catch {
  Start-Process $baseUrl
}
