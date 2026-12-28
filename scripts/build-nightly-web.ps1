$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$tokenPath = Join-Path (Join-Path $env:USERPROFILE '.t3-256teams') 'bridge-token'

if (-not (Test-Path $tokenPath)) {
  throw "Bridge token not found at $tokenPath. Start scripts\teams256-bridge-start.vbs first so the bridge generates its per-machine secret."
}

$env:VITE_TEAMS256_BRIDGE_TOKEN = (Get-Content -LiteralPath $tokenPath -Raw).Trim()
if ([string]::IsNullOrWhiteSpace($env:VITE_TEAMS256_BRIDGE_TOKEN)) {
  throw "Bridge token at $tokenPath is empty."
}

$vitePlusEnv = Join-Path $env:APPDATA 'vite-plus\env.ps1'
if (Test-Path $vitePlusEnv) {
  . $vitePlusEnv
}

Push-Location $repoRoot
try {
  vp run --filter @t3tools/web build
  if ($LASTEXITCODE -ne 0) {
    exit $LASTEXITCODE
  }
} finally {
  Pop-Location
}
