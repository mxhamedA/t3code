param(
  [string]$UpstreamRemote = 'upstream',
  [string]$UpstreamBranch = 'main',
  [switch]$SkipChecks
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot

Push-Location $repoRoot
try {
  $dirty = git status --porcelain
  if ($dirty) {
    throw "Working tree has uncommitted changes. Commit or stash them before syncing."
  }

  $branch = (git rev-parse --abbrev-ref HEAD).Trim()
  Write-Host "Current branch: $branch"

  $remotes = git remote
  if (-not ($remotes -contains $UpstreamRemote)) {
    Write-Host "Remote '$UpstreamRemote' is not configured. Add it once with:"
    Write-Host "  git remote add upstream https://github.com/pingdotgg/t3code.git"
    Write-Host "Falling back to fetching origin..."
    git fetch origin
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
  } else {
    Write-Host "Fetching $UpstreamRemote/$UpstreamBranch..."
    git fetch $UpstreamRemote $UpstreamBranch
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    Write-Host "Rebasing $branch onto $UpstreamRemote/$UpstreamBranch..."
    git rebase "$UpstreamRemote/$UpstreamBranch"
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
  }

  $vitePlusEnv = Join-Path $env:APPDATA 'vite-plus\env.ps1'
  if (Test-Path $vitePlusEnv) {
    . $vitePlusEnv
  }

  if (-not $SkipChecks) {
    Write-Host 'Running vp run check...'
    vp run check
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
  }

  Write-Host 'Rebuilding Nightly custom frontend with per-machine bridge token...'
  & (Join-Path $PSScriptRoot 'build-nightly-web.ps1')
  if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

  Write-Host 'Done! T3 Code (Nightly) will hot-reload the updated frontend automatically.'
} finally {
  Pop-Location
}
