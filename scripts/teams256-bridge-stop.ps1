$ErrorActionPreference = "SilentlyContinue"
if (Get-ScheduledTask -TaskName "256teams-T3-Bridge") {
  Stop-ScheduledTask -TaskName "256teams-T3-Bridge"
  Unregister-ScheduledTask -TaskName "256teams-T3-Bridge" -Confirm:$false
  Write-Output "Removed Scheduled Task: 256teams-T3-Bridge"
}
$startupLink = Join-Path ([Environment]::GetFolderPath("Startup")) "256teams-t3-bridge.vbs"
if (Test-Path $startupLink) {
  Remove-Item -Force $startupLink
  Write-Output "Removed Startup launcher: $startupLink"
}
Get-CimInstance Win32_Process -Filter "Name='node.exe'" |
  Where-Object { $_.CommandLine -like '*teams256-bridge.mjs*' } |
  ForEach-Object {
    Stop-Process -Id $_.ProcessId -Force
    Write-Output "Stopped 256teams bridge (PID $($_.ProcessId))"
  }
Write-Output "Done. In T3 Code Nightly, run Ctrl+K -> Custom frontend -> Restore bundled frontend to switch back."
