$ErrorActionPreference = "Stop"

$installDir = Join-Path $env:LOCALAPPDATA "DependencyExplorerDesktop"
$startupDir = [Environment]::GetFolderPath("Startup")
$shortcutPath = Join-Path $startupDir "Dependency Explorer Desktop.lnk"

Get-Process DependencyExplorerDesktopVisible -ErrorAction SilentlyContinue | Stop-Process -Force

if (Test-Path $shortcutPath) {
  Remove-Item -LiteralPath $shortcutPath -Force
}

if (Test-Path $installDir) {
  Remove-Item -LiteralPath $installDir -Recurse -Force
}

Write-Host "Dependency Explorer Desktop Companion removed."
