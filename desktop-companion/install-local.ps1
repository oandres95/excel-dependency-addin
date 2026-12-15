$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$exe = Join-Path $root "dist\DependencyExplorerDesktopVisible.exe"
$installDir = Join-Path $env:LOCALAPPDATA "DependencyExplorerDesktop"
$startupDir = [Environment]::GetFolderPath("Startup")
$shortcutPath = Join-Path $startupDir "Dependency Explorer Desktop.lnk"

if (-not (Test-Path $exe)) {
  throw "Build the app first with .\build.ps1"
}

New-Item -ItemType Directory -Force -Path $installDir | Out-Null
Copy-Item -LiteralPath $exe -Destination (Join-Path $installDir "DependencyExplorerDesktopVisible.exe") -Force

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = Join-Path $installDir "DependencyExplorerDesktopVisible.exe"
$shortcut.WorkingDirectory = $installDir
$shortcut.Description = "Dependency Explorer Desktop Companion"
$shortcut.Save()

Write-Host "Installed to $installDir"
Write-Host "Startup shortcut created at $shortcutPath"
Write-Host "Restart Windows or run the shortcut to start the companion."
