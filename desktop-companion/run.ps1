$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$exe = Join-Path $root "dist\DependencyExplorerDesktopVisible.exe"

if (-not (Test-Path $exe)) {
  throw "Build the app first with .\build.ps1"
}

Start-Process -FilePath $exe
