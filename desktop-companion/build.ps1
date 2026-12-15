$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $root "src"
$dist = Join-Path $root "dist"
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (-not (Test-Path $csc)) {
  $csc = "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
}

if (-not (Test-Path $csc)) {
  throw "Could not find the .NET Framework C# compiler."
}

New-Item -ItemType Directory -Force -Path $dist | Out-Null

$sources = Get-ChildItem $src -Filter *.cs | Sort-Object Name | ForEach-Object { $_.FullName }
$out = Join-Path $dist "DependencyExplorerDesktopVisible.exe"

& $csc `
  /nologo `
  /target:winexe `
  /platform:x86 `
  /out:$out `
  /reference:System.dll `
  /reference:System.Core.dll `
  /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll `
  /reference:"$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\WPF\UIAutomationClient.dll" `
  /reference:"$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\WPF\UIAutomationTypes.dll" `
  /reference:Microsoft.CSharp.dll `
  $sources

if ($LASTEXITCODE -ne 0) {
  throw "Compilation failed with exit code $LASTEXITCODE."
}

Write-Host "Built $out"
