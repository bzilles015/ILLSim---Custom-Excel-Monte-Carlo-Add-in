# Zips build\ILLSim.xlam, the walkthrough and the examples into build\ILLSim-<version>.zip.
# Run build.ps1 first.  Usage:  pwsh -File tools\package-release.ps1 [-Notes build\Verification.txt]
param([string]$Notes)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$version = [regex]::Match((Get-Content "$root\build.ps1" -Raw), "\`$Version = '([\d.]+)'").Groups[1].Value
if (-not $version) { throw 'Version not found in build.ps1' }
$stage = Join-Path $env:TEMP ('illsim_package_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory "$stage\More examples" | Out-Null
foreach ($f in 'build\ILLSim.xlam', 'install.ps1', 'LICENSE', 'CHANGELOG.md', 'examples\Start here.html', 'docs\Quick start.pdf') { Copy-Item "$root\$f" $stage }
foreach ($f in Get-ChildItem "$root\examples" -Filter *.xlsx) {
    $to = if ($f.Name -match '^0\d ') { "$stage\More examples" } else { $stage }
    Copy-Item $f.FullName $to
}
if ($Notes) { Copy-Item $Notes "$stage\Verification.txt" }
$zip = "$root\build\ILLSim-$version.zip"
Compress-Archive -Path "$stage\*" -DestinationPath $zip -Force
Remove-Item $stage -Recurse -Force
"Packaged: $zip"
