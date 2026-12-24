$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$projectRoot = Split-Path -Parent $PSScriptRoot
$nodeDir = Join-Path $projectRoot '.node'
$nodeExe = Join-Path $nodeDir 'node.exe'

if (Test-Path $nodeExe) {
  Write-Host "Portable Node.js already available at $nodeDir"
  exit 0
}

$arch = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
$version = 'v22.14.0'

try {
  $index = Invoke-RestMethod -Uri 'https://nodejs.org/dist/index.json' -UseBasicParsing -TimeoutSec 15
  $lts22 = $index | Where-Object { $_.lts -and $_.version -like 'v22.*' } | Select-Object -First 1
  if ($lts22 -and $lts22.version) {
    $version = $lts22.version
  }
} catch {
  Write-Host "Using fallback Node.js LTS version $version..."
}

$zipName = "node-$version-win-$arch.zip"
$url = "https://nodejs.org/dist/$version/$zipName"
$tempZip = Join-Path $env:TEMP $zipName
$tempExtract = Join-Path $env:TEMP "node_extract_$([Guid]::NewGuid().ToString('N'))"

Write-Host "Downloading portable Node.js $version ($arch) - no admin rights needed..."
Invoke-WebRequest -Uri $url -OutFile $tempZip -UseBasicParsing

Write-Host "Extracting portable Node.js..."
New-Item -ItemType Directory -Path $tempExtract -Force | Out-Null
Expand-Archive -Path $tempZip -DestinationPath $tempExtract -Force

$innerDir = Get-ChildItem -Path $tempExtract -Directory | Select-Object -First 1
if (-not $innerDir) {
  throw 'Failed to locate extracted Node.js folder.'
}

if (Test-Path $nodeDir) {
  Remove-Item -Path $nodeDir -Recurse -Force
}
Move-Item -Path $innerDir.FullName -Destination $nodeDir

Remove-Item -Path $tempZip -Force -ErrorAction SilentlyContinue
Remove-Item -Path $tempExtract -Recurse -Force -ErrorAction SilentlyContinue

if (-not (Test-Path $nodeExe)) {
  throw 'node.exe was not found after extraction.'
}

Write-Host "Portable Node.js $version ready at $nodeDir"
