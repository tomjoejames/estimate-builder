# Estimate Builder - obtains a Node.js runtime for the app to use.
#
# Shared by Setup.bat and "Build EXE.bat". Called as:
#
#   powershell -ExecutionPolicy Bypass -File _get-node.ps1 -Target "C:\path\runtime\node"
#
# Prints "NODEPATH=<full path to node.exe>" on stdout, or exits non-zero.
# Progress goes to the host via Write-Host, so a caller capturing stdout gets
# only the path and never mistakes a message that mentions node.exe for it.
#
# A portable copy is placed inside the app folder rather than installed into
# Windows: it needs no administrator rights, changes nothing on the machine, and
# is removed simply by deleting the folder.

param(
    [Parameter(Mandatory = $true)][string]$Target,
    [switch]$ForceDownload
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'   # the progress bar makes downloads much slower

# Node 18 is the oldest release the app is written against.
$MinimumMajor = 18
# Used only if nodejs.org can't be asked which release is current.
$FallbackVersion = 'v24.19.0'

function Write-Step($text) { Write-Host "  $text" }

function Test-NodeExe([string]$path) {
    if (-not $path) { return $false }
    if (-not (Test-Path -LiteralPath $path)) { return $false }
    try {
        $v = & $path --version 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $v) { return $false }
        $major = [int]($v.TrimStart('v').Split('.')[0])
        return $major -ge $MinimumMajor
    } catch { return $false }
}

# --- 1. a runtime already placed next to the app ---------------------------

$local = Join-Path $Target 'node.exe'
if (-not $ForceDownload -and (Test-NodeExe $local)) {
    Write-Step "Using the copy of Node.js already in this folder."
    Write-Output "NODEPATH=$local"
    exit 0
}

# --- 2. a Node already installed on this PC --------------------------------

if (-not $ForceDownload) {
    $candidates = @()
    $onPath = Get-Command node.exe -ErrorAction SilentlyContinue
    if ($onPath) { $candidates += $onPath.Source }
    $candidates += @(
        (Join-Path $env:ProgramFiles 'nodejs\node.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'nodejs\node.exe'),
        (Join-Path $env:LOCALAPPDATA 'Programs\nodejs\node.exe'),
        (Join-Path $env:APPDATA 'npm\node.exe')
    )
    foreach ($c in $candidates) {
        if (Test-NodeExe $c) {
            Write-Step "Found Node.js already installed: $c"
            Write-Output "NODEPATH=$c"
            exit 0
        }
    }
    Write-Step "No suitable Node.js found on this PC - fetching a private copy."
}

# --- 3. download a portable copy -------------------------------------------

$arch = if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') { 'arm64' } else { 'x64' }

$version = $FallbackVersion
try {
    $index = Invoke-RestMethod -Uri 'https://nodejs.org/dist/index.json' -TimeoutSec 25
    $lts = $index | Where-Object { $_.lts -and $_.files -contains "win-$arch-zip" } | Select-Object -First 1
    if ($lts) { $version = $lts.version }
} catch {
    Write-Step "Could not ask nodejs.org which release is current; using $FallbackVersion."
}

$name = "node-$version-win-$arch"
$zipUrl = "https://nodejs.org/dist/$version/$name.zip"
$sumUrl = "https://nodejs.org/dist/$version/SHASUMS256.txt"

$work = Join-Path ([System.IO.Path]::GetTempPath()) ("estimate-node-" + [System.Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work -Force | Out-Null
$zipPath = Join-Path $work "$name.zip"

try {
    Write-Step "Downloading Node.js $version for Windows $arch (about 37 MB)..."
    Invoke-WebRequest -Uri $zipUrl -OutFile $zipPath -TimeoutSec 600

    # Check the download against the published checksum before running any of it.
    Write-Step "Checking the download..."
    $expected = $null
    $zipName = "$name.zip"
    try {
        $sums = (Invoke-WebRequest -Uri $sumUrl -TimeoutSec 60).Content -split "`n"
        foreach ($line in $sums) {
            $parts = $line.Trim() -split '\s+'
            if ($parts.Count -ge 2 -and $parts[1].TrimStart('*') -eq $zipName) {
                $expected = $parts[0].ToLower()
                break
            }
        }
    } catch {
        Write-Step "  (could not fetch the checksum list)"
    }
    if ($expected) {
        $actual = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLower()
        if ($actual -ne $expected) {
            throw "The downloaded file does not match the checksum published by nodejs.org. Nothing has been installed."
        }
        Write-Step "  checksum matches."
    } else {
        Write-Step "  no checksum available to compare against - continuing."
    }

    Write-Step "Unpacking..."
    $extract = Join-Path $work 'x'
    Expand-Archive -Path $zipPath -DestinationPath $extract -Force
    $inner = Join-Path $extract $name
    if (-not (Test-Path -LiteralPath $inner)) {
        $inner = (Get-ChildItem -Path $extract -Directory | Select-Object -First 1).FullName
    }

    if (Test-Path -LiteralPath $Target) { Remove-Item -LiteralPath $Target -Recurse -Force }
    New-Item -ItemType Directory -Path (Split-Path -Parent $Target) -Force | Out-Null
    Move-Item -LiteralPath $inner -Destination $Target

    if (-not (Test-NodeExe $local)) { throw "The downloaded Node.js did not run correctly." }
    Write-Step "Node.js is ready."
    Write-Output "NODEPATH=$local"
    exit 0
} catch {
    Write-Host ""
    Write-Host "  Could not set up Node.js automatically."
    Write-Host "  $($_.Exception.Message)"
    Write-Host ""
    Write-Host "  You can install it by hand instead: go to https://nodejs.org/,"
    Write-Host "  download the LTS version for Windows, install it, then run this again."
    exit 1
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
}
