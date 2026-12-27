param(
    [string]$Version = '2.0.0',
    [switch]$Rebuild,
    [string]$DllOverride = ''
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dllPath = if (-not [string]::IsNullOrEmpty($DllOverride)) { $DllOverride } else { Join-Path $root 'dist\WordCraft.dll' }
$releaseDir = Join-Path $root 'release'

if ([string]::IsNullOrEmpty($DllOverride) -and ($Rebuild -or -not (Test-Path $dllPath))) {
    & (Join-Path $root 'build.ps1')
}

if (-not (Test-Path $releaseDir)) {
    New-Item -ItemType Directory -Path $releaseDir | Out-Null
}

$stageRoot = Join-Path $env:TEMP ("WordCraft-pkg-" + $Version)
$stageDir = Join-Path $stageRoot 'WordCraft'
$stageDist = Join-Path $stageDir 'dist'

if (Test-Path $stageRoot) {
    Remove-Item -Path $stageRoot -Recurse -Force
}
New-Item -ItemType Directory -Path $stageDist -Force | Out-Null

Copy-Item -Path $dllPath -Destination (Join-Path $stageDist 'WordCraft.dll') -Force
Copy-Item -Path (Join-Path $root 'install.ps1') -Destination $stageDir -Force
Copy-Item -Path (Join-Path $root 'uninstall.ps1') -Destination $stageDir -Force
Copy-Item -Path (Join-Path $root 'uninstall.bat') -Destination $stageDir -Force
Copy-Item -Path (Join-Path $root 'README.md') -Destination $stageDir -Force
$installGuidePath = Join-Path $root '安装说明.txt'
if (Test-Path $installGuidePath) {
    Copy-Item -Path $installGuidePath -Destination $stageDir -Force
}

# Standalone install.bat omits -Rebuild since end users only need the prebuilt DLL
$standaloneInstallBat = "@echo off`r`nchcp 65001 >nul`r`npowershell -NoProfile -ExecutionPolicy Bypass -File `"%~dp0install.ps1`"`r`npause`r`n"
[System.IO.File]::WriteAllText((Join-Path $stageDir 'install.bat'), $standaloneInstallBat, (New-Object System.Text.UTF8Encoding($false)))

$zipPath = Join-Path $releaseDir ("WordCraft-v" + $Version + "-win-x64.zip")
if (Test-Path $zipPath) {
    Remove-Item -Path $zipPath -Force
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageRoot, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)

Remove-Item -Path $stageRoot -Recurse -Force

$fileInfo = Get-Item $zipPath
$hash = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash

Write-Host "Package created: $zipPath"
Write-Host ("  Size:   {0} bytes ({1:0.0} KB)" -f $fileInfo.Length, ($fileInfo.Length / 1024.0))
Write-Host "  SHA256: $hash"
