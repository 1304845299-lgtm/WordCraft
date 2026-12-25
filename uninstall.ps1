$ErrorActionPreference = 'Stop'

$keys = @(
    'HKCU:\Software\Microsoft\Office\Word\Addins\WordCraft.Connect',
    'HKCU:\Software\Classes\WordCraft.Connect',
    'HKCU:\Software\Classes\WordCraft.TaskPaneHost',
    'HKCU:\Software\Classes\CLSID\{9F4A1C22-7B58-4D13-8E61-4C2B9A0D3F11}',
    'HKCU:\Software\Classes\CLSID\{6E2B8F14-3C91-4A72-9D4E-1F8B2C5A7E01}'
)

foreach ($k in $keys) {
    if (Test-Path $k) {
        Remove-Item -Path $k -Recurse -Force
        Write-Host "Removed: $k"
    }
}

Write-Host 'WordCraft uninstalled cleanly from HKCU.'
