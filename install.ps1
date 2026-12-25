param(
    [switch]$Rebuild
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dllPath = Join-Path $root 'dist\WordCraft.dll'

$buildScript = Join-Path $root 'build.ps1'
if (($Rebuild -and (Test-Path $buildScript)) -or -not (Test-Path $dllPath)) {
    if (-not (Test-Path $buildScript)) {
        throw "Missing $dllPath and build.ps1 is not present."
    }
    & $buildScript
}

$asm = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath)
$asmFullName = $asm.FullName
$asmVersion = $asm.Version.ToString()
$codeBaseUri = 'file:///' + ($dllPath -replace '\\', '/')

$connectGuid = '{9F4A1C22-7B58-4D13-8E61-4C2B9A0D3F11}'
$connectProgId = 'WordCraft.Connect'
$connectClass = 'WordCraft.Connect'

$hostGuid = '{6E2B8F14-3C91-4A72-9D4E-1F8B2C5A7E01}'
$hostProgId = 'WordCraft.TaskPaneHost'
$hostClass = 'WordCraft.TaskPaneHost'

function Register-ComClass {
    param(
        [string]$ProgId,
        [string]$Guid,
        [string]$ClassName,
        [bool]$IsActiveXControl
    )

    $progKey = "HKCU:\Software\Classes\$ProgId"
    New-Item -Path "$progKey\CLSID" -Force | Out-Null
    Set-ItemProperty -Path $progKey -Name '(Default)' -Value $ClassName
    Set-ItemProperty -Path "$progKey\CLSID" -Name '(Default)' -Value $Guid

    $clsidKey = "HKCU:\Software\Classes\CLSID\$Guid"
    $inprocKey = "$clsidKey\InprocServer32"
    $inprocVerKey = "$inprocKey\$asmVersion"
    $progIdSubKey = "$clsidKey\ProgId"

    New-Item -Path $inprocVerKey -Force | Out-Null
    New-Item -Path $progIdSubKey -Force | Out-Null

    Set-ItemProperty -Path $clsidKey -Name '(Default)' -Value $ClassName
    Set-ItemProperty -Path $progIdSubKey -Name '(Default)' -Value $ProgId

    Set-ItemProperty -Path $inprocKey -Name '(Default)' -Value 'mscoree.dll'
    Set-ItemProperty -Path $inprocKey -Name 'ThreadingModel' -Value 'Both'
    Set-ItemProperty -Path $inprocKey -Name 'Class' -Value $ClassName
    Set-ItemProperty -Path $inprocKey -Name 'Assembly' -Value $asmFullName
    Set-ItemProperty -Path $inprocKey -Name 'RuntimeVersion' -Value 'v4.0.30319'
    Set-ItemProperty -Path $inprocKey -Name 'CodeBase' -Value $codeBaseUri

    Set-ItemProperty -Path $inprocVerKey -Name 'Class' -Value $ClassName
    Set-ItemProperty -Path $inprocVerKey -Name 'Assembly' -Value $asmFullName
    Set-ItemProperty -Path $inprocVerKey -Name 'RuntimeVersion' -Value 'v4.0.30319'
    Set-ItemProperty -Path $inprocVerKey -Name 'CodeBase' -Value $codeBaseUri

    New-Item -Path "$clsidKey\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null

    if ($IsActiveXControl) {
        New-Item -Path "$clsidKey\Control" -Force | Out-Null
        New-Item -Path "$clsidKey\MiscStatus\1" -Force | Out-Null
        Set-ItemProperty -Path "$clsidKey\MiscStatus" -Name '(Default)' -Value '0'
        Set-ItemProperty -Path "$clsidKey\MiscStatus\1" -Name '(Default)' -Value '131473'
    }
}

Write-Host 'Registering COM classes in HKCU (no admin required)...'
Register-ComClass -ProgId $connectProgId -Guid $connectGuid -ClassName $connectClass -IsActiveXControl $false
Register-ComClass -ProgId $hostProgId -Guid $hostGuid -ClassName $hostClass -IsActiveXControl $true

$addinKey = "HKCU:\Software\Microsoft\Office\Word\Addins\$connectProgId"
New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty -Path $addinKey -Name 'FriendlyName' -Value '智排工作台 (WordCraft)'
Set-ItemProperty -Path $addinKey -Name 'Description' -Value '纯本地 Windows 原生 Word 排版工作台：选区诊断、可视化标尺、模板解析、图文文献快捷插入池与一键收尾。'
New-ItemProperty -Path $addinKey -Name 'LoadBehavior' -PropertyType DWord -Value 3 -Force | Out-Null

# Clear any stale Word resiliency DisabledItems blacklist entry for WordCraft
$diPath = 'HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems'
if (Test-Path $diPath) {
    $di = Get-ItemProperty $diPath
    foreach ($p in $di.PSObject.Properties) {
        if ($p.Name -match '^PS') { continue }
        try {
            $txt = [System.Text.Encoding]::Unicode.GetString($p.Value)
            if ($txt -match 'wordcraft') {
                Remove-ItemProperty -Path $diPath -Name $p.Name -Force
                Write-Host "Cleared Word DisabledItems entry: $($p.Name)"
            }
        } catch {}
    }
}

Write-Host 'WordCraft installed cleanly for current user (HKCU)!'
Write-Host "  DLL:      $dllPath"
Write-Host "  CodeBase: $codeBaseUri"
Write-Host 'Open or restart Microsoft Word to see the 「智排工作台」 tab and sidebar.'
