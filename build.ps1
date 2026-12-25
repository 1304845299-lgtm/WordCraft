$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dist = Join-Path $root 'dist'
$srcDir = Join-Path $root 'src'
$fx = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
$csc = Join-Path $fx 'csc.exe'

if (-not (Test-Path $dist)) {
    New-Item -ItemType Directory -Path $dist | Out-Null
}

$dllOut = Join-Path $dist 'WordCraft.dll'
$testOut = Join-Path $dist 'WordCraft.Tests.exe'

$sources = Get-ChildItem -Path $srcDir -Filter '*.cs' | Sort-Object Name | ForEach-Object { $_.FullName }

$refs = @(
    "$fx\Microsoft.CSharp.dll",
    "$fx\System.dll",
    "$fx\System.Core.dll",
    "$fx\System.Drawing.dll",
    "$fx\System.Windows.Forms.dll",
    "$fx\System.Xml.dll",
    "$fx\System.Xml.Linq.dll",
    "$fx\System.IO.Compression.dll",
    "$fx\System.IO.Compression.FileSystem.dll",
    "$fx\System.Net.Http.dll",
    "$fx\System.Web.Extensions.dll",
    "$fx\System.Xaml.dll",
    "$fx\WPF\PresentationCore.dll",
    "$fx\WPF\PresentationFramework.dll",
    "$fx\WPF\WindowsBase.dll",
    "$fx\WPF\WindowsFormsIntegration.dll",
    'C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL',
    'C:\Windows\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll'
)

$refArgs = $refs | ForEach-Object { "/r:$_" }

Write-Host '[1/3] Compiling WordCraft.dll (x64, .NET Framework 4.x)...'
& $csc /nologo /target:library /platform:x64 /optimize+ /utf8output "/out:$dllOut" $refArgs $sources
if ($LASTEXITCODE -ne 0) {
    throw "csc failed compiling WordCraft.dll (exit $LASTEXITCODE)"
}

Write-Host '[2/3] Compiling unit tests...'
$testSrc = Join-Path $root 'tests\Tests.cs'
& $csc /nologo /target:exe /platform:x64 /utf8output "/out:$testOut" "/r:$dllOut" $refArgs $testSrc
if ($LASTEXITCODE -ne 0) {
    throw "csc failed compiling WordCraft.Tests.exe (exit $LASTEXITCODE)"
}

Write-Host '[3/3] Running unit tests...'
& $testOut
if ($LASTEXITCODE -ne 0) {
    throw "Unit tests failed (exit $LASTEXITCODE)"
}

Write-Host "Build OK: $dllOut"
