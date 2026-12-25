[CmdletBinding()]
param([switch]$Check)
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path -LiteralPath $csc)) { throw 'Requires the 64-bit .NET Framework C# compiler.' }
$refs = foreach ($name in 'office','Microsoft.Office.Interop.Word','Microsoft.Office.Interop.Excel','Microsoft.Office.Interop.PowerPoint') {
    $file = Get-ChildItem "$env:WINDIR\assembly\GAC_MSIL\$name\15.0.0.0__*\$name.dll" | Select-Object -First 1
    if (-not $file) { throw "Missing Office PIA: $name" }
    '/r:' + $file.FullName
}
$ext = Get-ChildItem "$env:WINDIR\assembly\GAC\Extensibility\*\Extensibility.dll" | Select-Object -First 1
if (-not $ext) { throw 'Missing Extensibility.dll' }
$refs += '/r:' + $ext.FullName
$flags = '/nologo','/utf8output','/optimize+','/warn:4','/warnaserror+','/codepage:65001','/platform:x64'
$null = New-Item -ItemType Directory -Force -Path build,package
$cargo = (Get-Command cargo.exe -ErrorAction SilentlyContinue).Source
if (-not $cargo) { throw 'Building the native viewer requires Rust and Cargo (Windows x64).' }
$targetDir = $env:CARGO_TARGET_DIR
if (-not $targetDir) { $targetDir = Join-Path ([IO.Path]::GetTempPath()) 'OfficePictureZoom-Build-v12' }
$cargoArgs = '--locked','--manifest-path','viewer\Cargo.toml','--target-dir',$targetDir
if ($Check) {
    & $cargo test @cargoArgs
    if ($LASTEXITCODE) { throw 'Native viewer tests failed' }
}
& $cargo build --release @cargoArgs
if ($LASTEXITCODE) { throw 'Viewer compilation failed' }
Copy-Item -LiteralPath (Join-Path $targetDir 'release\office-picture-zoom.exe') -Destination build\OfficePictureZoom.Viewer.v12.exe -Force
$hostFiles = 'src\Connect.cs','src\Preview.cs','src\Picture.cs','src\WordImages.cs','src\WordPackage.cs','src\LegacyWord.cs','src\Excel.cs','src\ExcelMemory.cs'
& $csc $flags /target:library /out:build\OfficePictureZoom.AddIn.v121.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll $refs $hostFiles
if ($LASTEXITCODE) { throw 'Add-in compilation failed' }
& $csc $flags /target:winexe /out:package\OfficePictureZoom.Setup.exe /resource:build\OfficePictureZoom.AddIn.v121.dll,OfficePictureZoom.AddIn.v121.dll /resource:build\OfficePictureZoom.Viewer.v12.exe,OfficePictureZoom.Viewer.v12.exe src\Setup.cs
if ($LASTEXITCODE) { throw 'Setup compilation failed' }
Get-Item build\*.dll, build\*.exe, package\OfficePictureZoom.Setup.exe | Select-Object Name,Length
if ($Check) {
    & $csc $flags /target:exe /out:build\WordChecks.exe /r:System.Xml.Linq.dll /r:System.IO.Compression.dll $refs $hostFiles tests\WordChecks.cs
    if ($LASTEXITCODE) { throw 'Tests compilation failed' }
    & .\build\WordChecks.exe
    if ($LASTEXITCODE) { throw "Word integration checks failed or skipped ($LASTEXITCODE)" }
}

