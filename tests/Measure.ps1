[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
$root = Join-Path ([IO.Path]::GetTempPath()) ('OfficePictureZoom-Samples-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $root
$generator = Join-Path $root 'Samples.exe'
$images = foreach ($name in 'medium','large','huge') { Join-Path $root ($name + '.png') }
try {
    $csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    & $csc /nologo /platform:x64 /optimize+ "/out:$generator" (Join-Path $PSScriptRoot 'Samples.cs')
    if ($LASTEXITCODE) { throw 'Could not build the test data generator' }
    & $generator @images
    if ($LASTEXITCODE) { throw 'Could not create synthetic PNG files' }
    $manifest = Join-Path $project 'viewer\Cargo.toml'
    $target = $env:CARGO_TARGET_DIR
    if (-not $target) { $target = Join-Path ([IO.Path]::GetTempPath()) 'OfficePictureZoom-Build-v12' }
    # Keep the benchmark executable separate from the production build.
    $target = Join-Path $target 'measurement'
    & cargo.exe build --locked --manifest-path $manifest --target-dir $target --release --features bench
    if ($LASTEXITCODE) { throw 'Could not build the renderer benchmark' }
    foreach ($file in $images) {
        & (Join-Path $target 'release\office-picture-zoom.exe') $file
        if ($LASTEXITCODE) { throw 'Renderer benchmark failed' }
    }
} finally {
    foreach ($file in @($generator) + $images) {
        if (Test-Path -LiteralPath $file -PathType Leaf) { Remove-Item -LiteralPath $file }
    }
    if (-not (Get-ChildItem -LiteralPath $root -Force)) { Remove-Item -LiteralPath $root }
}
