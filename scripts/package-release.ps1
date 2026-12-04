param([string] $Version = '0.4.19')
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$source = Join-Path $workspace 'BYX_PowerPoint_Tools'
$stage = Join-Path $workspace ('qa\release-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$package = Join-Path $stage 'COREARC_PowerPoint_Tools'
New-Item -ItemType Directory -Path $package -Force | Out-Null
foreach ($name in @('src', 'checks', 'assets-v2', 'Install.ps1', 'LibraryPack.ps1', 'Install.cmd', 'Remove.cmd', 'Run-LiveChecks.ps1', 'Run-LockChecks.ps1', 'Run-BlockChecks.ps1', 'README.md')) {
    Copy-Item -LiteralPath (Join-Path $source $name) -Destination $package -Recurse
}
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $package 'Install.ps1') -VerifyOnly
if ($LASTEXITCODE -ne 0) { throw 'Staged package verification failed' }
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$zip = Join-Path $workspace ('COREARC_PowerPoint_Tools_v' + $Version + '.zip')
if (Test-Path -LiteralPath $zip) { Move-Item -LiteralPath $zip -Destination (Join-Path $stage 'previous.zip') }
$writing = [IO.Compression.ZipFile]::Open($zip, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($file in Get-ChildItem -LiteralPath $package -File -Force -Recurse) {
        $entryName = 'COREARC_PowerPoint_Tools/' + $file.FullName.Substring($package.Length + 1).Replace('\', '/')
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($writing, $file.FullName, $entryName, [IO.Compression.CompressionLevel]::Optimal)
    }
} finally { $writing.Dispose() }
$archive = [IO.Compression.ZipFile]::OpenRead($zip)
try {
    foreach ($required in @('Install.ps1', 'LibraryPack.ps1', 'src/FilterSession.cs', 'assets-v2/.manifest.json', 'assets-v2/.licenses/Google-Material-Symbols-LICENSE.txt')) {
        if (!$archive.GetEntry('COREARC_PowerPoint_Tools/' + $required)) { throw "Missing ZIP entry: $required" }
    }
    $expected = @(Get-ChildItem -LiteralPath $package -File -Force -Recurse).Count
    if (@($archive.Entries | Where-Object { $_.Name }).Count -ne $expected) { throw 'ZIP file count mismatch' }
} finally { $archive.Dispose() }
$unpacked = Join-Path $stage 'unpacked'
[IO.Compression.ZipFile]::ExtractToDirectory($zip, $unpacked)
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $unpacked 'COREARC_PowerPoint_Tools\Install.ps1') -VerifyOnly
if ($LASTEXITCODE -ne 0) { throw 'Extracted ZIP verification failed' }
Get-Item -LiteralPath $zip | Select-Object FullName,Length
Get-FileHash -LiteralPath $zip -Algorithm SHA256
