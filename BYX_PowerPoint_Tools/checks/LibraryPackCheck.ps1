param([string] $OutputDirectory)
$ErrorActionPreference = 'Stop'
if (!$OutputDirectory) { $OutputDirectory = Join-Path $PSScriptRoot ('..\qa\pack-' + (Get-Date -Format 'yyyyMMdd-HHmmss')) }
. (Join-Path $PSScriptRoot '..\LibraryPack.ps1')
$source = Join-Path $OutputDirectory 'source'
$target = Join-Path $OutputDirectory 'installed'
New-Item -ItemType Directory -Path $source -Force | Out-Null
[IO.File]::WriteAllText((Join-Path $source 'sample.txt'), 'default asset')
$manifest = @{ version = 1; files = @(@{ path = 'sample.txt'; sha256 = (Get-FileHash (Join-Path $source 'sample.txt')).Hash }) }
$manifest | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $source '.manifest.json')
Install-LibraryPack $source $target
$file = Join-Path $target 'sample.txt'
if ([IO.File]::ReadAllText($file) -ne 'default asset') { throw 'Initial pack install failed' }
[IO.File]::WriteAllText($file, 'user edit')
Install-LibraryPack $source $target
if ([IO.File]::ReadAllText($file) -ne 'user edit') { throw 'User edit overwritten' }
Move-Item -LiteralPath $file -Destination (Join-Path $target 'user-trash.txt')
Install-LibraryPack $source $target
if (Test-Path -LiteralPath $file) { throw 'Deleted default asset unexpectedly restored' }
$oldFile = Join-Path $target 'old-default.txt'
$editedFile = Join-Path $target 'old-edited.txt'
[IO.File]::WriteAllText($oldFile, 'old default')
[IO.File]::WriteAllText($editedFile, 'old default')
$oldHash = (Get-FileHash -LiteralPath $oldFile).Hash
@{ files=@(@{path='old-default.txt';sha256=$oldHash},@{path='old-edited.txt';sha256=$oldHash}) } | ConvertTo-Json -Depth 4 | Set-Content -Encoding UTF8 (Join-Path $source '.retire-v1.json')
[IO.File]::WriteAllText($editedFile, 'custom edit')
Install-LibraryPack $source $target
if ((Test-Path -LiteralPath $oldFile) -or !(Test-Path -LiteralPath (Join-Path $target '.previous-defaults\old-default.txt'))) { throw 'Unchanged default was not archived' }
if ([IO.File]::ReadAllText($editedFile) -ne 'custom edit') { throw 'Edited old default was changed' }
Install-LibraryPack $source $target
if ([IO.File]::ReadAllText((Join-Path $target '.previous-defaults\old-default.txt')) -ne 'old default') { throw 'Archive changed on repeat install' }
[IO.File]::WriteAllText((Join-Path $source 'sample.txt'), 'corrupt payload')
$failed = $false
try { Install-LibraryPack $source (Join-Path $OutputDirectory 'corrupt-target') } catch { $failed = $true }
if (!$failed -or (Test-Path (Join-Path $OutputDirectory 'corrupt-target\sample.txt'))) { throw 'Invalid payload was installed' }
Write-Output 'PASS: pack install, repeat install, user edits, deleted assets, safe old-default migration, corrupted payload rejection.'
