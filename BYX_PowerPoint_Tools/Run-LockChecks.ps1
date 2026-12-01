param([string] $OutputDirectory)
$ErrorActionPreference = 'Stop'
if (!$OutputDirectory) { $OutputDirectory = Join-Path $PSScriptRoot ('qa\lock-' + (Get-Date -Format 'yyyyMMdd-HHmmss')) }
$OutputDirectory = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs = @('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:' + (Join-Path $framework $_) }
$sources = @(Get-ChildItem (Join-Path $PSScriptRoot 'src') -Filter '*.cs' | ForEach-Object FullName)
$exe = Join-Path $OutputDirectory 'LockCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $PSScriptRoot 'checks\LockCheck.cs')
if ($LASTEXITCODE -ne 0) { throw 'Compile failed' }
& $exe $PSScriptRoot $OutputDirectory
if ($LASTEXITCODE -ne 0) { throw 'Lock regression checks failed' }
Write-Output "QA output: $OutputDirectory"
