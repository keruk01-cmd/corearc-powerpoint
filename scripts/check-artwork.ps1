$ErrorActionPreference='Stop'
$root=Join-Path (Split-Path $PSScriptRoot -Parent) 'BYX_PowerPoint_Tools'
$output=Join-Path $root ('qa\artwork-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$sources=@(Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object FullName)
$exe=Join-Path $output 'ArtworkCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $root 'checks\ArtworkCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Artwork check compile failed'}
& $exe $root $output
if($LASTEXITCODE -ne 0){throw 'Artwork checks failed'}
Write-Output $output
