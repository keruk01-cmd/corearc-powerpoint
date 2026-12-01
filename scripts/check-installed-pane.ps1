$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$source = Join-Path $workspace 'BYX_PowerPoint_Tools'
$output = Join-Path $workspace ('qa\installed-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs = @('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:' + (Join-Path $framework $_) }
$sources = @(Get-ChildItem (Join-Path $source 'src') -Filter '*.cs' | ForEach-Object FullName)
$exe = Join-Path $output 'NativePaneCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $PSScriptRoot 'NativePaneCheck.cs')
if ($LASTEXITCODE -ne 0) { throw 'Compile failed' }
& $exe $source $output
if ($LASTEXITCODE -ne 0) { throw 'Installed panel check failed' }
