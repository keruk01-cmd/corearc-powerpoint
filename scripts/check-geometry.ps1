param([string] $OutputDirectory, [string] $SourceDirectory)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$source = Join-Path $workspace 'BYX_PowerPoint_Tools'
if (!$OutputDirectory) { $OutputDirectory = Join-Path $workspace ('qa\geometry-' + (Get-Date -Format 'yyyyMMdd-HHmmss')) }
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs = @('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:' + (Join-Path $framework $_) }
if (!$SourceDirectory) { $SourceDirectory = Join-Path $source 'src' }
$sources = @(Get-ChildItem $SourceDirectory -Filter '*.cs' | ForEach-Object FullName)
$exe = Join-Path $OutputDirectory 'GeometryCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $source 'checks\GeometryCheck.cs')
if ($LASTEXITCODE -ne 0) { throw 'Compile failed' }
& $exe $OutputDirectory
if ($LASTEXITCODE -ne 0) { throw 'Geometry checks failed' }
