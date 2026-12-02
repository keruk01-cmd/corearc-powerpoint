param([string] $OutputDirectory)
$ErrorActionPreference='Stop'
$root=Join-Path (Split-Path $PSScriptRoot -Parent) 'BYX_PowerPoint_Tools'
if(!$OutputDirectory){$OutputDirectory=Join-Path $root ('qa\replacement-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))}
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$sources=@(Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object FullName)
$exe=Join-Path $OutputDirectory 'ReplacementComparison.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $root 'checks\ReplacementComparison.cs')
if($LASTEXITCODE -ne 0){throw 'Compile failed'}
& $exe $OutputDirectory
if($LASTEXITCODE -ne 0){throw 'Comparison failed'}
Write-Output $OutputDirectory
