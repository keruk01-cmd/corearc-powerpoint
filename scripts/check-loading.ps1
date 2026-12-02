$ErrorActionPreference='Stop'
$workspace=Split-Path $PSScriptRoot -Parent
$root=Join-Path $workspace 'BYX_PowerPoint_Tools'
$output=Join-Path $workspace ('qa\loading-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Force $output | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object {'/reference:'+(Join-Path $framework $_)}
$sources=@(Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object FullName)
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$output\LoadingCheck.exe" @refs @sources (Join-Path $root 'checks\LoadingCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Compile failed'}
& "$output\LoadingCheck.exe" $root $output | Tee-Object -FilePath (Join-Path $output 'result.txt')
if($LASTEXITCODE -ne 0){throw 'Loading check failed'}
Write-Output $output
