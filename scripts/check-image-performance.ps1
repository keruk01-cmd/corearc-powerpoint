$ErrorActionPreference='Stop'
$workspace=Split-Path $PSScriptRoot -Parent
$output=Join-Path $workspace ('qa\image-performance-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll') | ForEach-Object {'/reference:'+(Join-Path $framework $_)}
$exe=Join-Path $output 'ImagePerformanceCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs (Join-Path $PSScriptRoot 'ImagePerformanceCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Compile failed'}
& $exe (Join-Path $env:LOCALAPPDATA 'BYX\PowerPointTools\addin\BYX.PowerPointTools.dll') $output | Tee-Object -FilePath (Join-Path $output 'result.txt')
if($LASTEXITCODE -ne 0){throw 'Performance check failed'}
Write-Output $output
