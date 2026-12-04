$ErrorActionPreference='Stop'
$workspace=Split-Path $PSScriptRoot -Parent
$output=Join-Path $workspace ('qa\installed-workflow-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$exe=Join-Path $output 'InstalledWorkflowCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs (Join-Path $workspace 'BYX_PowerPoint_Tools\checks\InstalledWorkflowCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Installed workflow check compile failed'}
$binary=Join-Path $env:LOCALAPPDATA 'BYX\PowerPointTools\addin\BYX.PowerPointTools.dll'
& $exe $binary $output | Tee-Object -FilePath (Join-Path $output 'result.txt')
if($LASTEXITCODE -ne 0){throw 'Installed workflow check failed'}
$dragExe=Join-Path $output 'TabDragCheck.exe'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:exe "/out:$dragExe" @refs (Join-Path $PSScriptRoot 'TabDragCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Tab drag check compile failed'}
& $dragExe $binary | Tee-Object -FilePath (Join-Path $output 'tab-drag.txt')
if($LASTEXITCODE -ne 0){throw 'Tab drag check failed'}
Write-Output $output
