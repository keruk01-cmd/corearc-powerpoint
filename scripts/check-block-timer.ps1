param([switch]$CompileOnly)
$ErrorActionPreference='Stop'
if(!$CompileOnly -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)){throw 'Close PowerPoint before isolated timer QA.'}
$workspace=Split-Path $PSScriptRoot -Parent
$output=Join-Path $workspace ('qa\block-timer-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$sources=@(Get-ChildItem (Join-Path $workspace 'BYX_PowerPoint_Tools\src') -Filter '*.cs' | ForEach-Object FullName)
$dll=Join-Path $output 'Corearc.BlockTimerCheck.dll'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:library "/out:$dll" @refs @sources (Join-Path $workspace 'BYX_PowerPoint_Tools\checks\BlockTimerCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Compile failed'}
if($CompileOnly){Write-Output $dll;return}
$identity=[Reflection.AssemblyName]::GetAssemblyName($dll)
$guid='{B20772C6-329C-47BE-A0DE-85D45A32B5B2}'
$registration='Software\Classes\CLSID\'+$guid
$addinPath='Software\Microsoft\Office\PowerPoint\Addins\COREARC.BlockTimerCheck'
$registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,[Microsoft.Win32.RegistryView]::Registry64)
$app=$null
$ordinaryPath='Software\Microsoft\Office\PowerPoint\Addins\BYX.PowerPointTools'
$ordinary=$registry.OpenSubKey($ordinaryPath,$true)
$previous=if($ordinary){$ordinary.GetValue('LoadBehavior')}else{0}
try {
    if($ordinary){$ordinary.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord)}
    $key=$registry.CreateSubKey($registration+'\InprocServer32')
    $key.SetValue('','mscoree.dll');$key.SetValue('ThreadingModel','Both');$key.SetValue('Class','BlockTimerCheck');$key.SetValue('Assembly',$identity.FullName);$key.SetValue('RuntimeVersion','v4.0.30319');$key.SetValue('CodeBase',([Uri]$dll).AbsoluteUri);$key.Dispose()
    $key=$registry.CreateSubKey('Software\Classes\COREARC.BlockTimerCheck\CLSID');$key.SetValue('',$guid);$key.Dispose()
    $key=$registry.CreateSubKey($addinPath);$key.SetValue('FriendlyName','COREARC temporary block timer QA');$key.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord);$key.Dispose()
    $app=New-Object -ComObject PowerPoint.Application
    $app.COMAddIns.Update();$qa=$app.COMAddIns.Item('COREARC.BlockTimerCheck');$qa.Connect=$true
    $result=$qa.Object.Setup($output);Write-Output $result
    if(!$result.StartsWith('READY')){throw $result}
    for($attempt=0;$attempt -lt 120 -and !$qa.Object.IsForeground();$attempt++){Start-Sleep -Milliseconds 500}
    if(!$qa.Object.IsForeground()){throw 'Activate the QA PowerPoint window before running timer checks.'}
    Start-Sleep -Seconds 3
    foreach($scenario in @(0,1,2)) {
        $result=$qa.Object.Edit($scenario);Write-Output $result
        if(!$result.StartsWith('EDITED')){throw $result}
        for($attempt=0;$attempt -lt 12;$attempt++) {
            Start-Sleep -Milliseconds 800
            $result=$qa.Object.Verify();Write-Output $result
            if(!$result.StartsWith('WAIT')){break}
        }
        if(!$result.StartsWith('PASS')){throw ('Timer integration failed: '+$result)}
    }
} finally {
    if($app){try{$qa.Object.Cleanup();$qa.Connect=$false;if($app.Presentations.Count -eq 0){$app.Quit()}}catch{Write-Warning $_};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    if($ordinary){$ordinary.SetValue('LoadBehavior',$previous,[Microsoft.Win32.RegistryValueKind]::DWord);$ordinary.Dispose()}
    $registry.DeleteSubKeyTree($registration,$false);$registry.DeleteSubKeyTree('Software\Classes\COREARC.BlockTimerCheck',$false);$registry.DeleteSubKeyTree($addinPath,$false);$registry.Dispose()
}
Write-Output $output
