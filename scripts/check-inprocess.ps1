$ErrorActionPreference='Stop'
if(Get-Process POWERPNT -ErrorAction SilentlyContinue){throw 'Close PowerPoint before isolated QA.'}
$workspace=Split-Path $PSScriptRoot -Parent
$output=Join-Path $workspace ('qa\inprocess-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$sources=@(Get-ChildItem (Join-Path $workspace 'BYX_PowerPoint_Tools\src') -Filter '*.cs' | ForEach-Object FullName)
$dll=Join-Path $output 'Corearc.InProcessCheck.dll'
& (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /langversion:5 /target:library "/out:$dll" @refs @sources (Join-Path $workspace 'BYX_PowerPoint_Tools\checks\InProcessCheck.cs')
if($LASTEXITCODE -ne 0){throw 'Compile failed'}
$identity=[Reflection.AssemblyName]::GetAssemblyName($dll)
$guid='{08FF4B06-4F38-4C1D-8054-9B74E82C3982}'
$registration='Software\Classes\CLSID\'+$guid
$addinPath='Software\Microsoft\Office\PowerPoint\Addins\COREARC.InProcessCheck'
$registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,[Microsoft.Win32.RegistryView]::Registry64)
$app=$null
try {
    $key=$registry.CreateSubKey($registration+'\InprocServer32')
    $key.SetValue('','mscoree.dll');$key.SetValue('ThreadingModel','Both');$key.SetValue('Class','InProcessCheck');$key.SetValue('Assembly',$identity.FullName);$key.SetValue('RuntimeVersion','v4.0.30319');$key.SetValue('CodeBase',([Uri]$dll).AbsoluteUri);$key.Dispose()
    $key=$registry.CreateSubKey('Software\Classes\COREARC.InProcessCheck\CLSID');$key.SetValue('',$guid);$key.Dispose()
    $key=$registry.CreateSubKey($addinPath);$key.SetValue('FriendlyName','COREARC temporary QA');$key.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord);$key.Dispose()
    $app=New-Object -ComObject PowerPoint.Application
    $app.COMAddIns.Item('BYX.PowerPointTools').Connect=$false
    $app.COMAddIns.Update();$qa=$app.COMAddIns.Item('COREARC.InProcessCheck');$qa.Connect=$true
    $result=$qa.Object.Check($output);if($result -eq 'READY'){$result=$qa.Object.Verify()};Write-Output $result
    if(!$result.StartsWith('PASS')){throw 'In-process check failed'}
    $result=$qa.Object.Check((Join-Path $output 'group'));if($result -eq 'READY'){$result=$qa.Object.Verify()};Write-Output ('GROUP '+$result)
    if(!$result.StartsWith('PASS')){throw 'In-process group check failed'}
    $result=$qa.Object.Check((Join-Path $output 'selected'));if($result -eq 'READY'){$result=$qa.Object.VerifySelection()};Write-Output $result
    if(!$result.StartsWith('PASS')){throw 'In-process selected refresh check failed'}
    foreach($case in @('unmanaged','saved-unmanaged')) {
        $result=$qa.Object.Check((Join-Path $output $case));if($result -eq 'READY'){$result=$qa.Object.Verify()};Write-Output ($case+' '+$result)
        if(!$result.StartsWith('PASS')){throw 'In-process unmanaged identity check failed'}
    }
    $result=$qa.Object.VerifyGroupShortcuts();Write-Output $result
    if(!$result.StartsWith('PASS')){throw 'In-process group shortcut check failed'}
} finally {
    if($app){try{$app.COMAddIns.Item('COREARC.InProcessCheck').Connect=$false;if($app.Presentations.Count -eq 0){$app.Quit()}}catch{Write-Warning $_};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
    $registry.DeleteSubKeyTree($registration,$false);$registry.DeleteSubKeyTree('Software\Classes\COREARC.InProcessCheck',$false);$registry.DeleteSubKeyTree($addinPath,$false);$registry.Dispose()
}
