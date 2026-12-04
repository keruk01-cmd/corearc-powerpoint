param([string] $ExpectedVersion = '0.4.16.0')
$ErrorActionPreference='Stop'
if(Get-Process POWERPNT -ErrorAction SilentlyContinue){throw 'PowerPoint is already running; leave user documents untouched.'}
$binary=Join-Path $env:LOCALAPPDATA 'BYX\PowerPointTools\addin\BYX.PowerPointTools.dll'
$identity=[Reflection.AssemblyName]::GetAssemblyName($binary)
if($identity.Version.ToString() -ne $ExpectedVersion){throw 'Installed assembly version mismatch'}
$app=$null;$document=$null
try {
    $app=New-Object -ComObject PowerPoint.Application
    $document=$app.Presentations.Add(-1)
    [void]$document.Slides.Add(1,12)
    Start-Sleep -Milliseconds 800
    $addin=$app.COMAddIns.Item('BYX.PowerPointTools')
    if(!$addin.Connect){throw 'Installed add-in did not load automatically'}
    Write-Output ('PASS installed assembly '+$identity.Version+'; PowerPoint COM add-in automatically connected')
    Get-Item -LiteralPath $binary | Select-Object FullName,Length,LastWriteTime
} finally {
    if($document){$document.Saved=-1;$document.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($document)}
    if($app){if($app.Presentations.Count -eq 0){$app.Quit()};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
}
