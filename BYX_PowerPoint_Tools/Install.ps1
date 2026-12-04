param([switch] $Remove, [switch] $VerifyOnly)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$installRoot = Join-Path $env:LOCALAPPDATA 'BYX\PowerPointTools'
$binaryRoot = Join-Path $installRoot 'addin'
$registered = @(
    @{ Class = 'Byx.PowerPointTools.AddIn'; Id = '{B975903E-A11B-427C-B155-0872888FC5B7}'; Prog = 'BYX.PowerPointTools'; Control = $false },
    @{ Class = 'Byx.PowerPointTools.ToolPane'; Id = '{689FA757-3C7C-4B52-BEE9-CE6FA6CD9359}'; Prog = 'BYX.PowerPointPane'; Control = $true }
)
$addinKey = 'Software\Microsoft\Office\PowerPoint\Addins\BYX.PowerPointTools'
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) { $views += [Microsoft.Win32.RegistryView]::Registry64 }

function Set-RegistryValues($Registry, [string] $Path, [hashtable] $Values) {
    $key = $Registry.CreateSubKey($Path)
    try {
        foreach ($name in $Values.Keys) { $key.SetValue($name, $Values[$name]) }
    }
    finally { $key.Dispose() }
}

function Remove-Registration {
    foreach ($view in $views) {
        $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            $registry.DeleteSubKeyTree($addinKey, $false)
            foreach ($entry in $registered) {
                $registry.DeleteSubKeyTree(('Software\Classes\CLSID\' + $entry.Id), $false)
                $registry.DeleteSubKeyTree(('Software\Classes\' + $entry.Prog), $false)
            }
        }
        finally { $registry.Dispose() }
    }
}

function Wait-PowerPointExit {
    param([int] $TimeoutSeconds = 10)
    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
    $reported = $false
    do {
        $running = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)
        if ($running.Count -eq 0) { return }
        if (!$reported) {
            Write-Host 'PowerPoint 종료를 기다리는 중입니다. 열려 있는 문서를 저장하고 PowerPoint를 종료해 주세요.'
            $reported = $true
        }
        if ([DateTime]::UtcNow -ge $deadline) { break }
        Start-Sleep -Milliseconds 500
    } while ($true)
    $details = foreach ($process in $running) {
        $window = if ($process.MainWindowHandle -eq 0) { '표시되는 주 창 없음(문서가 없다는 뜻은 아닙니다)' } else { $process.MainWindowTitle }
        $started = '확인 불가'
        try { $started = $process.StartTime.ToString('yyyy-MM-dd HH:mm:ss') } catch { }
        'PID {0} | 시작: {1} | 창: {2}' -f $process.Id, $started, $window
    }
    throw ("PowerPoint 프로세스가 남아 있어 설치/제거를 중단했습니다.`n" + ($details -join "`n") +
        "`n문서와 저장 대화상자를 확인한 뒤 PowerPoint를 종료하고 다시 실행해 주세요. 창이 없다면 작업 관리자에서 위 PID를 확인하세요. 미저장 작업이 없는지 확인하기 전에는 강제 종료하지 마세요.")
}

if (!$VerifyOnly) { Wait-PowerPointExit }

if ($Remove) {
    Remove-Registration
    if (Test-Path -LiteralPath $binaryRoot) { Remove-Item -LiteralPath $binaryRoot -Recurse -Force }
    Write-Host 'PowerPoint Tools removed. Your local symbol library is preserved.'
    exit 0
}

$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$compiler = Join-Path $framework 'csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw '.NET Framework 4.8 is required.' }

$temp = Join-Path ([IO.Path]::GetTempPath()) ('byx-ppt-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $build = Join-Path $temp 'BYX.PowerPointTools.dll'
    $references = @('Microsoft.CSharp.dll', 'System.Core.dll', 'System.Drawing.dll', 'System.Windows.Forms.dll',
        'System.Xml.dll', 'System.Xml.Linq.dll', 'System.IO.Compression.dll')
    foreach ($dll in $references) {
        if (!(Test-Path -LiteralPath (Join-Path $framework $dll))) { throw ('Missing .NET Framework assembly: ' + $dll) }
    }
    $referenceArgs = @($references | ForEach-Object { '/reference:' + (Join-Path $framework $_) })
    $sources = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' |
        Sort-Object Name | ForEach-Object { $_.FullName })
    & $compiler /nologo /codepage:65001 /langversion:5 /platform:anycpu /optimize+ /target:library "/out:$build" @referenceArgs @sources
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $build)) { throw 'The add-in could not be compiled.' }

    $verify = Join-Path $temp 'Verify.exe'
    $check = Join-Path $PSScriptRoot 'checks\PackageCheck.cs'
    $package = Join-Path $PSScriptRoot 'src\PresentationPackage.cs'
    & $compiler /nologo /codepage:65001 /langversion:5 /target:exe "/out:$verify" @referenceArgs $check $package (Join-Path $PSScriptRoot 'src\PicturePlacement.cs')
    if ($LASTEXITCODE -ne 0) { throw 'The verification program could not be compiled.' }
    & $verify (Join-Path $PSScriptRoot 'checks') $temp
    if ($LASTEXITCODE -ne 0) { throw 'The embedded-image and lock verification did not pass.' }
    . (Join-Path $PSScriptRoot 'LibraryPack.ps1')
    Install-LibraryPack (Join-Path $PSScriptRoot 'assets-v2') (Join-Path $temp 'library')
    $featureCheck = Join-Path $temp 'FeatureCheck.exe'
    & $compiler /nologo /codepage:65001 /langversion:5 /target:exe "/out:$featureCheck" @referenceArgs @sources (Join-Path $PSScriptRoot 'checks\FeatureCheck.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Feature verification could not be compiled.' }
    & $featureCheck $temp
    if ($LASTEXITCODE -ne 0) { throw 'Feature verification failed.' }
    if ($VerifyOnly) { exit 0 }

    $catalogBuilder = Join-Path $temp 'CatalogCheck.exe'
    & $compiler /nologo /codepage:65001 /langversion:5 /target:exe "/out:$catalogBuilder" @referenceArgs @sources (Join-Path $PSScriptRoot 'checks\CatalogCheck.cs')
    if ($LASTEXITCODE -ne 0) { throw 'Library catalog builder could not be compiled.' }

    # PowerPoint may have started while compilation and verification were running.
    Wait-PowerPointExit
    Install-LibraryPack (Join-Path $PSScriptRoot 'assets-v2') (Join-Path $installRoot 'library')
    & $catalogBuilder (Join-Path $installRoot 'library')
    if ($LASTEXITCODE -ne 0) { throw 'Library catalog preparation failed.' }
    New-Item -ItemType Directory -Path $binaryRoot -Force | Out-Null
    $installed = Join-Path $binaryRoot 'BYX.PowerPointTools.dll'
    Copy-Item -LiteralPath $build -Destination $installed -Force
    $identity = [Reflection.AssemblyName]::GetAssemblyName($installed)
    $uri = [System.Uri]::new($installed).AbsoluteUri
    foreach ($view in $views) {
        $registry = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            foreach ($entry in $registered) {
                $base = 'Software\Classes\CLSID\' + $entry.Id
                $prog = 'Software\Classes\' + $entry.Prog
                $assemblyValues = @{
                    Class = $entry.Class; Assembly = $identity.FullName; RuntimeVersion = 'v4.0.30319'; CodeBase = $uri
                }
                Set-RegistryValues $registry $base @{ '' = $entry.Class }
                Set-RegistryValues $registry ($base + '\ProgId') @{ '' = $entry.Prog }
                Set-RegistryValues $registry ($prog + '\CLSID') @{ '' = $entry.Id }
                Set-RegistryValues $registry ($base + '\InprocServer32\' + $identity.Version.ToString()) $assemblyValues
                $assemblyValues[''] = 'mscoree.dll'
                $assemblyValues['ThreadingModel'] = 'Both'
                Set-RegistryValues $registry ($base + '\InprocServer32') $assemblyValues
                Set-RegistryValues $registry ($base + '\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}') @{}
                if ($entry.Control) {
                    Set-RegistryValues $registry ($base + '\Control') @{}
                    Set-RegistryValues $registry ($base + '\MiscStatus\1') @{ '' = '131473' }
                    Set-RegistryValues $registry ($base + '\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}') @{}
                }
            }
            Set-RegistryValues $registry $addinKey @{
                FriendlyName = 'COREARC PowerPoint Tools'
                Description = 'Shape locks, embedded image references, and an editable symbol library.'
                LoadBehavior = [int]3
            }
        }
        finally { $registry.Dispose() }
    }
    Write-Host 'Installed. Start PowerPoint and open a presentation. Look for the PPT Tools ribbon tab.'
}
finally {
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
