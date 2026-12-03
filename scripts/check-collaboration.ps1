param([string] $CheckName='CollaborationSafetyCheck',[switch] $CompileOnly)
$ErrorActionPreference='Stop'
$workspace=Split-Path $PSScriptRoot -Parent
if(!$CompileOnly -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)){throw 'Close PowerPoint first; user sessions will not be reused.'}
$output=Join-Path $workspace ('qa\collaboration-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $output -Force | Out-Null
$root=Join-Path $workspace 'BYX_PowerPoint_Tools'
$framework=Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$refs=@('Microsoft.CSharp.dll','System.Core.dll','System.Drawing.dll','System.Windows.Forms.dll','System.Xml.dll','System.Xml.Linq.dll','System.IO.Compression.dll') | ForEach-Object { '/reference:'+(Join-Path $framework $_) }
$sources=@(Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object FullName)
$exe=Join-Path $output ($CheckName+'.exe')
& (Join-Path $framework 'csc.exe') /nologo /debug /codepage:65001 /langversion:5 /target:exe "/out:$exe" @refs @sources (Join-Path $root ('checks\'+$CheckName+'.cs'))
if($LASTEXITCODE -ne 0){throw 'Collaboration check compile failed'}
if($CompileOnly){Write-Output ('Compiled only: '+$exe);return}
$registration='Software\Microsoft\Office\PowerPoint\Addins\BYX.PowerPointTools'
$previous=@{}
foreach($view in @([Microsoft.Win32.RegistryView]::Registry32,[Microsoft.Win32.RegistryView]::Registry64)) {
    $registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,$view)
    try {$key=$registry.OpenSubKey($registration);if($key){try{$previous[$view]=$key.GetValue('LoadBehavior')}finally{$key.Dispose()}}}finally{$registry.Dispose()}
}
try {
    # Do not unload a running native add-in. Start this isolated test without loading it.
    foreach($view in $previous.Keys) {
        $registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,$view)
        try {$key=$registry.OpenSubKey($registration,$true);if($key){try{$key.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord)}finally{$key.Dispose()}}}finally{$registry.Dispose()}
    }
    $ErrorActionPreference='Continue'
    if($CheckName -eq 'LiveCheck' -or $CheckName -eq 'BlockCheck' -or $CheckName -eq 'LockCheck') {
        & $exe $root $output 2>&1 | Tee-Object -FilePath (Join-Path $output 'result.txt')
    }else{& $exe $output 2>&1 | Tee-Object -FilePath (Join-Path $output 'result.txt')}
    $ErrorActionPreference='Stop'
    if($LASTEXITCODE -ne 0){throw 'Collaboration check failed; consult result.txt, including cleanup status'}
} finally {
    # COM may terminate before the in-process finally runs. Restore the original startup setting independently.
    foreach($view in $previous.Keys) {
        $registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,$view)
        try {$key=$registry.OpenSubKey($registration,$true);if($key){try{$key.SetValue('LoadBehavior',$previous[$view],[Microsoft.Win32.RegistryValueKind]::DWord)}finally{$key.Dispose()}}}finally{$registry.Dispose()}
    }
}
Write-Output $output
