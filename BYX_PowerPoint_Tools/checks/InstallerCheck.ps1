$ErrorActionPreference = 'Stop'
$tokens = $null
$parseErrors = $null
$script = [System.Management.Automation.Language.Parser]::ParseFile(
    (Join-Path $PSScriptRoot '..\Install.ps1'), [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Installer syntax error' }
$function = $script.Find({ param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Wait-PowerPointExit'
}, $true)
Invoke-Expression $function.Extent.Text
$script:polls = 0
$script:mode = 'empty'
function Get-Process {
    param($Name, $ErrorAction)
    $script:polls++
    if ($script:mode -eq 'running' -or ($script:mode -eq 'delayed' -and $script:polls -eq 1)) {
        [pscustomobject]@{ Id = 1234; MainWindowHandle = 0; MainWindowTitle = ''; StartTime = [datetime]'2026-12-01' }
    }
}
function Start-Sleep { param($Milliseconds) }
Wait-PowerPointExit -TimeoutSeconds 0
if ($script:polls -ne 1) { throw 'No-process check failed' }
$script:mode = 'delayed'
$script:polls = 0
Wait-PowerPointExit
if ($script:polls -ne 2) { throw 'Delayed-exit check failed' }
$script:mode = 'running'
$blocked = $false
try { Wait-PowerPointExit -TimeoutSeconds 0 }
catch {
    if ($_.Exception.Message -notmatch 'PID 1234' -or $_.Exception.Message -notmatch '2026-12-01') { throw }
    $blocked = $true
}
if (!$blocked) { throw 'Running-process check failed' }
Write-Output 'PASS: no process, delayed exit, blocked process with diagnostics.'
