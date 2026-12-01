function Install-LibraryPack {
    param([string] $Source, [string] $Destination)
    $sourceRoot = [IO.Path]::GetFullPath($Source).TrimEnd('\') + '\'
    $targetRoot = [IO.Path]::GetFullPath($Destination).TrimEnd('\') + '\'
    $manifest = Get-Content -LiteralPath (Join-Path $Source '.manifest.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    # Validate the complete payload before writing any library file.
    foreach ($entry in $manifest.files) {
        $file = [IO.Path]::GetFullPath((Join-Path $Source $entry.path))
        $target = [IO.Path]::GetFullPath((Join-Path $Destination $entry.path))
        if (!$file.StartsWith($sourceRoot, [StringComparison]::OrdinalIgnoreCase) -or
            !$target.StartsWith($targetRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Invalid asset path.' }
        if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $entry.sha256) { throw "Asset checksum mismatch: $($entry.path)" }
        $parent = $target
        while ($parent -and $parent.Length -ge $targetRoot.TrimEnd('\').Length) {
            if (Test-Path -LiteralPath $parent) {
                if ((Get-Item -Force -LiteralPath $parent).Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Library junction is not supported: $parent" }
            }
            $parent = [IO.Path]::GetDirectoryName($parent)
        }
    }
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    $retired = Join-Path $Source '.retire-v1.json'
    if (Test-Path -LiteralPath $retired) {
        $previous = Get-Content -LiteralPath $retired -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($entry in $previous.files) {
            $old = [IO.Path]::GetFullPath((Join-Path $Destination $entry.path))
            $archive = [IO.Path]::GetFullPath((Join-Path (Join-Path $Destination '.previous-defaults') $entry.path))
            if (!$old.StartsWith($targetRoot,[StringComparison]::OrdinalIgnoreCase) -or !$archive.StartsWith($targetRoot,[StringComparison]::OrdinalIgnoreCase)) { throw 'Invalid retired asset path.' }
            $safe = $true
            foreach ($candidate in @($old,$archive)) {
                $parent = $candidate
                while ($parent -and $parent.Length -ge $targetRoot.TrimEnd('\').Length) {
                    if ((Test-Path -LiteralPath $parent) -and ((Get-Item -Force -LiteralPath $parent).Attributes -band [IO.FileAttributes]::ReparsePoint)) { $safe = $false; break }
                    $parent = [IO.Path]::GetDirectoryName($parent)
                }
            }
            if ($safe -and (Test-Path -LiteralPath $old -PathType Leaf) -and !(Test-Path -LiteralPath $archive) -and (Get-FileHash -LiteralPath $old -Algorithm SHA256).Hash -eq $entry.sha256) {
                New-Item -ItemType Directory -Path ([IO.Path]::GetDirectoryName($archive)) -Force | Out-Null
                Move-Item -LiteralPath $old -Destination $archive
            }
        }
    }
    $receipt = Join-Path $Destination '.corearc-pack-installed.txt'
    $known = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if (Test-Path -LiteralPath $receipt) { foreach ($line in [IO.File]::ReadAllLines($receipt)) { [void]$known.Add($line) } }
    foreach ($entry in $manifest.files) {
        $target = Join-Path $Destination $entry.path
        if ($known.Contains($entry.path)) { continue }
        if (!(Test-Path -LiteralPath $target)) {
            New-Item -ItemType Directory -Path ([IO.Path]::GetDirectoryName($target)) -Force | Out-Null
            Copy-Item -LiteralPath (Join-Path $Source $entry.path) -Destination $target
        }
        # Record even a pre-existing user file, so repeat installs never replace it or restore a deleted asset.
        [IO.File]::AppendAllText($receipt, $entry.path + [Environment]::NewLine, [Text.Encoding]::UTF8)
        [void]$known.Add($entry.path)
    }
}
