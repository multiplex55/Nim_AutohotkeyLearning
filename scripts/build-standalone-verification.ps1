[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$NimAhkPath,
    [Parameter(Mandatory = $true)][string]$WinImPath,
    [Parameter(Mandatory = $true)][string]$Destination
)

$ErrorActionPreference = 'Stop'

if ($env:OS -ne 'Windows_NT') {
    throw 'Build the standalone verification bundle on Windows.'
}

$repo = (Get-Item -LiteralPath (Join-Path $PSScriptRoot '..')).FullName
$sourceRoot = Join-Path $repo 'src'
$nimahk = Get-Item -LiteralPath $NimAhkPath
$winim = Get-Item -LiteralPath $WinImPath
if ($nimahk -isnot [IO.DirectoryInfo] -or
    -not (Test-Path -LiteralPath (Join-Path $nimahk.FullName 'nimahk/systeminfo.nim') -PathType Leaf) -or
    $nimahk.FullName -eq $sourceRoot -or
    $nimahk.FullName.StartsWith("$sourceRoot\", [StringComparison]::OrdinalIgnoreCase)) {
    throw 'NimAhkPath must identify an installed NimAHK package directory.'
}
if ($winim -isnot [IO.DirectoryInfo] -or
    -not (Test-Path -LiteralPath (Join-Path $winim.FullName 'winim/lean.nim') -PathType Leaf)) {
    throw 'WinImPath must identify an installed WinIM package directory.'
}

$destinationPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Destination)
if (Test-Path -LiteralPath $destinationPath) {
    throw "Destination already exists: $destinationPath"
}
$destinationParent = Get-Item -LiteralPath (Split-Path -LiteralPath $destinationPath)
if ($destinationParent -isnot [IO.DirectoryInfo]) {
    throw 'The destination parent must be an existing filesystem directory.'
}

$tempRoot = (Get-Item -LiteralPath ([IO.Path]::GetTempPath())).FullName.TrimEnd('\')
if ($tempRoot -eq $repo -or $tempRoot.StartsWith("$repo\", [StringComparison]::OrdinalIgnoreCase)) {
    throw 'The Windows temporary directory must be outside the NimAHK checkout.'
}
$stagePath = Join-Path $tempRoot "nimahk-standalone-$([Guid]::NewGuid().ToString('N'))"
$stage = New-Item -ItemType Directory -Path $stagePath
$nim = (Get-Command nim -CommandType Application).Source
$examples = @('systeminfo', 'processes', 'lifecycle', 'messages', 'images')

try {
    $bundle = New-Item -ItemType Directory -Path (Join-Path $stage.FullName 'bundle')
    $flags = @(
        '-d:release', '--cpu:amd64', '--cc:gcc', '--parallelBuild:2', '--ic:off',
        '--skipUserCfg:on', '--skipParentCfg:on', '--noNimblePath',
        "--path:$($nimahk.FullName)", "--path:$($winim.FullName)"
    )

    Push-Location -LiteralPath $stage.FullName
    try {
        foreach ($example in $examples) {
            $source = "$example.nim"
            Copy-Item -LiteralPath (Join-Path $repo "examples/$source") -Destination (Join-Path $stage.FullName $source)
            & $nim c @flags "--nimcache:cache/$example" "--out:bundle/$example.exe" $source
            $code = $LASTEXITCODE
            if ($code -ne 0) {
                throw "Nim failed to build $source (exit $code)."
            }
        }
    } finally {
        Pop-Location
    }

    $manifest = foreach ($example in $examples) {
        $leaf = "$example.exe"
        $hash = Get-FileHash -LiteralPath (Join-Path $bundle.FullName $leaf) -Algorithm SHA256
        "$($hash.Hash)  $leaf"
    }
    $manifest | Set-Content -LiteralPath (Join-Path $bundle.FullName 'SHA256SUMS.txt') -Encoding Ascii
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'verify-standalone.ps1') -Destination $bundle.FullName

    $published = New-Item -ItemType Directory -Path $destinationPath
    $files = @($examples | ForEach-Object { "$_.exe" })
    $files += @('verify-standalone.ps1', 'SHA256SUMS.txt')
    foreach ($leaf in $files) {
        Copy-Item -LiteralPath (Join-Path $bundle.FullName $leaf) -Destination $published.FullName
    }
} catch {
    Write-Warning "Build staging files retained at $($stage.FullName)"
    throw
}

$cleanup = Get-Item -LiteralPath $stagePath
if ($cleanup -isnot [IO.DirectoryInfo] -or $cleanup.FullName -ne $stage.FullName -or
    $cleanup.Parent.FullName.TrimEnd('\') -ne $tempRoot -or
    ($cleanup.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
    throw "Unexpected staging path. Inspect $stagePath before removing it."
}
Remove-Item -LiteralPath $cleanup.FullName -Recurse
Write-Output "Standalone verification bundle: $($published.FullName)"
