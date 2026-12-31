# Verify the packaged standalone examples from Windows PowerShell 5.1 or later.
$ErrorActionPreference = 'Stop'

$nativeArchitecture = $env:PROCESSOR_ARCHITEW6432
if ([string]::IsNullOrEmpty($nativeArchitecture)) {
    $nativeArchitecture = $env:PROCESSOR_ARCHITECTURE
}
if ([Environment]::OSVersion.Platform -ne 'Win32NT' -or
    -not [Environment]::Is64BitOperatingSystem -or $nativeArchitecture -ne 'AMD64') {
    throw 'The standalone checks require Windows x64.'
}

$checks = @(
    @{
        File = 'systeminfo.exe'
        Arguments = ''
        Markers = @('Process architecture: architectureX64', 'Native architecture: architectureX64')
    }
    @{ File = 'processes.exe'; Arguments = '--self-test'; Markers = 'Verified process snapshots' }
    @{ File = 'lifecycle.exe'; Arguments = '--self-test'; Markers = 'Verified named instance exclusion' }
    @{ File = 'messages.exe'; Arguments = '--verify'; Markers = 'Verified scalar replies' }
    @{ File = 'images.exe'; Arguments = ''; Markers = 'Synthetic match at' }
)

$expectedFiles = @($checks | ForEach-Object { $_.File })
$manifest = Join-Path $PSScriptRoot 'SHA256SUMS.txt'
$hashes = @{}
foreach ($line in (Get-Content -LiteralPath $manifest)) {
    if ($line -cnotmatch '^([0-9A-Fa-f]{64})  ([A-Za-z0-9.-]+\.exe)$') {
        throw 'Invalid line in SHA256SUMS.txt.'
    }
    $hash = $Matches[1]
    $file = $Matches[2]
    if ($expectedFiles -cnotcontains $file -or $hashes.ContainsKey($file)) {
        throw "Unexpected or duplicate executable in SHA256SUMS.txt ($file)."
    }
    $hashes[$file] = $hash
}
foreach ($file in $expectedFiles) {
    if (-not $hashes.ContainsKey($file)) {
        throw "Missing manifest entry for $file."
    }
    $actual = Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $PSScriptRoot $file)
    if ($actual.Hash -ne $hashes[$file]) {
        throw "SHA-256 mismatch for $file."
    }
}

$windows = [Environment]::GetFolderPath([Environment+SpecialFolder]::Windows)
foreach ($check in $checks) {
    $start = New-Object System.Diagnostics.ProcessStartInfo
    $start.FileName = Join-Path $PSScriptRoot $check.File
    $start.Arguments = $check.Arguments
    $start.WorkingDirectory = $PSScriptRoot
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $start.EnvironmentVariables['PATH'] = "$(Join-Path $windows 'System32');$windows"

    $timer = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($start)
    try {
        $stdout = $process.StandardOutput.ReadToEndAsync()
        $stderr = $process.StandardError.ReadToEndAsync()
        if (-not $process.WaitForExit(20000)) {
            throw "$($check.File) exceeded its 20-second deadline."
        }
        if (-not $stdout.Wait(2000) -or -not $stderr.Wait(2000)) {
            throw "Timed out collecting output from $($check.File)."
        }
        if ($process.ExitCode -ne 0) {
            throw "$($check.File) exited $($process.ExitCode). $($stderr.Result.Trim())"
        }
        foreach ($marker in $check.Markers) {
            if (-not $stdout.Result.Contains($marker)) {
                throw "$($check.File) did not emit the expected result ($marker)."
            }
        }
        Write-Output ("PASS {0} ({1} ms)" -f $check.File, $timer.ElapsedMilliseconds)
    } finally {
        try {
            if (-not $process.HasExited) {
                $process.Kill()
                if (-not $process.WaitForExit(2000)) {
                    throw "Could not confirm cleanup of $($check.File)."
                }
            }
        } finally {
            $process.Dispose()
        }
    }
}
Write-Output 'Verified standalone execution with a Windows-only child PATH.'
