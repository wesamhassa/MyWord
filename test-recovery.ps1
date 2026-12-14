param([string]$Exe = (Join-Path $PSScriptRoot 'MyWord.exe'))
$ErrorActionPreference = 'Stop'
$exePath = (Resolve-Path -LiteralPath $Exe).Path
$probeDir = Join-Path ([IO.Path]::GetTempPath()) ("MyWord-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -Path $probeDir -ItemType Directory | Out-Null
$writer = $null
$reader = $null
try {
    $writer = Start-Process -FilePath $exePath -ArgumentList ('--test-recovery-write "{0}"' -f $probeDir) -WindowStyle Hidden -PassThru
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while (-not (Test-Path -LiteralPath (Join-Path $probeDir 'ready'))) {
        if ($writer.HasExited -or $clock.Elapsed.TotalSeconds -gt 20) {
            throw 'The writer did not complete a recovery snapshot.'
        }
        Start-Sleep -Milliseconds 100
    }
    Stop-Process -Id $writer.Id -Force
    if (-not $writer.WaitForExit(10000)) { throw 'The writer did not exit.' }
    $reader = Start-Process -FilePath $exePath -ArgumentList ('--test-recovery-read "{0}"' -f $probeDir) -WindowStyle Hidden -PassThru
    if (-not $reader.WaitForExit(20000) -or $reader.ExitCode -ne 0) {
        throw 'A new process could not recover the saved draft.'
    }
    Write-Host 'PASS: a new process recovered the saved draft after forced termination.'
} catch {
    $log = Join-Path $probeDir 'error.txt'
    if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
    throw
} finally {
    foreach ($proc in @($writer, $reader)) {
        if ($null -ne $proc -and -not $proc.HasExited) {
            Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
        }
    }
}
