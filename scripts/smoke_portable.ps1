param(
  [int]$WaitSeconds = 5,
  [switch]$AllowSuccessfulEarlyExit
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$exePath = Join-Path $root "dist\ThesisFormatter\ThesisFormatter.exe"
$exeDir = Split-Path -Parent $exePath
$started = $null
$exitCode = 0

function Fail-Smoke {
  param([string]$Message)

  throw $Message
}

try {
  if (-not (Test-Path -LiteralPath $exePath -PathType Leaf)) {
    Fail-Smoke "Portable executable not found: $exePath"
  }

  Write-Host "Starting portable executable: $exePath"
  $started = Start-Process -FilePath $exePath -WorkingDirectory $exeDir -PassThru
  if ($null -eq $started -or $null -eq $started.Id) {
    Fail-Smoke "Start-Process did not return a process handle."
  }

  Write-Host "Started process ID $($started.Id). Waiting $WaitSeconds second(s)."
  Start-Sleep -Seconds $WaitSeconds

  $started.Refresh()
  if ($started.HasExited) {
    if ($AllowSuccessfulEarlyExit -and $started.ExitCode -eq 0) {
      Write-Host "Smoke passed: process $($started.Id) exited with code 0."
      Write-Host "Early success is accepted only because -AllowSuccessfulEarlyExit was provided for a documented non-interactive build."
    }
    elseif ($started.ExitCode -eq 0) {
      Fail-Smoke "Process $($started.Id) exited with code 0 before the wait finished. GUI smoke expects it to remain running; use -AllowSuccessfulEarlyExit only when that early exit is documented for the build."
    }
    else {
      Fail-Smoke "Process $($started.Id) exited early with code $($started.ExitCode)."
    }
  }
  else {
    Write-Host "Smoke passed: process $($started.Id) is still running after launch wait."
  }
}
catch {
  $exitCode = 1
  Write-Error "Smoke failed: $($_.Exception.Message)" -ErrorAction Continue
}
finally {
  if ($null -ne $started) {
    try {
      $started.Refresh()
      if (-not $started.HasExited) {
        Write-Host "Stopping only the process started by this script: PID $($started.Id)"
        Stop-Process -Id $started.Id -Force -ErrorAction Stop
        Wait-Process -Id $started.Id -Timeout 10 -ErrorAction SilentlyContinue
      }
    }
    catch {
      Write-Warning "Could not stop started process PID $($started.Id): $($_.Exception.Message)"
      if ($exitCode -eq 0) {
        $exitCode = 1
      }
    }
  }
}

exit $exitCode
