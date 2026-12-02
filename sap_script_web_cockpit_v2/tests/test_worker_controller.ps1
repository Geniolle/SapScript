$ErrorActionPreference = "Stop"

$CockpitDir = Split-Path -Parent $PSScriptRoot
$Helpers = Join-Path $CockpitDir "worker\worker_controller_helpers.ps1"
. $Helpers

function Assert-Equal($Actual, $Expected, [string]$Name) {
    if ($Actual -ne $Expected) {
        throw "${Name}: esperado '$Expected', obtido '$Actual'."
    }
}

Assert-Equal (Get-ControllerDecision -Action "start" -CommandState "pending_controller" -WorkerRunning $false) "start" "start offline"
Assert-Equal (Get-ControllerDecision -Action "start" -CommandState "pending_controller" -WorkerRunning $true) "complete" "start online"
Assert-Equal (Get-ControllerDecision -Action "stop" -CommandState "pending_controller" -WorkerRunning $true) "wait-stop" "stop online"
Assert-Equal (Get-ControllerDecision -Action "stop" -CommandState "pending_controller" -WorkerRunning $false) "complete" "stop offline"
Assert-Equal (Get-ControllerDecision -Action "restart" -CommandState "pending_controller" -WorkerRunning $true) "wait-restart" "restart online"
Assert-Equal (Get-ControllerDecision -Action "restart" -CommandState "pending_controller" -WorkerRunning $false) "start-restart" "restart offline"
Assert-Equal (Get-ControllerDecision -Action "stop" -CommandState "idle" -WorkerRunning $true) "none" "sem comando"

$UnknownRejected = $false
try {
    Get-ControllerDecision -Action "shell" -CommandState "pending_controller" -WorkerRunning $true | Out-Null
}
catch {
    $UnknownRejected = $true
}
Assert-Equal $UnknownRejected $true "ação desconhecida"

$CurrentExe = (Get-Process -Id $PID).Path
$CurrentScript = Split-Path -Leaf $PSCommandPath
Assert-Equal (Test-ControlledWorkerProcess -ProcessId $PID -ExpectedExecutable $CurrentExe -ExpectedScript $CurrentScript) $true "PID compatível"
Assert-Equal (Test-ControlledWorkerProcess -ProcessId $PID -ExpectedExecutable "C:\inexistente\python.exe" -ExpectedScript "worker.py") $false "PID incompatível"

$SupervisorSource = Get-Content -Raw (Join-Path $CockpitDir "worker\start_worker_auto.ps1")
Assert-Equal ($SupervisorSource.Contains('worker_process.log')) $true "stdout separado do log do controlador"
Assert-Equal ($SupervisorSource.Contains('WorkerStdoutStream = [System.IO.File]::Open($LogPath')) $false "sem lock partilhado do log"

Write-Output "OK worker_controller_helpers: decisões e validação de PID aprovadas."
