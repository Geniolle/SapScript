$ErrorActionPreference = "Stop"

$WorkerDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$CockpitDir = Split-Path -Parent $WorkerDir
$ProjectDir = Split-Path -Parent $CockpitDir
$LogPath = Join-Path $WorkerDir "worker_auto.log"
$WorkerOutputLogPath = Join-Path $WorkerDir "worker_process.log"
$ErrorLogPath = Join-Path $WorkerDir "worker_auto_error.log"
$EnvFile = Join-Path $ProjectDir ".env"
. (Join-Path $WorkerDir "worker_controller_helpers.ps1")

$PythonCandidates = @(
    (Join-Path $WorkerDir ".venv\Scripts\python.exe"),
    (Join-Path $CockpitDir ".venv\Scripts\python.exe"),
    (Join-Path $ProjectDir ".venv\Scripts\python.exe")
)
$PythonExe = $PythonCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if (-not $PythonExe) { throw "Python do ambiente virtual não encontrado." }

$TokenFromEnv = ""
if (Test-Path -LiteralPath $EnvFile) {
    Get-Content -LiteralPath $EnvFile | ForEach-Object {
        if ($_ -match '^\s*WORKER_TOKEN\s*=\s*(.+)$') {
            $TokenFromEnv = $matches[1].Trim('"').Trim("'")
        }
    }
}
if (-not $TokenFromEnv -or $TokenFromEnv -eq "change-me") {
    throw "WORKER_TOKEN não definido no .env."
}

$ApiBaseUrl = "http://140.238.123.30"
$ControllerName = "$env:COMPUTERNAME-controller"
$WorkerScript = "worker.py"
$Headers = @{ "X-Worker-Token" = $TokenFromEnv }
$PollSeconds = 2
$ForceStopAfterSeconds = 30
$WorkerProcess = $null
$WorkerStdoutStream = $null
$WorkerStderrStream = $null
$WorkerStdoutTask = $null
$WorkerStderrTask = $null
$ActiveCommand = $null
$CommandWaitStarted = $null
$RestartStarted = $false

function Write-ControllerLog([string]$Message) {
    "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [controller] $Message" |
        Out-File -LiteralPath $LogPath -Append -Encoding UTF8
}

function Close-WorkerStreams {
    foreach ($Task in @($script:WorkerStdoutTask, $script:WorkerStderrTask)) {
        if ($Task) { try { $Task.Wait(1000) | Out-Null } catch {} }
    }
    foreach ($Stream in @($script:WorkerStdoutStream, $script:WorkerStderrStream)) {
        if ($Stream) { try { $Stream.Dispose() } catch {} }
    }
    $script:WorkerStdoutTask = $null
    $script:WorkerStderrTask = $null
    $script:WorkerStdoutStream = $null
    $script:WorkerStderrStream = $null
}

function Test-WorkerRunning {
    if (-not $script:WorkerProcess) { return $false }
    try {
        $script:WorkerProcess.Refresh()
        if ($script:WorkerProcess.HasExited) {
            Close-WorkerStreams
            $script:WorkerProcess = $null
            return $false
        }
        return Test-ControlledWorkerProcess -ProcessId $script:WorkerProcess.Id -ExpectedExecutable $PythonExe -ExpectedScript $WorkerScript
    }
    catch {
        Close-WorkerStreams
        $script:WorkerProcess = $null
        return $false
    }
}

function Find-ExistingWorker {
    $Existing = Get-CimInstance Win32_Process -ErrorAction SilentlyContinue |
        Where-Object {
            $_.ExecutablePath -and
            [string]::Equals($_.ExecutablePath, $PythonExe, [StringComparison]::OrdinalIgnoreCase) -and
            $_.CommandLine -match '(^|[\\/\s"])worker\.py([\s"]|$)'
        } |
        Select-Object -First 1
    if ($Existing) {
        $script:WorkerProcess = Get-Process -Id $Existing.ProcessId -ErrorAction SilentlyContinue
        Write-ControllerLog "Worker existente adotado com PID $($Existing.ProcessId)."
    }
}

function Start-WorkerChild {
    if (Test-WorkerRunning) { return }

    $env:PYTHONUTF8 = "1"
    $env:PYTHONIOENCODING = "utf-8"
    $env:API_BASE_URL = $ApiBaseUrl
    $env:WORKER_TOKEN = $TokenFromEnv
    $env:SAP_SCRIPT_PROJECT_DIR = $ProjectDir
    $env:SAP_COCKPIT_MODULE = "sap_script_web_cockpit_v2.sap_cockpit_web_ready"
    $env:POLL_SECONDS = "1"
    $env:WORKFLOW_PYTHON_EXEC = $PythonExe
    $FiBridgePython = Join-Path $ProjectDir ".venv-rfc\Scripts\python.exe"
    if (Test-Path -LiteralPath $FiBridgePython -PathType Leaf) {
        $env:SAP_FI_BRIDGE_PYTHON = $FiBridgePython
    }

    $StartInfo = [System.Diagnostics.ProcessStartInfo]::new()
    $StartInfo.FileName = $PythonExe
    $StartInfo.Arguments = '-u "worker.py"'
    $StartInfo.WorkingDirectory = $WorkerDir
    $StartInfo.UseShellExecute = $false
    $StartInfo.CreateNoWindow = $true
    $StartInfo.RedirectStandardOutput = $true
    $StartInfo.RedirectStandardError = $true
    $StartInfo.StandardOutputEncoding = [System.Text.UTF8Encoding]::new($false)
    $StartInfo.StandardErrorEncoding = [System.Text.UTF8Encoding]::new($false)

    $Process = [System.Diagnostics.Process]::new()
    $Process.StartInfo = $StartInfo
    if (-not $Process.Start()) { throw "Não foi possível iniciar o worker." }

    $script:WorkerStdoutStream = [System.IO.File]::Open($WorkerOutputLogPath, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    $script:WorkerStderrStream = [System.IO.File]::Open($ErrorLogPath, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
    $script:WorkerStdoutTask = $Process.StandardOutput.BaseStream.CopyToAsync($script:WorkerStdoutStream)
    $script:WorkerStderrTask = $Process.StandardError.BaseStream.CopyToAsync($script:WorkerStderrStream)
    $script:WorkerProcess = $Process
    Write-ControllerLog "Worker iniciado com PID $($Process.Id)."
}

function Invoke-ControllerApi {
    param(
        [Parameter(Mandatory)][ValidateSet("GET", "POST")][string]$Method,
        [Parameter(Mandatory)][string]$Path,
        [object]$Body = $null
    )
    $Parameters = @{
        Uri = "$ApiBaseUrl$Path"
        Method = $Method
        Headers = $Headers
        TimeoutSec = 10
    }
    if ($null -ne $Body) {
        $Parameters.ContentType = "application/json"
        $Parameters.Body = ($Body | ConvertTo-Json -Compress)
    }
    return Invoke-RestMethod @Parameters
}

function Send-CommandResult([int]$CommandId, [string]$Outcome, [string]$Message) {
    Invoke-ControllerApi -Method POST -Path "/api/worker/controller/commands/$CommandId/result" -Body @{ outcome = $Outcome; message = $Message } | Out-Null
}

$ControllerMutex = [System.Threading.Mutex]::new($false, "Local\SapScriptWorkerController")
if (-not $ControllerMutex.WaitOne(0)) { throw "Já existe um controlador do worker em execução." }

try {
    Set-Location -LiteralPath $WorkerDir
    Find-ExistingWorker
    Write-ControllerLog "Controlador iniciado sem listener de rede."

    while ($true) {
        try {
            $WorkerRunning = Test-WorkerRunning
            $Heartbeat = Invoke-ControllerApi -Method POST -Path "/api/worker/controller/heartbeat" -Body @{
                controller_name = $ControllerName
                worker_pid = $(if ($WorkerRunning) { $WorkerProcess.Id } else { $null })
                worker_running = $WorkerRunning
            }

            if (-not $ActiveCommand) {
                $CommandResponse = Invoke-ControllerApi -Method GET -Path "/api/worker/controller/command"
                if ($CommandResponse.command) {
                    $Candidate = $CommandResponse.command
                    $Decision = Get-ControllerDecision -Action $Candidate.action -CommandState $Candidate.command_state -WorkerRunning $WorkerRunning
                    if ($Decision -ne "none") {
                        $ActiveCommand = Invoke-ControllerApi -Method POST -Path "/api/worker/controller/commands/$($Candidate.command_id)/claim"
                        $CommandWaitStarted = Get-Date
                        $RestartStarted = $false
                        Write-ControllerLog "Comando $($ActiveCommand.command_id) aceite: $($ActiveCommand.action)."
                    }
                }
            }

            if ($ActiveCommand) {
                $WorkerRunning = Test-WorkerRunning
                switch ($ActiveCommand.action) {
                    "start" {
                        if (-not $WorkerRunning) { Start-WorkerChild; $WorkerRunning = Test-WorkerRunning }
                        if ($WorkerRunning) {
                            Send-CommandResult $ActiveCommand.command_id "succeeded" "Worker ligado e PID validado."
                            $ActiveCommand = $null
                        }
                    }
                    "stop" {
                        if (-not $WorkerRunning) {
                            Send-CommandResult $ActiveCommand.command_id "succeeded" "Worker desligado."
                            $ActiveCommand = $null
                        }
                        elseif (((Get-Date) - $CommandWaitStarted).TotalSeconds -ge $ForceStopAfterSeconds -and -not $Heartbeat.active_job) {
                            if (Test-ControlledWorkerProcess -ProcessId $WorkerProcess.Id -ExpectedExecutable $PythonExe -ExpectedScript $WorkerScript) {
                                Stop-Process -Id $WorkerProcess.Id -Force
                                Write-ControllerLog "Worker sem job ativo terminou após timeout seguro."
                            }
                        }
                    }
                    "restart" {
                        if (-not $RestartStarted) {
                            if (-not $WorkerRunning) {
                                Start-WorkerChild
                                $RestartStarted = $true
                            }
                            elseif (((Get-Date) - $CommandWaitStarted).TotalSeconds -ge $ForceStopAfterSeconds -and -not $Heartbeat.active_job) {
                                if (Test-ControlledWorkerProcess -ProcessId $WorkerProcess.Id -ExpectedExecutable $PythonExe -ExpectedScript $WorkerScript) {
                                    Stop-Process -Id $WorkerProcess.Id -Force
                                    Write-ControllerLog "Worker sem job ativo terminou para reinício seguro."
                                }
                            }
                        }
                        elseif (Test-WorkerRunning) {
                            Send-CommandResult $ActiveCommand.command_id "succeeded" "Worker reiniciado e PID validado."
                            $ActiveCommand = $null
                        }
                    }
                }
            }
            elseif ($Heartbeat.desired_state -eq "running" -and -not (Test-WorkerRunning)) {
                Start-WorkerChild
            }
        }
        catch {
            Write-ControllerLog "API/controlo indisponível; estado local preservado: $($_.Exception.Message)"
        }
        Start-Sleep -Seconds $PollSeconds
    }
}
finally {
    Close-WorkerStreams
    try { $ControllerMutex.ReleaseMutex() } catch {}
    $ControllerMutex.Dispose()
}
