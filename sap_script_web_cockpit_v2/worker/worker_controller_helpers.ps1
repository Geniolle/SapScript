function Get-ControllerDecision {
    param(
        [Parameter(Mandatory)][ValidateSet("start", "stop", "restart")][string]$Action,
        [Parameter(Mandatory)][string]$CommandState,
        [Parameter(Mandatory)][bool]$WorkerRunning
    )

    if ($CommandState -ne "pending_controller") {
        return "none"
    }

    switch ($Action) {
        "start" { if ($WorkerRunning) { return "complete" }; return "start" }
        "stop" { if ($WorkerRunning) { return "wait-stop" }; return "complete" }
        "restart" { if ($WorkerRunning) { return "wait-restart" }; return "start-restart" }
    }
}

function Test-ControlledWorkerProcess {
    param(
        [Parameter(Mandatory)][int]$ProcessId,
        [Parameter(Mandatory)][string]$ExpectedExecutable,
        [Parameter(Mandatory)][string]$ExpectedScript
    )

    try {
        $ProcessInfo = Get-CimInstance Win32_Process -Filter "ProcessId = $ProcessId" -ErrorAction Stop
        if (-not $ProcessInfo) { return $false }

        $ActualExecutable = [string]$ProcessInfo.ExecutablePath
        $ActualCommandLine = [string]$ProcessInfo.CommandLine
        $ExecutableMatches = [string]::Equals(
            $ActualExecutable,
            $ExpectedExecutable,
            [StringComparison]::OrdinalIgnoreCase
        )
        $ScriptMatches = $ActualCommandLine.IndexOf(
            $ExpectedScript,
            [StringComparison]::OrdinalIgnoreCase
        ) -ge 0
        return $ExecutableMatches -and $ScriptMatches
    }
    catch {
        return $false
    }
}
