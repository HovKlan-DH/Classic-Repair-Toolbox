# ###########################################################################################
# THE FLAKE HUNT (2026-11-30): finds the tests that pass on this machine and fail on CI.
#
# CI runs the five test projects at once on a 4-vCPU Linux runner, with coverage - far slower than a
# developer's machine - so a test that looks at a passing moment instead of waiting for an outcome (a save
# still in flight, a timer that fired early, a draft still being read) fails there now and then, and only
# there. This runs the five built test executables at once, as CI runs them, pinned to a few cores, round
# after round, and lists every test that failed in any round. The first two rounds on two cores found the
# "UI" / "Table" switch showing "Board status" while the table opened - a test failing one time in two, and
# a jump a person on a slow machine saw too.
#
#   powershell -ExecutionPolicy Bypass -File tests\flake-hunt.ps1                 two rounds on two cores
#   powershell -ExecutionPolicy Bypass -File tests\flake-hunt.ps1 -Rounds 4 -Mask 0xF
#
# Build first (dotnet build Classic-Repair-Toolbox.slnx -c Release) and build nothing while it runs: the
# executables are run where they were built. A round on two cores takes some six minutes. A test it names
# is fixed to wait for what it means (CLAUDE.md, "Headless UI tests"), never given a longer pause.
# ###########################################################################################

param(
    [int]$Rounds = 2,

    # Which logical processors the five share: 0x3 is two (harsher than CI), 0xF four.
    [long]$Mask = 0x3,

    [string]$Out = (Join-Path $env:TEMP 'CRT-flake-hunt')
)

$root = Split-Path -Parent $PSScriptRoot
$projects = 'CRT.App.Tests', 'CRT.App.UiTests', 'CRT.App.ContributeUiTests', 'CRT.Data.Tests', 'CRT.Server.Tests'

foreach ($project in $projects) {
    $exe = Join-Path $root "tests\$project\bin\Release\net10.0\$project.exe"

    if (-not (Test-Path $exe)) {
        Write-Error "Not built: $exe - run dotnet build Classic-Repair-Toolbox.slnx -c Release first."
        exit 2
    }
}

New-Item -ItemType Directory -Force $Out | Out-Null
Get-ChildItem $Out -Filter 'round-*' | Remove-Item -Force

$failures = @()

for ($round = 1; $round -le $Rounds; $round++) {
    $started = Get-Date
    $running = @()

    foreach ($project in $projects) {
        $exe = Join-Path $root "tests\$project\bin\Release\net10.0\$project.exe"
        $process = Start-Process -FilePath $exe -WorkingDirectory (Split-Path $exe) -NoNewWindow -PassThru `
            -RedirectStandardOutput (Join-Path $Out "round-$round-$project.log") `
            -RedirectStandardError (Join-Path $Out "round-$round-$project.err")

        try { $process.ProcessorAffinity = [IntPtr]$Mask } catch { }

        $running += $process
    }

    $running | Wait-Process

    foreach ($project in $projects) {
        $lines = Get-Content (Join-Path $Out "round-$round-$project.log")
        $summary = ($lines | Select-String -Pattern 'Total:' | Select-Object -Last 1).Line

        # A process that died says no summary at all (CLAUDE.md, "A test PROCESS that dies").
        if (-not $summary) {
            $failures += "round $round, $project - no summary: the test process died"
        }

        foreach ($failed in $lines | Select-String -Pattern '\[FAIL\]') {
            $failures += "round $round, $project - " + $failed.Line.Trim()
        }
    }

    Write-Output ("Round {0} of {1}: {2} s, {3} failure(s) so far" -f $round, $Rounds, [int]((Get-Date) - $started).TotalSeconds, $failures.Count)
}

if ($failures.Count -eq 0) {
    Write-Output "No test failed in $Rounds round(s). The logs are in $Out."
    exit 0
}

Write-Output "Failed - each log in $Out has the message and stack:"
$failures | ForEach-Object { Write-Output "  $_" }
exit 1
